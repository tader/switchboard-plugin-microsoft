import {operationFor} from './lib/dispatch.js';
import { createMessaging } from './lib/messaging.js';
import { MicrosoftTeamsSession } from './lib/microsoft-session.js';
import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import { randomBytes, randomUUID } from 'node:crypto';
import { TeamsSession, importRequired, readyCredentials } from './lib/api-auth.js';
import { TeamsAPI, capabilities as apiCapabilities } from './lib/teams-api.js';
import { TeamsTriage, triageCapabilities } from './lib/triage.js';
import { SendLedger } from './lib/ledger.js';
import { AdapterError } from './lib/errors.js';
import { recipientEmail } from './lib/input.js';
import { openapi } from './lib/api-openapi.js';
import { validateTokenBundle } from './lib/token-bundle.js';
import { maxResponseMiB } from './lib/api-http.js';

const capabilities = { ...apiCapabilities, supported: [...apiCapabilities.supported, 'triage_inbox', 'batch_reply_contexts', 'batch_chat_replies', 'quoted_chat_replies', 'channel_thread_reads', 'chat_mark_read', 'chat_mark_unread'],
  unsupported: apiCapabilities.unsupported.filter(name => !['quoted_replies', 'mark_unread'].includes(name)), triage: triageCapabilities };

const accessField={key:'access',label:'Access',type:'select',default:'read',options:[{value:'read',label:'Read only'},{value:'write',label:'Read and write'}]};
function connectionAccess(config,connection){const value=config.access??connection?.config?.access??'read';if(!['read','write'].includes(value))throw new AdapterError('invalid_access','Choose read or write access.',400);return value;}
const profilePath = (dataDir, profile) => {
  if (typeof profile !== 'string' || !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(profile)) throw new AdapterError('invalid_profile', 'Invalid connection profile.', 400);
  return path.join(dataDir, 'profiles', profile);
};
export async function createAdapter(ctx, {
  createSession = (profile, dir, settings) => new MicrosoftTeamsSession(ctx, profile, dir, settings),
  createAPI = session => new TeamsAPI(session, { maxResponseMiB: maxResponseMiB(ctx.settings?.maxResponseMiB) }),
  createTriage = (api, ledger) => new TeamsTriage(api, ledger),
  createServer = handler => http.createServer(handler),
} = {}) {
  const sessions = new Map(), pending = new Map(), invocations = new Map(); let disposed = false;
  const get = profile => {
    if (disposed) throw new AdapterError('disposed', 'Plugin has been unloaded.', 503);
    const directory = profilePath(ctx.dataDir, profile);
    if (!sessions.has(profile)) {
      const session = createSession(profile, directory, ctx.settings);
      const api = createAPI(session), ledger = new SendLedger(directory);
      sessions.set(profile, { session, api, ledger, triage: createTriage(api, ledger) });
    }
    return sessions.get(profile);
  };
  const prune = setInterval(() => {
    const now = Date.now();
    for (const [token, value] of invocations) if (value.expires < now) invocations.delete(token);
    for (const [profile, flow] of pending) if (flow.expires < now) {
      pending.delete(profile); flow.entry.session.close().catch(() => {});
    }
  }, 30_000); prune.unref();
  const respond = (response, status, value) => {
    if (response.destroyed) return;
    response.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
    response.end(JSON.stringify(value));
  };
  const server = createServer(async (request, response) => {
    const token = String(request.headers.authorization ?? '').replace(/^Bearer\s+/i, '');
    const invocation = invocations.get(token); invocations.delete(token);
    if (!invocation || invocation.expires < Date.now()) return respond(response, 401, { error: { code: 'invalid_invocation', message: 'Invalid or expired invocation.' } });
    let activeSession;
    try {
      if (invocation.authorizationError) throw invocation.authorizationError;
      const url = new URL(request.url, 'http://localhost');
      if (invocation.method !== request.method || invocation.pathname !== url.pathname || invocation.search !== url.search) throw new AdapterError('invocation_mismatch', 'Invocation does not match this request.', 403);
      const { session, api, ledger, triage } = get(invocation.profile); activeSession = session;
      const controller = new AbortController();
      response.once?.('close', () => controller.abort());
      const checkCancelled = () => { if (response.destroyed) throw new AdapterError('client_disconnected', 'Caller disconnected before the operation.', 499); };
      checkCancelled();
      if (request.method === 'GET' && ['/status', '/diagnostics'].includes(url.pathname)) return respond(response, 200, { ...session.status(), capabilities });
      if (request.method === 'GET' && url.pathname === '/capabilities') return respond(response, 200, capabilities);
      if (request.method === 'POST' && url.pathname === '/login') {
        if (pending.has(invocation.profile)) throw new AdapterError('signin_pending', 'Complete the pending connection sign-in.', 503);
        return respond(response, 200, await session.login());
      }
      const operation=await operationFor(request,url,api,ledger,triage,checkCancelled,controller);
      const result = await session.serial(async () => {
        checkCancelled(); const result = await operation();
        // Batch errors remain per item, but must also update auth status so a
        // laptop sync does not mistake rejected credentials for healthy tokens.
        if (['/triage/replies', '/triage/read-state'].includes(url.pathname) && session.credentials?.authMode === 'tokens') {
          for (const item of result.items) for (const stage of [item, item.send, item.read]) if (stage?.error?.code === 'api_unauthorized') {
            const error = importRequired(); session.authError = error;
            stage.error = { code: error.code, message: error.message };
          }
        }
        return result;
      });
      respond(response, 200, result);
    } catch (error) {
      if(activeSession&&invocation.pathname!=='/login'&&error.reauthenticationRequired)activeSession.authError=activeSession.credentials?.authMode==='tokens'?importRequired():new AdapterError('signin_required','Sign in again.',503);
      if (activeSession?.credentials?.authMode === 'tokens' && error.code === 'api_unauthorized') { error = importRequired(); activeSession.authError = error; }
      respond(response, error.status ?? 500, { error: { code: error instanceof AdapterError ? error.code : 'adapter_error', message: error instanceof AdapterError ? error.message : 'Local Teams API adapter failed.', ...(error.reauthenticationRequired?{reauthenticationRequired:true}:{}), ...(error.retryAfterMs?{retryAfterMs:error.retryAfterMs}:{}) } });
    }
  });
  server.requestTimeout = 15_000;
  try { await new Promise((resolve, reject) => { server.once('error', reject); server.listen(0, '127.0.0.1', resolve); }); }
  catch (error) { clearInterval(prune); throw error; }
  const origin = `http://127.0.0.1:${server.address().port}`;
  const entryFor = profile => {
    const directory = profilePath(ctx.dataDir, profile);
    const session = createSession(profile, directory, ctx.settings);
    const api = createAPI(session), ledger = new SendLedger(directory);
    return { session, api, ledger, triage: createTriage(api, ledger) };
  };
  const replaceEntry = async (profile, entry) => {
    if (disposed) throw new AdapterError('disposed', 'Plugin has been unloaded.', 503);
    const flow = pending.get(profile);
    if (flow) { pending.delete(profile); await flow.entry.session.close(); }
    await sessions.get(profile)?.session.close();
    if (disposed) throw new AdapterError('disposed', 'Plugin has been unloaded.', 503);
    for (const [token, value] of invocations) if (value.profile === profile) invocations.delete(token);
    sessions.set(profile, entry);
  };
  const sharedAuth = {
    async authorize(request, connection, { force = false, signal, persistCredentials } = {}) {
      const { session } = get(connection.credentials.profile); session.adopt(connection.credentials);
      if(connection.config?.access==='read' && !['GET','HEAD'].includes(request.method) && !['/login','/triage/contexts','/search/messages/open'].includes(request.url.pathname))throw new AdapterError('permission_denied','This connection is read-only.',403);
      session.sourceConfig = connection.config; session.persistCredentials = persistCredentials; session.signal = signal;
      const control = ['/status', '/diagnostics', '/capabilities', '/login'].includes(request.url.pathname);
      const renewStatus = request.url.pathname === '/status' && request.url.searchParams.get('renew') === 'true';
      if ((!control || renewStatus) && pending.has(session.profile)) throw new AdapterError('signin_pending', 'Complete the pending connection sign-in.', 503);
      let authorizationError;
      if (!control || renewStatus) {
        const before = session.credentials;
        try {
          await session.ensure(force || renewStatus);
          if (request.url.pathname === '/search/messages' || request.url.pathname === '/people' && !request.url.searchParams.get('query')?.includes('@')) await session.ensureSearch();
        }
        catch (error) {
          // Returning the rotated credentials lets Switchboard encrypt them before
          // our local adapter reports the failure. No data/write operation executes.
          if (session.credentials === before) throw error;
          authorizationError = error instanceof AdapterError ? error : new AdapterError(error.reauthenticationRequired ? 'signin_required' : 'authentication_failed', 'Teams authentication failed.', 503);
        }
      }
      request.url.host = new URL(origin).host; request.url.protocol = 'http:';
      const token = randomBytes(32).toString('base64url');
      invocations.set(token, { profile: session.profile, method: request.method, pathname: request.url.pathname, search: request.url.search, expires: Date.now() + 10_000, authorizationError });
      request.headers.set('authorization', `Bearer ${token}`);
      // Switchboard encrypts these credentials; API tokens never leave the local adapter.
      if (session.credentials && session.credentials !== connection.credentials) return { credentials: session.credentials };
    },
    async revoke(connection) {
      const profile = connection.credentials.profile, directory = profilePath(ctx.dataDir, profile);
      const flow = pending.get(profile); pending.delete(profile); await flow?.entry.session.close(); const entry = sessions.get(profile); sessions.delete(profile);
      for (const [token, value] of invocations) if (value.profile === profile) invocations.delete(token);
      await entry?.session.close(); await fs.rm(directory, { recursive: true, force: true, maxRetries: 3 });
    },
  };
  return {
    services: [{ id: 'teams-web', name: 'Teams', icon: 'icon.svg', description: 'Teams APIs using shared Microsoft Authentication.',
      outputPreviews: [{
        origin, method: 'GET', path: '/capabilities',
        authMethods: ['authentication-source'], fields: { transport: { maxBytes: 32 } },
      }],
      contracts: createMessaging(ctx.dataDir),
      baseUrl: 'http://teams.localhost', allowedHosts: ['teams.localhost', new URL(origin).host], openapi,
      authMethods: [{
        id: 'authentication-source', name: 'Use Microsoft Authentication',
        description: 'Use cached web credentials from this device or an explicitly shared authentication source on a peer.',
        unavailable: ctx.credentials ? undefined : 'Upgrade Switchboard to enable authentication sources',
        fields: [accessField, { key: 'authenticationSource', label: 'Authentication connection', type: 'credential-source', credentialFormat: 'microsoft/web-session/v1', required: true }],
        credentialConsumer: { format: 'microsoft/web-session/v1', field: 'authenticationSource' },
        async connect({ config, connection }) {
          if (!ctx.credentials) throw new AdapterError('core_upgrade_required', 'Upgrade Switchboard to use authentication sources.', 503);
          const profile = connection?.credentials?.profile ?? randomUUID();
          const entry = entryFor(profile);
          try {
            const credentials = await entry.session.connectSource(config, connection?.credentials?.authMode === 'microsoft' ? connection.credentials : undefined);
            await entry.api.directory(true);
            await replaceEntry(profile, entry);
            return { credentials, config: {...config,access:connectionAccess(config,connection)}, account: await ctx.require('microsoft-authentication').webSession.identify(credentials.microsoft) };
          } catch (error) { await entry.session.close(); throw error; }
        },
        ...sharedAuth,
      }, { hidden: true, unavailable: ctx.capabilities?.deviceBrowser ? undefined : 'Upgrade Switchboard to use browser sign-in.', id: 'browser', name: 'Microsoft sign-in through local Chrome',
        description: 'Sign in once in a dedicated local Chrome profile. Tokens are stored encrypted by Switchboard. Chrome closes after authentication; API calls renew tokens automatically when possible.',
        fields: [accessField, { key: 'label', label: 'Account label', required: true }, { key: 'loginHint', label: 'Microsoft work email', description: 'Optional account hint for sign-in.' }],
        async connect({ config, connection }) {
          if (!ctx.capabilities?.deviceBrowser) throw new AdapterError('core_upgrade_required', 'Upgrade Switchboard to use browser sign-in.', 503);
          const device = ctx.require('microsoft-authentication').webSession.browserAuthorization(900);
          const profile = connection?.credentials?.profile ?? randomUUID();
          const previousFlow = pending.get(profile);
          if (previousFlow) { await previousFlow.entry.session.close(); pending.delete(profile); }
          const entry = entryFor(profile), { session } = entry;
          if (connection?.credentials) session.adopt({ ...connection.credentials, authMode: 'browser' });
          const label = String(config.label || connection?.account?.label || 'Teams').trim().slice(0, 100);
          const loginHint = config.loginHint ? recipientEmail(config.loginHint) : undefined;
          const expires = Date.now() + 15 * 60_000, attempt = randomUUID(); pending.set(profile, { label, expires, entry, attempt, access:connectionAccess(config,connection) });
          try {
            // Finish any renewal on the same browser profile before launching sign-in.
            await sessions.get(profile)?.session.queue;
            await session.login(loginHint);
          } catch (error) { pending.delete(profile); await session.close(); throw error; }
          return { device, pending: { profile, expires, attempt } };
        },
        async poll({ pending: flow }) {
          const active = pending.get(flow.profile);
          if (!active || active.attempt !== flow.attempt || active.expires < Date.now()) throw new AdapterError('login_expired', 'Sign-in expired. Reconnect to try again.', 503);
          const { session } = active.entry;
          if (session.authError) { pending.delete(flow.profile); await session.close(); throw session.authError; }
          if (!session.status().ready) return { wait: true };
          pending.delete(flow.profile);
          await replaceEntry(flow.profile, active.entry);
          return { credentials: session.credentials, config: {access:active.access}, account: { id: flow.profile, label: active.label } };
        },
        ...sharedAuth,
      }, {
        hidden: true, id: 'tokens', name: 'Import Teams tokens',
        description: 'Paste a bundle from auth:export. Refresh-capable bundles renew automatically over HTTP. Re-import when Microsoft requires fresh authentication. No browser is used here.',
        fields: [accessField, { key: 'label', label: 'Account label', required: true }, { key: 'tokenBundle', label: 'Teams token bundle (JSON)', type: 'secret', required: true }],
        async connect({ config, connection }) {
          const profile = connection?.credentials?.profile ?? randomUUID();
          const entry = entryFor(profile);
          try {
            const bundle = await validateTokenBundle(config.tokenBundle, connection?.credentials);
            entry.session.adopt({ ...bundle, profile });
            // Prove that the imported RT belongs to the declared account even if
            // its bundled access tokens are still fresh. Existing sessions stay intact on failure.
            const credentials = bundle.renewal ? await entry.session.renew() : await entry.session.exchange({ ...bundle, profile }, entry.session.fetcher);
            entry.session.credentials = credentials;
            await entry.api.directory(true);
            if (!readyCredentials(credentials)) throw importRequired();
            if (disposed) throw new AdapterError('disposed', 'Plugin has been unloaded.', 503);
            await replaceEntry(profile, entry);
            return { credentials, config: {access:connectionAccess(config,connection)}, account: { id: profile, label: String(config.label || connection?.account?.label || 'Teams').trim().slice(0, 100) } };
          } catch (error) { await entry.session.close(); throw error; }
        },
        ...sharedAuth,
      }],
    }],
    async dispose() {
      disposed = true; clearInterval(prune);
      await Promise.all([...pending.values()].map(flow => flow.entry.session.close()));
      pending.clear(); invocations.clear();
      await Promise.all([...sessions.values()].map(entry => entry.session.close()));
      await new Promise(resolve => { server.close(resolve); server.closeIdleConnections(); });
    },
  };
}
export default function setup(ctx) { return createAdapter(ctx); }
