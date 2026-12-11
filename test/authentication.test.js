import { test } from 'node:test';
import setupAuthentication from '../plugins/microsoft-authentication/index.ts';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { FORMAT, CLIENT_ID, DiagnosticSession, refresh, validateBundle } from '../plugins/microsoft-authentication/lib/session.js';
import { createConsumerAuth, coversScopes, allowRequest } from '../plugins/microsoft-authentication/consumer.ts';
import { outlookSpec } from '../plugins/microsoft-authentication/web-spec.ts';

const tenant = '11111111-1111-4111-8111-111111111111', oid = '22222222-2222-4222-8222-222222222222';
const graph = 'https://graph.microsoft.com', outlook = 'https://outlook.office.com';
const bundle = () => ({ format: FORMAT, clientId: CLIENT_ID, origin: 'https://outlook.cloud.microsoft', identity: { tenant, oid },
  refreshToken: 'fixture-refresh', accessToken: 'fixture-access', expiresAt: Date.now() + 3600_000,
  scope: `${graph}/User.Read ${graph}/Files.ReadWrite.All`, generation: '33333333-3333-4333-8333-333333333333' });
const response = (value, status = 200) => new Response(JSON.stringify(value), { status });

test('cached diagnostics reuse credentials across runs without opening a browser', async () => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'microsoft-cache-'));
  try {
    const a = new DiagnosticSession(dir, { capture: () => { throw new Error('Unexpected browser'); } });
    await a.save(bundle());
    assert.equal((await a.acquire()).accessToken, 'fixture-access'); await a.close();
    const b = new DiagnosticSession(dir, { capture: () => { throw new Error('Unexpected browser'); } });
    assert.equal((await b.acquire({ silent: true })).refreshToken, 'fixture-refresh');
    assert.equal((await fs.stat(b.file)).mode & 0o777, 0o600); await b.close();
  } finally { await fs.rm(dir, { recursive: true, force: true }); }
});

test('HTTP renewal persists a rotation before a subsequent identity-check failure', async () => {
  let saved;
  await assert.rejects(refresh(bundle(), { onRotate: async value => { saved = value; }, fetcher: async url => {
    if (url.includes('/token')) return response({ access_token: 'opaque-graph', refresh_token: 'rotated-refresh', token_type: 'Bearer', expires_in: 3600, scope: `${graph}/User.Read` });
    return response({}, 503);
  } }), { code: 'identity_unavailable' });
  assert.equal(saved.refreshToken, 'rotated-refresh');
  assert.equal(saved.accessToken, 'fixture-access');
});

test('Outlook resource renewal uses its own audience and preserves the Graph token', async () => {
  const updated = await refresh(bundle(), { resource: 'outlook', fetcher: async (url, options) => {
    assert.equal(new URL(url).host, 'login.microsoftonline.com');
    assert.equal(options.headers.Origin, 'https://outlook.cloud.microsoft');
    assert.equal(options.body.get('scope'), `${outlook}/.default openid profile offline_access`);
    assert.equal(options.redirect, 'error');
    return response({ access_token: 'opaque-outlook', refresh_token: 'rotated', token_type: 'Bearer', expires_in: 3600, scope: `${outlook}/Mail.ReadWrite ${outlook}/Mail.Send` });
  } });
  assert.equal(updated.accessToken, 'fixture-access');
  assert.equal(updated.resources.outlook.accessToken, 'opaque-outlook');
  assert.equal(updated.refreshToken, 'rotated');
});

test('terminal renewal rejection requests authentication; throttling preserves the cache', async () => {
  for (const [status, error, expected] of [[400, 'invalid_grant', true], [429, 'temporarily_unavailable', false], [400, 'consent_required', false]]) {
    await assert.rejects(refresh(bundle(), { fetcher: async () => response({ error, error_description: 'fixture-secret-must-not-appear', error_codes: [700084] }, status) }), value => {
      assert.equal(value.reauthenticationRequired, expected);
      assert.ok(!value.message.includes('fixture-secret')); return true;
    });
  }
});

test('imports cannot switch accounts, clients or origins, and profiles never cross the boundary', () => {
  const original = bundle();
  assert.throws(() => validateBundle({ ...original, clientId: 'other' }), { code: 'invalid_credentials' });
  assert.throws(() => validateBundle({ ...original, origin: 'https://evil.example' }), { code: 'invalid_credentials' });
  assert.throws(() => validateBundle({ ...original, identity: { ...original.identity, oid: tenant } }, original), { code: 'account_mismatch' });
  assert.equal(validateBundle({ ...original, profile: '/private/profile', cookies: ['secret'] }).profile, undefined);
});

test('permission implication never transfers a permission between Graph and Outlook audiences', () => {
  assert.ok(coversScopes([`${outlook}/Mail.ReadWrite`], [`${outlook}/Mail.Read`]));
  assert.ok(!coversScopes([`${outlook}/Mail.ReadWrite`], [`${graph}/Mail.Read`]));
  assert.ok(coversScopes([`${graph}/Files.ReadWrite.All`], [`${graph}/Files.Read`]));
  assert.ok(!coversScopes([`${graph}/Files.ReadWrite`], [`${graph}/Files.ReadWrite.All`]));
});

test('mail, file, read-only and generic Graph boundaries block use of broader grants', () => {
  const conn = { methodId: 'authentication-source', config: { backend: 'outlook', access: 'read' } };
  const req = (method, p, origin = outlook + '/api/v2.0') => ({ method, url: new URL(origin + p) });
  assert.ok(allowRequest('outlook-mail', req('GET', '/me/messages'), conn, []));
  assert.ok(allowRequest('outlook-mail', req('GET', '/me/messages/message-id'), conn, []));
  assert.ok(!allowRequest('outlook-mail', req('GET', "/me/messages('message-id')"), conn, []));
  assert.ok(!allowRequest('outlook-mail', req('GET', '/me/people'), conn, []));
  assert.ok(!allowRequest('outlook-mail', req('POST', '/me/messages'), conn, []));
  assert.ok(!allowRequest('outlook-mail', req('GET', '/me/tasks'), conn, []));
  conn.config.access = 'send';
  assert.ok(allowRequest('outlook-mail', req('POST', '/me/sendmail'), conn, []));
  assert.ok(!allowRequest('outlook-mail', req('PATCH', '/me/messages/id'), conn, []));
  conn.config = { backend: 'graph', access: 'full' };
  assert.ok(!allowRequest('onedrive', req('GET', '/sites/root', graph + '/v1.0'), conn, []));
  assert.ok(allowRequest('onedrive', req('GET', '/me/drive/root', graph + '/v1.0'), conn, []));
  assert.ok(!allowRequest('microsoft-graph', req('GET', '/users', graph + '/v1.0'), conn, [`${graph}/Files.ReadWrite.All`]));
  assert.ok(!allowRequest('microsoft-graph', req('POST', '/$batch', graph + '/v1.0'), conn, [`${graph}/Directory.ReadWrite.All`]));
});

test('source-backed mail selects a native Outlook backend without requesting Graph consent', async () => {
  const original = globalThis.fetch;
  let exchanges = 0;
  globalThis.fetch = async (url, options) => {
    if (String(url).includes('/token')) {
      exchanges++;
      assert.ok(options.body.get('scope').startsWith(outlook));
      return response({ access_token: 'outlook-access', token_type: 'Bearer', expires_in: 3600, scope: `${outlook}/Mail.ReadWrite ${outlook}/Mail.Send` });
    }
    return response({ id: oid, mail: 'fixture@example.com' });
  };
  try {
    const method = createConsumerAuth({ credentials: { obtain: async () => ({ format: FORMAT, bundle: bundle(), account: { id: `${tenant}:${oid}`, label: 'Fixture' } }) } }, { id: 'outlook-mail', scopes: ['Mail.ReadWrite', 'Mail.Send'] });
    const result = await method.connect({ config: { authenticationSource: 'source', access: 'full' } });
    assert.equal(result.config.backend, 'outlook'); assert.equal(exchanges, 1);
    const request = { method: 'GET', url: new URL(`${outlook}/api/v2.0/me/messages`), headers: new Headers() };
    await method.authorize(request, { methodId: method.id, config: result.config, credentials: result.credentials }, {});
    assert.equal(request.headers.get('authorization'), 'Bearer outlook-access'); assert.equal(exchanges, 1);
  } finally { globalThis.fetch = original; }
});

test('native Outlook descriptions use their actual JSON dialect and never replace Graph descriptions', () => {
  const mail = outlookSpec('outlook-mail');
  assert.equal(mail.paths['/me/sendmail'].post.requestBody.content['application/json'].example.Message.Subject, 'Hello');
  assert.ok(outlookSpec('microsoft-todo').paths['/me/tasks/{task-id}/complete']);
  assert.ok(!mail.paths['/me/todo/lists']);
});


test('authentication connection tests probe identity without exposing product APIs', async () => {
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {} });
  const service = plugin.services[0], method = service.authMethods[0];
  const credentials = { profile: 'fixture-profile', bundle: bundle() };
  const conn = { credentials, config: {} };
  try {
    for (const verb of ['GET', 'HEAD']) for (const suffix of ['', '/', '?$expand=messages']) {
      const req = { method: verb, url: new URL(service.baseUrl + suffix), headers: new Headers() };
      await method.authorize(req, conn, {});
      assert.equal(req.url.origin, graph);
      assert.equal(req.url.pathname, '/v1.0/me');
      assert.equal(req.url.searchParams.get('$select'), 'id,displayName,mail,userPrincipalName');
      assert.equal(req.url.searchParams.has('$expand'), false);
      assert.equal(req.headers.get('authorization'), 'Bearer fixture-access');
    }
    for (const [verb, url] of [['POST', graph + '/v1.0'], ['GET', graph + '/v1.0/me/messages'], ['GET', graph + '/v1.0/users'], ['GET', 'https://evil.example/v1.0']]) {
      const req = { method: verb, url: new URL(url), headers: new Headers() };
      await assert.rejects(method.authorize(req, conn, {}), { code: 'request_forbidden' });
      assert.equal(req.headers.has('authorization'), false);
    }
  } finally { plugin.dispose(); }
});


test('expired Microsoft consumers reuse a reconnected source before forcing browser authentication', async () => {
  const original = globalThis.fetch;
  try {
    for (const backend of ['graph', 'outlook']) {
      const stale = { ...bundle(), refreshToken: 'stale-refresh', expiresAt: 0 };
      const current = bundle(), obtained = [], saved = [];
      let exchanges = 0;
      globalThis.fetch = async (url, options) => {
        if (String(url).includes('/token')) {
          exchanges++;
          if (options.body.get('refresh_token') === 'stale-refresh') return response({ error: 'invalid_grant' }, 400);
          assert.equal(options.body.get('refresh_token'), current.refreshToken);
          assert.ok(options.body.get('scope').startsWith(outlook));
          return response({ access_token: 'new-outlook-access', token_type: 'Bearer', expires_in: 3600, scope: `${outlook}/Mail.ReadWrite` });
        }
        return response({ id: oid, mail: 'fixture@example.test' });
      };
      const method = createConsumerAuth({ credentials: { obtain: async (ref, opts) => {
        obtained.push({ ref, ...opts });
        assert.equal(opts.forceAuthentication, false, 'the source already has a valid reconnected session');
        return { format: FORMAT, bundle: current, account: { id: `${tenant}:${oid}`, label: 'Fixture' } };
      } } }, { id: backend === 'graph' ? 'onedrive' : 'outlook-mail', scopes: backend === 'graph' ? ['Files.ReadWrite.All'] : ['Mail.ReadWrite'] });
      const result = await method.token({ methodId: 'authentication-source', credentials: stale, config: { authenticationSource: 'laptop', backend } }, { persistCredentials: value => { saved.push(value); } });
      assert.equal(result.accessToken, backend === 'graph' ? current.accessToken : 'new-outlook-access');
      assert.equal(obtained.length, 1);
      assert.equal(obtained[0].ref, 'laptop');
      assert.equal(exchanges, backend === 'graph' ? 1 : 2);
      assert.equal(saved[0].refreshToken, current.refreshToken, 'retain the reconnected session before subsequent renewal');
    }
  } finally { globalThis.fetch = original; }
});

test('Outlook forces authentication only after current source renewal also requires sign-in', async () => {
  const original = globalThis.fetch;
  try {
    for (const retryError of ['invalid_grant', 'temporarily_unavailable']) {
      const obtained = [], saved = [];
      globalThis.fetch = async (url, options) => {
        if (!String(url).includes('/token')) return response({ id: oid });
        const rt = options.body.get('refresh_token');
        if (rt === 'stale-refresh') return response({ error: 'invalid_grant' }, 400);
        if (rt === 'fixture-refresh') return response({ error: retryError }, retryError === 'invalid_grant' ? 400 : 429);
        assert.equal(rt, 'reauthenticated-refresh');
        return response({ access_token: 'outlook-access', token_type: 'Bearer', expires_in: 3600, scope: `${outlook}/Mail.ReadWrite` });
      };
      const method = createConsumerAuth({ credentials: { obtain: async (_ref, opts) => {
        obtained.push(opts.forceAuthentication);
        return { format: FORMAT, bundle: { ...bundle(), refreshToken: opts.forceAuthentication ? 'reauthenticated-refresh' : 'fixture-refresh' }, account: { id: `${tenant}:${oid}` } };
      } } }, { id: 'outlook-mail', scopes: ['Mail.ReadWrite'] });
      const request = method.token({ methodId: 'authentication-source', credentials: { ...bundle(), refreshToken: 'stale-refresh' }, config: { authenticationSource: 'laptop', backend: 'outlook' } }, { persistCredentials: value => { saved.push(value); } });
      if (retryError === 'invalid_grant') {
        assert.equal((await request).accessToken, 'outlook-access');
        assert.deepEqual(obtained, [false, true]);
        assert.equal(saved.at(-1).refreshToken, 'reauthenticated-refresh');
      } else {
        await assert.rejects(request, { code: 'refresh_rate_limited' });
        assert.deepEqual(obtained, [false], 'transient errors never request browser authentication');
      }
    }
  } finally { globalThis.fetch = original; }
});

test('profile capability is optional and core-owned authentication data survives revoke', async () => {
  const dir=await fs.mkdtemp(path.join(os.tmpdir(),'microsoft-profile-test-'));
  const profile='11111111-1111-4111-8111-111111111111';const source=path.join(dir,'profiles',profile,'auth-browser');await fs.mkdir(source,{recursive:true});await fs.writeFile(path.join(source,'Cookies'),'synthetic');
  const legacy=setupAuthentication({dataDir:dir,settings:{}}),modern=setupAuthentication({dataDir:dir,settings:{},browserProfiles:{}});
  try {
    const oldMethod=legacy.services[0].authMethods[0],method=modern.services[0].authMethods[0];
    assert.equal(oldMethod.browserProfile,undefined);assert.equal(method.browserProfile.legacyPath({credentials:{profile}}),`profiles/${profile}/auth-browser`);
    await method.revoke({browserProfileId:'core-owned',credentials:{profile}});assert.equal(await fs.readFile(path.join(source,'Cookies'),'utf8'),'synthetic');
    await oldMethod.revoke({credentials:{profile}});await assert.rejects(fs.access(source));
  } finally {await legacy.dispose();await modern.dispose();await fs.rm(dir,{recursive:true,force:true});}
});

test('browser sign-in returns instructions and reports capture errors through polling without fake device codes', async () => {
  let captures = 0;
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true } }, {
    captureBrowser: async () => { captures++; throw new Error('fixture browser launch failed'); },
  });
  try {
    const method = plugin.services[0].authMethods[0];
    assert.equal(method.unavailable, undefined);
    const flow = await method.connect({ config: {} });
    assert.equal(flow.device.browser, true);
    assert.match(flow.device.instructions, /open automatically on the computer running this Switchboard/);
    assert.equal(flow.device.userCode, undefined);
    assert.equal(flow.device.verificationUri, undefined);
    await new Promise(resolve => setImmediate(resolve));
    await assert.rejects(method.poll({ pending: flow.pending }), /fixture browser launch failed/);
    assert.equal(captures, 1, 'explicit sign-in opens one interactive browser without a hidden attempt');
    await assert.rejects(method.poll({ pending: flow.pending }), { code: 'signin_expired' });
  } finally { plugin.dispose(); }
});

test('old cores receive an upgrade requirement before Microsoft launches a browser', async () => {
  let captures = 0;
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {} }, { captureBrowser: async () => { captures++; } });
  try {
    const method = plugin.services[0].authMethods[0];
    assert.match(method.unavailable, /Upgrade Switchboard/);
    await assert.rejects(method.connect({ config: {} }), { code: 'core_upgrade_required' });
    assert.equal(captures, 0);
  } finally { plugin.dispose(); }
});

test('new sign-in and reconnect open the interactive browser and complete normally', async () => {
  const original = globalThis.fetch;
  globalThis.fetch = async url => String(url).includes('/token')
    ? response({ access_token: 'fixture-access', refresh_token: 'fixture-renewed', token_type: 'Bearer', expires_in: 3600, scope: `${graph}/User.Read` })
    : response({ id: oid, mail: 'fixture@example.test' });
  try {
    for (const reconnect of [false, true]) {
      const captures = [];
      const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true } }, {
        captureBrowser: async (_directory, options) => {
          captures.push(options.silent);
          return bundle();
        },
      });
      try {
        const method = plugin.services[0].authMethods[0];
        const profile = '44444444-4444-4444-8444-444444444444';
        const flow = await method.connect({ config: {}, ...(reconnect ? { connection: { credentials: { profile, bundle: bundle() } } } : {}) });
        assert.equal(flow.device.browser, true);
        let result;
        for (let i = 0; i < 20; i++) {
          result = await method.poll({ pending: flow.pending });
          if (!result.wait) break;
          await new Promise(resolve => setImmediate(resolve));
        }
        assert.equal(result.account.id, `${tenant}:${oid}`);
        assert.equal(result.credentials.bundle.refreshToken, 'fixture-renewed');
        assert.deepEqual(captures, [false]);
        if (reconnect) assert.equal(result.credentials.profile, profile);
      } finally { plugin.dispose(); }
    }
  } finally { globalThis.fetch = original; }
});

test('browser sign-in expiry stays bounded and disposal aborts the browser capture', async t => {
  let signal;
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true } }, {
    captureBrowser: async (_directory, options) => {
      signal = options.signal;
      return new Promise((_resolve, reject) => signal.addEventListener('abort', () => reject(new Error('fixture aborted')), { once: true }));
    },
  });
  try {
    const method = plugin.services[0].authMethods[0];
    const flow = await method.connect({ config: {} });
    assert.deepEqual(await method.poll({ pending: flow.pending }), { wait: true });
    const future = Date.now() + 600001;
    t.mock.method(Date, 'now', () => future);
    await assert.rejects(method.poll({ pending: flow.pending }), { code: 'signin_expired' });
  } finally { plugin.dispose(); }
  assert.equal(signal.aborted, true);
});


test('explicit reconnect does not wait for the sixty-second silent sign-in deadline', async t => {
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'], now: 0 });
  const calls = [], profile = '44444444-4444-4444-8444-444444444444';
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true } }, {
    captureBrowser: async (directory, options) => {
      calls.push({ directory, silent: options.silent, at: Date.now() });
      return new Promise((_resolve, reject) => {
        if (options.silent) setTimeout(() => reject(new Error('fixture silent sign-in expired')), 60_000);
        options.signal.addEventListener('abort', () => reject(new Error('fixture cancelled')), { once: true });
      });
    },
  });
  try {
    const method = plugin.services[0].authMethods[0];
    const flow = await method.connect({ config: {}, connection: { credentials: { profile, bundle: bundle() } } });
    assert.deepEqual(calls, [{ directory: path.join('/unused', 'profiles', profile), silent: false, at: 0 }]);
    assert.deepEqual(await method.poll({ pending: flow.pending }), { wait: true });
    t.mock.timers.tick(60_000);
    await new Promise(resolve => setImmediate(resolve));
    assert.equal(calls.length, 1, 'a delayed second browser must never be opened');
  } finally {
    plugin.dispose();
    await new Promise(resolve => setImmediate(resolve));
    t.mock.timers.reset();
  }
});

test('background recovery stays silent and never opens an interactive fallback', async () => {
  const calls = [];
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true } }, {
    captureBrowser: async (_directory, options) => { calls.push(options.silent); throw new Error('fixture requires user interaction'); },
  });
  try {
    const method = plugin.services[0].authMethods[0];
    await assert.rejects(method.credentialProvider.provide({ credentials: { profile: '44444444-4444-4444-8444-444444444444', bundle: bundle() } }, { forceAuthentication: true }), { code: 'signin_required' });
    assert.deepEqual(calls, [true]);
  } finally { plugin.dispose(); }
});

for (const shared of [undefined, { id: 'synthetic-shared-profile' }]) {
  test(`reconnect rejects a different browser identity (${shared ? 'shared' : 'legacy'} profile)`, async () => {
    const original = globalThis.fetch;
    const calls = [];
    globalThis.fetch = async () => { throw new Error('Account mismatch must be rejected before token exchange'); };
    const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true } }, {
      captureBrowser: async (_directory, options) => { calls.push(options.silent); return { ...bundle(), identity: { tenant, oid: '55555555-5555-4555-8555-555555555555' } }; },
    });
    try {
      const method = plugin.services[0].authMethods[0];
      const flow = await method.connect({ config: {}, browserProfile: shared, connection: { credentials: { profile: '44444444-4444-4444-8444-444444444444', bundle: bundle() } } });
      await new Promise(resolve => setImmediate(resolve));
      await assert.rejects(method.poll({ pending: flow.pending }), { code: 'account_mismatch' });
      assert.deepEqual(calls, [false]);
    } finally { await plugin.dispose(); globalThis.fetch = original; }
  });
}

test('shared-profile Connect and Reconnect start visibly without a silent deadline', async t => {
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'], now: 0 });
  const profile = '44444444-4444-4444-8444-444444444444';
  const shared = { id: 'synthetic-shared-profile' };
  try {
    for (const reconnect of [false, true]) {
      const calls = [];
      let signal;
      const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true }, browserProfiles: {} }, {
        captureBrowser: async (_directory, options) => {
          calls.push({ silent: options.silent, shared: options.sharedProfile, at: Date.now() });
          signal = options.signal;
          return new Promise((_resolve, reject) => {
            if (options.silent) setTimeout(() => reject(new Error('synthetic silent timeout')), 60_000);
            signal.addEventListener('abort', () => reject(new Error('synthetic cancellation')), { once: true });
          });
        },
      });
      try {
        const method = plugin.services[0].authMethods[0];
        const started = Date.now();
        const flow = await method.connect({ config: {}, browserProfile: shared, ...(reconnect ? { connection: { credentials: { profile, bundle: bundle() } } } : {}) });
        assert.deepEqual(calls, [{ silent: false, shared, at: started }]);
        assert.ok(!flow.device.instructions.includes('headlessly'));
        assert.deepEqual(await method.poll({ pending: flow.pending }), { wait: true });
        t.mock.timers.tick(60_000);
        await new Promise(resolve => setImmediate(resolve));
        assert.equal(calls.length, 1);
        await method.cancel(flow.pending);
        assert.equal(signal.aborted, true);
        await assert.rejects(method.poll({ pending: flow.pending }), { code: 'signin_expired' });
      } finally { await plugin.dispose(); }
    }
  } finally { t.mock.timers.reset(); }
});

test('shared-profile background recovery stays silent', async () => {
  const shared = { id: 'synthetic-shared-profile' }, calls = [];
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true }, browserProfiles: { forConnection: () => shared } }, {
    captureBrowser: async (_directory, options) => { calls.push(options); throw new Error('synthetic interaction required'); },
  });
  try {
    const method = plugin.services[0].authMethods[0];
    await assert.rejects(method.credentialProvider.provide({ browserProfileId: shared.id, credentials: { profile: '44444444-4444-4444-8444-444444444444', bundle: bundle() } }, { forceAuthentication: true }), { code: 'signin_required' });
    assert.equal(calls.length, 1); assert.equal(calls[0].silent, true); assert.equal(calls[0].sharedProfile, shared);
  } finally { await plugin.dispose(); }
});

for (const [id, backend, scope] of [['sharepoint', 'graph', 'Sites.Read.All'], ['outlook-calendar', 'graph', 'Calendars.Read'], ['outlook-mail', 'outlook', 'Mail.ReadWrite']]) {
  test(`${id} forced retry adopts the current source session`, async () => {
    const original = globalThis.fetch, calls = [], saved = [];
    const resource = backend === 'graph' ? graph : outlook;
    const current = { ...bundle(), refreshToken: 'new-session', scope: `${graph}/User.Read ${graph}/${scope}` };
    globalThis.fetch = async (url, opts) => {
      if (!String(url).includes('/token')) return response({ id: oid });
      assert.equal(opts.body.get('refresh_token'), 'new-session');
      return response({ access_token: 'new-resource', refresh_token: 'rotated-session', token_type: 'Bearer', expires_in: 3600, scope: `${graph}/User.Read ${resource}/${scope}` });
    };
    try {
      const method = createConsumerAuth({ credentials: { obtain: async (ref, opts) => { calls.push(opts.forceAuthentication); return { format: FORMAT, bundle: current, account: { id: `${tenant}:${oid}` } }; } } }, { id, scopes: [scope] });
      const result = await method.token({ methodId: method.id, config: { authenticationSource: 'synthetic-peer', backend }, credentials: { ...bundle(), resources: { outlook: { accessToken: 'cached-outlook', expiresAt: Date.now() + 3600000, scope: `${outlook}/Mail.ReadWrite` } } } }, { force: true, persistCredentials: value => saved.push(value) });
      assert.equal(result.accessToken, 'new-resource'); assert.deepEqual(calls, [false]);
      if (backend === 'outlook') assert.ok(saved.every(value => value.resources?.outlook?.accessToken === 'new-resource'));
      else { assert.equal(result.credentials.resources.outlook.expiresAt, 0); assert.equal(result.credentials.resources.outlook.scope, `${outlook}/Mail.ReadWrite`); }
    } finally { globalThis.fetch = original; }
  });
}

test('failed Outlook acquisition preserves durable permissions and recovers on the next request', async () => {
  const original = globalThis.fetch;
  let transient = true;
  const stale = { ...bundle(), refreshToken: 'stale', resources: { outlook: { accessToken: 'expired', expiresAt: 0, scope: `${outlook}/Mail.ReadWrite` } } };
  let durable = stale;
  globalThis.fetch = async (url, opts) => {
    if (!String(url).includes('/token')) return response({ id: oid });
    if (opts.body.get('refresh_token') === 'stale') return response({ error: 'invalid_grant' }, 400);
    if (transient) return response({ error: 'temporarily_unavailable' }, 503);
    return response({ access_token: 'recovered', refresh_token: 'rotated', token_type: 'Bearer', expires_in: 3600, scope: `${outlook}/Mail.ReadWrite` });
  };
  try {
    const method = createConsumerAuth({ credentials: { obtain: async () => ({ format: FORMAT, bundle: bundle(), account: { id: `${tenant}:${oid}` } }) } }, { id: 'outlook-mail', scopes: ['Mail.ReadWrite'] });
    const invoke = () => method.token({ methodId: method.id, config: { backend: 'outlook', authenticationSource: 'synthetic-peer' }, credentials: durable }, { persistCredentials: value => { durable = value; } });
    await assert.rejects(invoke(), { code: 'refresh_rejected' });
    assert.equal(durable, stale);
    transient = false;
    assert.equal((await invoke()).accessToken, 'recovered');
    assert.equal(durable.refreshToken, 'rotated');
    assert.equal(durable.resources.outlook.accessToken, 'recovered');
  } finally { globalThis.fetch = original; }
});

for (const code of ['peer_offline', 'account_mismatch', 'cancelled', 'permission_denied']) {
  test(`forced retry only falls back for peer_offline (${code})`, async () => {
    const original = globalThis.fetch;
    let exchanges = 0;
    globalThis.fetch = async () => { exchanges++; return response({ access_token: 'offline-renewal', token_type: 'Bearer', expires_in: 3600, scope: `${graph}/User.Read ${outlook}/Mail.ReadWrite` }); };
    try {
      const method = createConsumerAuth({ credentials: { obtain: async () => { throw Object.assign(new Error('synthetic rejection'), { code }); } } }, { id: 'outlook-mail', scopes: ['Mail.ReadWrite'] });
      const result = method.token({ methodId: method.id, config: { backend: 'outlook', authenticationSource: 'synthetic-peer' }, credentials: bundle() }, { force: true });
      if (code === 'peer_offline') assert.equal((await result).accessToken, 'offline-renewal');
      else await assert.rejects(result, { code });
      assert.equal(exchanges, code === 'peer_offline' ? 1 : 0);
    } finally { globalThis.fetch = original; }
  });
}

test('failed reconnect logs one safe diagnostic, preserves credentials and can immediately retry the same profile', async () => {
  const original = globalThis.fetch;
  globalThis.fetch = async url => String(url).includes('/token')
    ? response({ access_token: 'fixture-access', refresh_token: 'fixture-renewed', token_type: 'Bearer', expires_in: 3600, scope: `${graph}/User.Read` })
    : response({ id: oid, mail: 'fixture@example.test' });
  const connection = { credentials: { profile: '44444444-4444-4444-8444-444444444444', bundle: bundle() } };
  const previous = structuredClone(connection.credentials);
  const shared = { id: 'fixture-profile' }; let captures = 0;
  const logs = [];
  const failure = Object.assign(new Error('fixture-secret'), { code: 'browser_exited', browserFailure: { exitCode: null, signal: 'SIGSEGV', ready: true, expectedShutdown: false, stderr: 'fixture-secret' } });
  const plugin = setupAuthentication({ dataDir: '/unused', settings: {}, capabilities: { deviceBrowser: true }, browserProfiles: {}, log: { warn: line => logs.push(line) } }, {
    captureBrowser: async (_directory, options) => {
      assert.equal(options.sharedProfile, shared); assert.equal(options.silent, false);
      if (++captures === 1) { options.diagnostics.phase('cookies_seed'); throw failure; }
      return bundle();
    },
  });
  try {
    const method = plugin.services[0].authMethods[0];
    const flow = await method.connect({ config: {}, connection, browserProfile: shared });
    await new Promise(resolve => setImmediate(resolve));
    await assert.rejects(method.poll({ pending: flow.pending }), error => error === failure);
    assert.equal(logs.length, 1);
    assert.deepEqual(JSON.parse(logs[0].slice('Browser sign-in diagnostic '.length)), { phase: 'cookies_seed', exitCode: null, signal: 'SIGSEGV', ready: true, expectedShutdown: false });
    assert.ok(!logs[0].includes('fixture-secret'));
    assert.deepEqual(connection.credentials, previous);
    const retry = await method.connect({ config: {}, connection, browserProfile: shared });
    let result;
    for (let i = 0; i < 20; i++) {
      result = await method.poll({ pending: retry.pending });
      if (!result.wait) break;
      await new Promise(resolve => setImmediate(resolve));
    }
    assert.equal(result.credentials.profile, previous.profile);
    assert.equal(result.credentials.bundle.refreshToken, 'fixture-renewed');
    assert.equal(result.credentials.coreProfile, true);
    assert.deepEqual(connection.credentials, previous);
    assert.equal(logs.length, 1, 'successful retry emits no failure diagnostic');
  } finally { await plugin.dispose(); globalThis.fetch = original; }
});
