import { test } from 'node:test';
import assert from 'node:assert/strict';
import { captureRefreshResponse } from '../plugins/microsoft-authentication/lib/browser.js';
import { CLIENT_ID } from '../plugins/microsoft-authentication/lib/session.js';
import { acquireBrowserRefresh } from '../plugins/microsoft-authentication/lib/browser.js';
import { captureDiagnostics } from '../plugins/microsoft-authentication/lib/browser-diagnostics.js';

function fixture({ origin = 'https://outlook.cloud.microsoft', host = 'login.microsoftonline.com', clientId = CLIENT_ID, autoResponse = true } = {}) {
  const listeners = new Set();
  const tenant = '11111111-1111-4111-8111-111111111111', oid = '22222222-2222-4222-8222-222222222222';
  const url = `https://${host}/${tenant}/oauth2/v2.0/token`;
  const emit = (method, params, sessionId = 'page') => { for (const listener of listeners) listener({ sessionId: sessionId ?? undefined, method, params }); };
  let navigated; const navigation = new Promise(resolve => { navigated = resolve; });
  const complete = () => {
      emit('Network.requestWillBeSent', { requestId: 'token', request: { method: 'POST', url, headers: { Origin: origin }, postData: new URLSearchParams({ client_id: clientId, grant_type: 'authorization_code' }).toString() } });
      emit('Network.responseReceived', { requestId: 'token', response: { status: 200, url } });
      emit('Network.loadingFinished', { requestId: 'token' });
  };
  const page = { sessionId: 'page', targetId: 'primary', async call(method) {
    if (method === 'Page.navigate') { navigated(); if (autoResponse) queueMicrotask(complete); }
    if (method === 'Network.getResponseBody') return { body: JSON.stringify({ refresh_token: 'fixture-refresh-secret', id_token: `e30.${Buffer.from(JSON.stringify({ tid: tenant, oid })).toString('base64url')}.fixture` }) };
    if (method === 'Page.getFrameTree') return { frameTree: { frame: { url: 'https://outlook.cloud.microsoft/' } } };
    return {};
  } };
  const cdp = { async call() { return {}; }, subscribe(listener) { listeners.add(listener); return () => listeners.delete(listener); }, exit: new Promise(() => {}) };
  return { page, cdp, listeners, emit, navigation, complete };
}

test('capture binds a Microsoft HTTPS token response to the observed Outlook client and origin', async () => {
  const f = fixture();
  const value = await captureRefreshResponse(f.page, f.cdp, { timeout: 100 });
  assert.equal(value.refreshToken, 'fixture-refresh-secret');
  assert.equal(value.clientId, CLIENT_ID); assert.equal(value.origin, 'https://outlook.cloud.microsoft');
  assert.equal(value.sourceGrant, 'authorization_code'); assert.equal(f.listeners.size, 0);
});

test('foreign hosts, clients and origins never yield captured credentials', async () => {
  for (const options of [{ host: 'login.microsoftonline.com.evil.example' }, { clientId: 'another-client' }, { origin: 'https://evil.example' }]) {
    const f = fixture(options);
    await assert.rejects(captureRefreshResponse(f.page, f.cdp, { timeout: 5 }), { code: 'refresh_capture_timeout' });
    assert.equal(f.listeners.size, 0);
  }
});

test('cancelling capture removes token listeners and never returns partial credentials', async () => {
  const f = fixture(), controller = new AbortController(); controller.abort();
  await assert.rejects(captureRefreshResponse(f.page, f.cdp, { timeout: 100, signal: controller.signal }), { code: 'refresh_check_cancelled' });
  assert.equal(f.listeners.size, 0);
});

test('Teams capture accepts only the Teams client paired with a Teams origin', async () => {
  const clientId = '5e3ce6c0-2b1f-4285-8d4b-75ee78787346';
  const f = fixture({ clientId, origin: 'https://teams.microsoft.com' });
  assert.equal((await captureRefreshResponse(f.page, f.cdp, { app: 'teams', timeout: 100 })).clientId, clientId);
  for (const options of [{ clientId, origin: 'https://outlook.cloud.microsoft' }, { clientId: CLIENT_ID, origin: 'https://teams.microsoft.com' }]) {
    const wrong = fixture(options);
    await assert.rejects(captureRefreshResponse(wrong.page, wrong.cdp, { app: 'teams', timeout: 5 }), { code: 'refresh_capture_timeout' });
  }
});

test('core profile uses an ephemeral app context, preserves shared storage, and disposes it', async () => {
  const { acquireBrowserRefresh } = await import('../plugins/microsoft-authentication/lib/browser.js');
  const f = fixture({ clientId: '5e3ce6c0-2b1f-4285-8d4b-75ee78787346', origin: 'https://teams.microsoft.com' });
  const calls = [];
  f.cdp.call = async (method, args) => {
    calls.push([method, args]);
    if(method==='Target.createBrowserContext') return {browserContextId:'isolated'};
    if(method==='Storage.getCookies') return {cookies:[{name:'sso',value:'synthetic',domain:'login.microsoftonline.com',path:'/',size:10,session:true}]};
    return {};
  };
  f.cdp.page = async (url, context) => { assert.equal(context,'isolated'); return f.page; };
  let options;
  const sharedProfile={run:async(o,fn)=>{options=o;return fn(f.cdp,new AbortController().signal);}};
  const value=await acquireBrowserRefresh('/unused',{silent:true,sharedProfile});
  assert.equal(value.refreshToken,'fixture-refresh-secret');assert.equal(options.headless,true);
  assert.ok(!calls.some(([method])=>method==='Storage.clearDataForOrigin'));
  assert.equal(calls.filter(([method])=>method==='Storage.setCookies').length,2);
  assert.equal(calls.filter(([method])=>method==='Storage.setCookies')[0][1].cookies[0].size,undefined);
  assert.deepEqual(calls.at(-1),['Target.disposeBrowserContext',{browserContextId:'isolated'}]);
});

test('core temporary context is disposed when acquisition is cancelled', async () => {
  const { acquireBrowserRefresh }=await import('../plugins/microsoft-authentication/lib/browser.js');
  const f=fixture(),calls=[]; const controller=new AbortController();
  f.cdp.call=async method=>{calls.push(method);if(method==='Target.createBrowserContext')return {browserContextId:'isolated'};if(method==='Storage.getCookies')return {cookies:[]};return {};};
  f.cdp.page=async()=>{controller.abort();return f.page;};
  await assert.rejects(acquireBrowserRefresh('/unused',{silent:true,sharedProfile:{run:(_,fn)=>fn(f.cdp,controller.signal)}}),{code:'refresh_check_cancelled'});
  assert.equal(calls.at(-1),'Target.disposeBrowserContext');assert.equal(f.listeners.size,0);
});

for (const [method, params, sessionId] of [
  ['Target.detachedFromTarget', { sessionId: 'page', targetId: 'primary' }, null],
  ['Target.targetDestroyed', { targetId: 'primary' }, null],
  ['Target.detachedFromTarget', { sessionId: 'page' }, 'page'],
]) test(`${method} for the primary sign-in target fails promptly and removes capture listeners`, async () => {
  const f = fixture({ autoResponse: false });
  const capture = captureRefreshResponse(f.page, f.cdp, { timeout: 1000 });
  const check = assert.rejects(capture, { code: 'refresh_window_closed' });
  await f.navigation;
  f.emit(method, params, sessionId);
  await check;
  assert.equal(f.listeners.size, 0);
  // Reuse the same browser/controller immediately after the closed attempt.
  const retry = captureRefreshResponse(f.page, f.cdp, { timeout: 1000 });
  await new Promise(resolve => setImmediate(resolve));
  f.complete();
  assert.equal((await retry).refreshToken, 'fixture-refresh-secret');
  assert.equal(f.listeners.size, 0);
});

test('unrelated target detaches do not end sign-in or discard the primary page session', async () => {
  const f = fixture({ autoResponse: false });
  const capture = captureRefreshResponse(f.page, f.cdp, { timeout: 1000 });
  await f.navigation;
  f.emit('Target.attachedToTarget', { sessionId: 'worker', targetInfo: { type: 'worker' } });
  f.emit('Target.detachedFromTarget', { sessionId: 'worker', targetId: 'worker-target' });
  f.emit('Target.detachedFromTarget', { sessionId: 'sibling', targetId: 'sibling-target' }, null);
  f.emit('Target.targetDestroyed', { targetId: 'sibling-target' }, null);
  assert.equal(f.listeners.size, 1);
  f.complete();
  assert.equal((await capture).refreshToken, 'fixture-refresh-secret');
});

test('closing the primary target after successful token capture preserves the result', async () => {
  const f = fixture();
  const value = await captureRefreshResponse(f.page, f.cdp, { timeout: 100 });
  f.emit('Target.detachedFromTarget', { sessionId: 'page', targetId: 'primary' }, null);
  assert.equal(value.refreshToken, 'fixture-refresh-secret');
  assert.equal(f.listeners.size, 0);
});

test('closing the primary target during network setup stops capture before navigation', async () => {
  const f = fixture({ autoResponse: false });
  const call = f.page.call.bind(f.page); let navigations = 0;
  f.page.call = async (method, params) => {
    if (method === 'Network.enable') f.emit('Target.detachedFromTarget', { sessionId: 'page' }, null);
    if (method === 'Page.navigate') navigations++;
    return call(method, params);
  };
  await assert.rejects(captureRefreshResponse(f.page, f.cdp, { timeout: 1000 }), { code: 'refresh_window_closed' });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(navigations, 0); assert.equal(f.listeners.size, 0);
});

test('primary closure disposes the temporary context without copying partial cookies into the shared profile', async () => {
  const { acquireBrowserRefresh } = await import('../plugins/microsoft-authentication/lib/browser.js');
  const f = fixture({ autoResponse: false }), calls = [];
  f.cdp.call = async (method, params) => {
    calls.push([method, params]);
    if (method === 'Target.createBrowserContext') return { browserContextId: 'isolated' };
    if (method === 'Storage.getCookies') return { cookies: [] };
    return {};
  };
  f.cdp.page = async () => f.page;
  const acquisition = acquireBrowserRefresh('/unused', { sharedProfile: { run: (_, fn) => fn(f.cdp, new AbortController().signal) } });
  const check = assert.rejects(acquisition, { code: 'refresh_window_closed' });
  await f.navigation;
  f.emit('Target.detachedFromTarget', { sessionId: 'page' }, null);
  await check;
  assert.deepEqual(calls.filter(([method]) => method === 'Storage.setCookies'), [['Storage.setCookies', { browserContextId: 'isolated', cookies: [] }]]);
  assert.deepEqual(calls.at(-1), ['Target.disposeBrowserContext', { browserContextId: 'isolated' }]);
  assert.equal(f.listeners.size, 0);
});

for (const phase of ['context_create', 'cookies_read', 'cookies_seed', 'page_create', 'network_setup', 'autoattach_setup', 'navigation', 'cookies_read_updated', 'cookies_persist']) {
  test(`acquisition reports ${phase} before cleanup changes the active phase`, async () => {
    const f = fixture(), logs = [], diagnostics = captureDiagnostics(line => logs.push(line));
    const failure = new Error('fixture-secret');
    const step = name => { if (name === phase) throw failure; };
    f.cdp.call = async (method, params) => {
      if (method === 'Target.createBrowserContext') { step('context_create'); return { browserContextId: 'isolated' }; }
      if (method === 'Storage.getCookies') { step(params?.browserContextId ? 'cookies_read_updated' : 'cookies_read'); return { cookies: [] }; }
      if (method === 'Storage.setCookies') step(params.browserContextId ? 'cookies_seed' : 'cookies_persist');
      return {};
    };
    f.cdp.page = async () => { step('page_create'); return f.page; };
    const call = f.page.call.bind(f.page);
    f.page.call = async (method, params) => {
      step(({ 'Network.enable': 'network_setup', 'Target.setAutoAttach': 'autoattach_setup', 'Page.navigate': 'navigation' })[method]);
      return call(method, params);
    };
    const sharedProfile = { run: (_, fn) => fn(f.cdp, new AbortController().signal) };
    await assert.rejects(acquireBrowserRefresh('/unused', { app: 'outlook', sharedProfile, diagnostics }), error => { diagnostics.report(error); return true; });
    assert.equal(logs.length, 1);
    assert.equal(JSON.parse(logs[0].slice('Browser sign-in diagnostic '.length)).phase, phase);
    assert.ok(!logs[0].includes('fixture-secret'));
    assert.equal(f.listeners.size, 0);
  });
}

test('fatal browser failure while waiting retains its phase and metadata across run cleanup', async () => {
  const f = fixture({ autoResponse: false }), logs = [], diagnostics = captureDiagnostics(line => logs.push(line));
  let terminate;
  f.cdp.failure = new Promise(resolve => { terminate = resolve; });
  const controller = new AbortController();
  f.cdp.call = async method => method === 'Target.createBrowserContext' ? { browserContextId: 'isolated' } : { cookies: [] };
  f.cdp.page = async () => f.page;
  const sharedProfile = { async run(_, fn) {
    const work = fn(f.cdp, controller.signal);
    try { return await Promise.race([work, f.cdp.failure.then(error => { throw error; })]); }
    finally { controller.abort(); await work.catch(() => {}); }
  } };
  const error = Object.assign(new Error('fixture-secret'), { browserFailure: { exitCode: null, signal: 'SIGSEGV', ready: true, expectedShutdown: false } });
  const acquisition = acquireBrowserRefresh('/unused', { sharedProfile, diagnostics });
  const check = assert.rejects(acquisition, actual => { assert.equal(actual, error); diagnostics.report(actual); return true; });
  await f.navigation;
  await new Promise(resolve => setImmediate(resolve));
  terminate(error);
  await check;
  assert.deepEqual(JSON.parse(logs[0].slice('Browser sign-in diagnostic '.length)), { phase: 'capture_wait', exitCode: null, signal: 'SIGSEGV', ready: true, expectedShutdown: false });
  assert.equal(f.listeners.size, 0);
});

test('late navigation completion cannot overwrite a cookie-persistence failure phase', async () => {
  const f = fixture(), logs = [], diagnostics = captureDiagnostics(line => logs.push(line));
  let finishNavigation;
  const call = f.page.call.bind(f.page);
  f.page.call = async (method, params) => {
    if (method === 'Page.navigate') {
      const pending = new Promise(resolve => { finishNavigation = resolve; });
      await call(method, params);
      return pending;
    }
    return call(method, params);
  };
  f.cdp.call = async (method, params) => {
    if (method === 'Target.createBrowserContext') return { browserContextId: 'isolated' };
    if (method === 'Storage.setCookies' && !params.browserContextId) {
      finishNavigation({});
      await new Promise(resolve => setImmediate(resolve));
      throw Error('fixture-secret');
    }
    return { cookies: [] };
  };
  f.cdp.page = async () => f.page;
  await assert.rejects(acquireBrowserRefresh('/unused', { app: 'outlook', diagnostics, sharedProfile: { run: (_, fn) => fn(f.cdp, new AbortController().signal) } }), error => { diagnostics.report(error); return true; });
  assert.equal(JSON.parse(logs[0].slice('Browser sign-in diagnostic '.length)).phase, 'cookies_persist');
});
