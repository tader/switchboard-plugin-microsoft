import { test } from 'node:test';
import assert from 'node:assert/strict';
import { captureDiagnostics } from '../plugins/microsoft-authentication/lib/browser-diagnostics.js';
const parsed = line => JSON.parse(line.slice('Browser sign-in diagnostic '.length));

test('one bounded diagnostic excludes messages, paths, URLs, payloads and extra fields', () => {
  const logs = [], diagnostics = captureDiagnostics(line => logs.push(line));
  const error = Object.assign(new Error('fixture-secret'), { browserFailure: { exitCode: null, signal: 'SIGSEGV', ready: true, expectedShutdown: false, stderr: 'fixture-secret', credentials: 'fixture-secret', path: '/fixture-secret', url: 'https://fixture.invalid/fixture-secret' }, payload: { secret: 'fixture-secret' } });
  diagnostics.phase('cookies_seed'); diagnostics.failed(error);
  diagnostics.phase('context_dispose');
  for (let i = 0; i < 1000; i++) diagnostics.report(error);
  assert.equal(logs.length, 1);
  assert.ok(logs[0].length < 256);
  assert.ok(!logs[0].includes('fixture-secret'));
  assert.deepEqual(parsed(logs[0]), { phase: 'cookies_seed', exitCode: null, signal: 'SIGSEGV', ready: true, expectedShutdown: false });
});

test('core terminal notification freezes the phase before command rejection and cleanup', async () => {
  const logs = [], diagnostics = captureDiagnostics(line => logs.push(line));
  let terminal; const failure = new Promise(resolve => { terminal = resolve; });
  const error = Object.assign(new Error('fixture-secret'), { browserFailure: { exitCode: 17, signal: null, ready: true, expectedShutdown: false } });
  diagnostics.observe({ failure }); diagnostics.phase('capture_wait');
  terminal(error); await Promise.resolve();
  diagnostics.phase('context_dispose'); diagnostics.failed(error); diagnostics.report(error);
  assert.deepEqual(parsed(logs[0]), { phase: 'capture_wait', exitCode: 17, signal: null, ready: true, expectedShutdown: false });
});

test('unknown fields, types and phases fail closed without formatting the error', () => {
  for (const detail of [undefined, { exitCode: 'fixture-secret', signal: 'SIGSEGV fixture-secret', ready: 'true', expectedShutdown: 1 }, { exitCode: Infinity, signal: {}, ready: {}, expectedShutdown: [] }]) {
    const logs = [], diagnostics = captureDiagnostics(line => logs.push(line));
    const error = { browserFailure: detail, get message() { throw Error('Must not access original message'); } };
    diagnostics.phase('fixture-secret'); diagnostics.report(error);
    assert.deepEqual(parsed(logs[0]), { phase: 'browser_start', exitCode: null, signal: null, ready: null, expectedShutdown: null });
  }
});

test('absent legacy diagnostics, throwing getters and unavailable logging preserve the outcome', () => {
  const logs = [], diagnostics = captureDiagnostics(line => logs.push(line));
  diagnostics.observe({});
  diagnostics.phase('page_create');
  diagnostics.report({ get browserFailure() { throw Error('fixture-secret'); } });
  assert.equal(parsed(logs[0]).phase, 'page_create'); assert.ok(!logs[0].includes('fixture-secret'));
  assert.doesNotThrow(() => captureDiagnostics(() => { throw Error('logger unavailable'); }).report(new Error('fixture-secret')));
});
