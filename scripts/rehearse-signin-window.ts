/** Exercise actual target closure through the shared-profile capture flow.
 * Uses synthetic local pages/cookies only; never navigates to an account service.
 * SWITCHBOARD_ROOT must point to a core checkout with dependencies installed.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { acquireBrowserRefresh } from '../plugins/microsoft-authentication/lib/browser.js';

assert.ok(process.env.SWITCHBOARD_ROOT, 'Set SWITCHBOARD_ROOT to a core checkout');
const root = path.resolve(process.env.SWITCHBOARD_ROOT);
const load = (file: string) => import(pathToFileURL(path.join(root, file)).href);
const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'signin-window-'));
process.env.SWITCHBOARD_DATA_DIR = dir;
process.env.SWITCHBOARD_PUBLIC_URL = 'http://localhost';
const headless = !process.argv.includes('--visible');
const { initDb, run } = await load('server/db.ts');
const { initKey } = await load('server/crypto.ts');
const { createUser } = await load('server/users.ts');
const core = await load('server/browser-profiles.ts');
const { findBrowser } = await load('server/authentication-browser.ts');
initKey(); initDb();
const user = createUser('synthetic-owner', 'admin');
const executable = await findBrowser(process.env.SWITCHBOARD_TEST_BROWSER);
console.log(JSON.stringify({ platform: process.platform, arch: process.arch, node: process.version, headless }));
try {
  for (const legacy of [false, true]) {
    const id = legacy ? 'legacy' : 'managed', flow = `flow-${id}`;
    run('INSERT INTO browser_profiles(id,user_id,browser_path,managed,legacy_plugin,legacy_path,created_at) VALUES(?,?,?,?,?,?,?)', id, user.id, executable, Number(!legacy), legacy ? 'fixture' : null, legacy ? 'synthetic-profile' : null, Date.now());
    const lease = await core.reserveBrowserProfile(user.id, 'fixture', flow, id);
    let browserPid: number | undefined;
    try {
      const sharedProfile = { run: (options: any, operation: any) => lease.run({ ...options, headless }, async (browser: any, signal: AbortSignal) => {
        const info = await browser.call('SystemInfo.getProcessInfo');
        browserPid = info.processInfo.find((entry: any) => entry.type === 'browser')?.id;
        assert.ok(browserPid, 'owned browser PID is known');
        await browser.call('Storage.setCookies', { cookies: [{ name: 'fixture', value: 'synthetic-session', domain: 'fixture.invalid', path: '/', expires: Date.now() / 1000 + 3600 }] });
        let primary: any, context: string | undefined, navigate!: () => void;
        const navigated = new Promise<void>(resolve => { navigate = resolve; });
        const wrapped = {
          call: browser.call.bind(browser), subscribe: browser.subscribe.bind(browser), exit: browser.exit,
          async page(url: string, browserContextId?: string) {
            context = browserContextId;
            const page = primary = await browser.page(url, browserContextId);
            return { sessionId: page.sessionId, targetId: page.targetId, async call(method: string, params?: any) {
              if (method !== 'Page.navigate') return page.call(method, params);
              const result = await page.call(method, { ...params, url: 'data:text/html,<title>Synthetic sign-in window</title><p>Disposable sign-in test</p>' });
              navigate(); return result;
            } };
          },
        };
        let settled = false;
        const capture = operation(wrapped, signal).then(() => { settled = true; return new Error('Unexpected account capture'); }, (error: Error) => { settled = true; return error; });
        const earlyError = await Promise.race([navigated.then(() => null), capture]);
        if (earlyError) throw earlyError;
        assert.equal(typeof (await browser.call('Browser.getWindowForTarget', { targetId: primary.targetId })).windowId, 'number');
        const unrelated = await browser.page('about:blank', context);
        await browser.call('Target.closeTarget', { targetId: unrelated.targetId });
        await browser.call('Browser.getVersion');
        assert.equal(settled, false, 'unrelated target closure cannot cancel sign-in');
        const closedAt = Date.now();
        await browser.call('Target.closeTarget', { targetId: primary.targetId });
        const error = await capture;
        assert.equal(error.code, 'refresh_window_closed');
        assert.ok((await browser.call('Browser.getVersion')).product, 'the browser survives the window closure');
        console.log(`${id}: primary window closure reported in ${Date.now() - closedAt}ms while browser stayed controllable`);
        throw error;
      }) };
      await assert.rejects(acquireBrowserRefresh('/unused', { sharedProfile }), { code: 'refresh_window_closed' });
      assert.throws(() => process.kill(browserPid!, 0), 'browser must be gone when the failed lease settles');
      const cookies = await lease.run({ headless }, async (browser: any) => (await browser.call('Storage.getCookies')).cookies);
      assert.ok(cookies.some((cookie: any) => cookie.name === 'fixture' && cookie.value === 'synthetic-session'));
      console.log(`${id}: owned browser exited; immediate original-profile retry preserved the synthetic cookie`);
    } finally { await core.releaseBrowserFlow(flow); }
  }
} finally {
  await core.stopBrowserProfiles();
  await fs.rm(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
}
