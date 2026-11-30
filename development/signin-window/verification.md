# Primary sign-in window closure

The capture owns the page returned by `cdp.page`, including the temporary app
context created for a shared profile. Closing that page can leave Chrome alive.
Its flattened `Target.detachedFromTarget` event is browser-scoped and identifies
the detached session in `params.sessionId`; filtering on the outer session first
lost this event. The capture then waited for a token, process exit or deadline.

Capture now subscribes before network setup. A detach of the primary session or
destruction of the primary target ends capture with `refresh_window_closed` and
“Microsoft sign-in window closed. Try again to sign in.” Worker, iframe and
unrelated-page detaches do not end capture. The temporary context is disposed
on failure; its partial cookies are not copied into the shared profile. Once a
valid token response has settled capture, later target closure cannot replace
that result.

## Verification

macOS 27.2 arm64, Node 24.22.3:

- TypeScript check passed; all 338 plugin tests passed at concurrency 2.
- New regressions reproduced the old capture timeout before the fix. They cover
  browser-scoped primary detachment/destruction, primary closure during network
  setup, unrelated detaches followed by successful capture, immediate retry,
  listener/context cleanup, no partial cookie copy, and completed token capture.
- An authentication-method test verifies polling reports window closure without
  modifying previous credentials, then completes a retry with the same profile.
- Existing account-mismatch, cancellation, successful reconnect, credential
  rotation and HTTP renewal coverage also passes.

`scripts/rehearse-signin-window.ts` runs the real shared-profile acquisition
against a core checkout supplied through `SWITCHBOARD_ROOT`. It replaces only
the provider navigation with a local synthetic page, uses a synthetic cookie,
and closes actual page targets through CDP. It does not sign in, exchange tokens,
or inspect any existing browser profile. Temporary profiles are removed at exit.

The visible rehearsal passed for both managed and legacy profiles with Chrome
for Testing 159.0.8154.6. Closing an unrelated target left capture pending;
closing the primary target reported window closure in 811 ms and 676 ms while
Chrome still answered commands. Core cleanup then exited the owned browser PID,
and immediate reuse of the original profile retained the synthetic cookie.
This exercised a real window/target lifecycle, not `Browser.close`; the window
was closed through CDP, not by a native pointer/keyboard gesture.

For this disposable test only, the browser executable wrapper added
`--password-store=basic --use-mock-keychain`, flags also used by
[Playwright's Chromium launcher](https://github.com/microsoft/playwright/blob/main/packages/playwright-core/src/server/chromium/chromiumSwitches.ts).
Unmodified installed Chrome 158.0.8127.88 reported window closure but timed out
on retry; Chrome for Testing without those flags timed out in `Storage.setCookies`.
The controlled run does not establish the cause of those unmodified desktop
failures. Production browser arguments and existing profile encryption settings
were not changed.

## Dependency and remaining checks

Both this change and core PR #79 are needed for the issue's complete recovery:
this plugin ends the capture when its own window closes; core must retain the
profile lease until the owned browser has been reaped after control loss.
Core's real-helper regressions verify a TERM-resistant browser exits before
lease settlement and that the same profile can immediately be retried.

Windows native execution remains for the core x64/ARM browser CI and independent
review; it was not performed on this Mac. The affected host's runtime, plugin,
OS and browser versions, packaged-app behavior and approved Microsoft test-account
sign-in still need confirmation from the affected host’s owner. No work credentials or session data
were used in fixtures, logs or this record.

Using flawless-ui-ux, reviewed the new window-specific error and the existing
poll-to-form recovery in source. The wording describes the closed sign-in window
without claiming Chrome exited. The form retains the connection and exposes
Continue; polling receives the failure after cleanup, so retry cannot race the
previous lease. Rendered dialog layout, native focus and screen-reader behavior
remain unverified.

## Bounded capture diagnostics

Each failed browser acquisition now emits at most one small warning through the
existing plugin log, whose in-memory ring retains at most 200 entries. Successful
acquisitions emit none. The record has five fixed fields: a capture-phase enum,
allowlisted numeric exit code and signal, readiness, and expected shutdown. Older
core versions remain supported with null lifecycle fields. No error message,
stack, stderr, URL, CDP payload, profile path, account identifier or credential is
formatted. Logging failures cannot replace the authentication outcome.

Core's optional terminal-failure promise records the active phase before command
rejection or context cleanup. Local capture errors are recorded before finally
blocks. A completed navigation response cannot reset the phase after capture has
already settled. Only browser acquisition is wrapped: account identity checks
and HTTP credential renewal retain their existing behavior.

Tests cover each shared-context acquisition step, native-style failure while
waiting for capture, phase retention through cleanup, one record after repeated
report calls, secret sentinels, invalid metadata, unavailable/throwing loggers,
and older cores without diagnostics. Authentication-method coverage verifies a
failed reconnect logs once, preserves previous credentials, and immediately
completes a successful retry with the same profile without an additional warning.
These tests use synthetic browser/provider data only. They do not establish the
cause of any native browser crash. Independent review precedes new packaging.

TypeScript passed. The full plugin suite passed all 352 tests on Node 24.22.3.
A subsequently added late-navigation regression also passed with the entire
24-test browser file; the full suite was not repeated for that additional test.
