// Fixed enums and scalar projection only: never format the original error.
const phases = new Set(['browser_start', 'context_create', 'cookies_read', 'cookies_seed', 'page_create', 'network_setup', 'autoattach_setup', 'navigation', 'capture_wait', 'cookies_read_updated', 'cookies_persist', 'context_dispose', 'cache_clear', 'browser_close']);
const signals = new Set(['SIGABRT', 'SIGBUS', 'SIGFPE', 'SIGHUP', 'SIGILL', 'SIGINT', 'SIGKILL', 'SIGPIPE', 'SIGQUIT', 'SIGSEGV', 'SIGSYS', 'SIGTERM', 'SIGTRAP', 'SIGXCPU', 'SIGXFSZ', 'SIGBREAK']);
const object = value => value !== null && (typeof value === 'object' || typeof value === 'function');

export function captureDiagnostics(log) {
  let phase = 'browser_start', reported = false;
  const failures = new WeakMap();
  const failed = error => { if (object(error) && !failures.has(error)) failures.set(error, phase); };
  return {
    phase(value) { if (phases.has(value)) phase = value; },
    failed,
    observe(browser) {
      // Core resolves this before rejecting pending calls or starting cleanup,
      // so later finally blocks cannot replace the phase of the original error.
      try { browser.failure?.then(failed, failed); } catch {}
    },
    report(error) {
      if (reported) return;
      reported = true;
      const record = { phase: object(error) && failures.get(error) || phase, exitCode: null, signal: null, ready: null, expectedShutdown: null };
      try {
        const detail = error?.browserFailure;
        if (detail) {
          if (typeof detail.exitCode === 'number' && Number.isInteger(detail.exitCode) && detail.exitCode >= -2147483648 && detail.exitCode <= 4294967295) record.exitCode = detail.exitCode;
          if (typeof detail.signal === 'string' && signals.has(detail.signal)) record.signal = detail.signal;
          if (typeof detail.ready === 'boolean') record.ready = detail.ready;
          if (typeof detail.expectedShutdown === 'boolean') record.expectedShutdown = detail.expectedShutdown;
        }
      } catch {}
      // The existing plugin log is bounded to 200 entries. Exactly one small
      // record per capture attempt; diagnostics must not alter its outcome.
      try { log?.('Browser sign-in diagnostic ' + JSON.stringify(record)); } catch {}
    },
  };
}
