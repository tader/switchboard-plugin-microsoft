export type CapturePhase = 'browser_start' | 'context_create' | 'cookies_read' | 'cookies_seed' | 'page_create' | 'network_setup' | 'autoattach_setup' | 'navigation' | 'capture_wait' | 'cookies_read_updated' | 'cookies_persist' | 'context_dispose' | 'cache_clear' | 'browser_close';
export interface CaptureDiagnostics {
  phase(value: CapturePhase): void;
  failed(error: unknown): void;
  observe(browser: { failure?: Promise<unknown> }): void;
  report(error: unknown): void;
}
export function captureDiagnostics(log?: (record: string) => void): CaptureDiagnostics;
