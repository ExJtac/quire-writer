export type VbaModule = { name: string; kind: string; readOnly: boolean; private: boolean } &
  ({ source: string; error?: never } | { source?: never; error: string });
export type VbaInventory = { name: string; modules: VbaModule[]; access: 'visible' | 'protected' | 'unknown' };
export type VbaResponse = { inventory: VbaInventory } | { error: string };

export function inspectVba(project: ArrayBuffer, signal: AbortSignal): Promise<VbaInventory> {
  if (project.byteLength > 16 * 1024 * 1024) return Promise.reject(new Error('VBA projects over 16 MB can be preserved but are too large to inspect.'));
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL('./vba-inspector-worker.ts', import.meta.url), { type: 'module' });
    const finish = () => {
      worker.terminate();
      clearTimeout(timeout);
      signal.removeEventListener('abort', abort);
    };
    const abort = () => { finish(); reject(new DOMException('The VBA inspector was closed.', 'AbortError')); };
    const timeout = setTimeout(() => {
      finish();
      reject(new Error('The VBA project took too long to inspect.'));
    }, 30_000);
    if (signal.aborted) { abort(); return; }
    signal.addEventListener('abort', abort, { once: true });
    worker.addEventListener('message', ({ data }: MessageEvent<VbaResponse>) => {
      finish();
      if ('error' in data) reject(new Error(data.error));
      else resolve(data.inventory);
    });
    worker.addEventListener('error', () => {
      finish();
      reject(new Error('The VBA inspector could not start.'));
    });
    try {
      const copy = project.slice(0);
      worker.postMessage(copy, [copy]);
    } catch (error) {
      finish();
      reject(error);
    }
  });
}
