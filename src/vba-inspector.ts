import { vbaProjectLimit } from './vba-compression';

export type VbaModule = { name: string; kind: string; readOnly: boolean; private: boolean } &
  ({ source: string; error?: never } | { source?: never; error: string });
export type VbaInventory = { name: string; modules: VbaModule[]; access: 'visible' | 'protected' | 'unknown' };
export type VbaAdd = { kind: 'add'; name: string; source: string };
export type VbaChange = VbaAdd | { kind: 'edit'; moduleIndex: number; source: string };
export type VbaRequest = { project?: ArrayBuffer; change?: VbaChange };
export type VbaResult = { inventory: VbaInventory; project?: ArrayBuffer };
export type VbaResponse = VbaResult | { error: string };

export function readVba(project: ArrayBuffer | undefined, signal: AbortSignal, change?: VbaChange): Promise<VbaResult> {
  if (project && project.byteLength > vbaProjectLimit) return Promise.reject(new Error('VBA projects over 16 MB can be preserved but are too large to open in the VBA editor.'));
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
      reject(new Error('The VBA project took too long to process.'));
    }, 30_000);
    if (signal.aborted) { abort(); return; }
    signal.addEventListener('abort', abort, { once: true });
    worker.addEventListener('message', ({ data }: MessageEvent<VbaResponse>) => {
      finish();
      if ('error' in data) reject(new Error(data.error));
      else resolve(data);
    });
    worker.addEventListener('error', () => {
      finish();
      reject(new Error('The VBA inspector could not start.'));
    });
    try {
      const copy = project?.slice(0);
      worker.postMessage({ project: copy, change } satisfies VbaRequest, copy ? [copy] : []);
    } catch (error) {
      finish();
      reject(error);
    }
  });
}
