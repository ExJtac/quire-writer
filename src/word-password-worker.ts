import { decryptDocxIfNeeded } from 'superdoc/quire-word-crypto';

export type PasswordAttempt = { file: File; password: string };
export type PasswordResult = { kind: 'open'; bytes: ArrayBuffer } | { kind: 'wrong' | 'unsupported' | 'invalid' };

const worker = self as unknown as {
  onmessage: ((event: MessageEvent<PasswordAttempt>) => void) | null;
  postMessage: (response: PasswordResult, transfers?: Transferable[]) => void;
};

worker.onmessage = async ({ data: { file, password } }) => {
  try {
    const result = await decryptDocxIfNeeded(await file.arrayBuffer(), { password });
    const bytes = new Uint8Array(result.data).buffer;
    worker.postMessage({ kind: 'open', bytes }, [bytes]);
  } catch (error) {
    const code = error && typeof error === 'object' && 'code' in error ? error.code : '';
    worker.postMessage({ kind: code === 'DOCX_PASSWORD_INVALID' ? 'wrong' : code === 'DOCX_ENCRYPTION_UNSUPPORTED' ? 'unsupported' : 'invalid' });
  }
};
