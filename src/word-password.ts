import type { PasswordResult, PasswordAttempt } from './word-password-worker';

const officeContainer = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const maxEncryptedBytes = 128 * 1024 * 1024;

export const wordPasswordMarkup = `
  <dialog id="word-password" class="app-dialog" aria-labelledby="word-password-title" aria-describedby="word-password-hint">
    <form>
      <h2 id="word-password-title">Open password-protected Word file</h2>
      <p id="word-password-name" class="dialog-hint"></p>
      <p id="word-password-hint" class="dialog-hint">Opening creates an unencrypted editable copy on this device.</p>
      <label for="word-password-value">Document password</label>
      <input id="word-password-value" type="password" autocomplete="off" required>
      <p id="word-password-status" class="dialog-hint" role="status"></p>
      <div class="dialog-actions">
        <button id="word-password-cancel" type="button">Cancel</button>
        <button id="word-password-unlock" class="primary" type="submit">Open protected file</button>
      </div>
    </form>
  </dialog>`;

export function bindWordPassword(dialog: HTMLDialogElement) {
  const form = dialog.querySelector('form')!;
  const name = dialog.querySelector('#word-password-name')!;
  const status = dialog.querySelector('#word-password-status')!;
  const password = dialog.querySelector<HTMLInputElement>('#word-password-value')!;
  const submit = dialog.querySelector<HTMLButtonElement>('#word-password-unlock')!;
  const cancel = dialog.querySelector<HTMLButtonElement>('#word-password-cancel')!;
  cancel.addEventListener('click', () => dialog.close());

  return async (file: File, format: string | undefined): Promise<File | undefined> => {
    if (!/^(docx|dotx|docm|dotm)$/.test(format ?? '')) return file;
    const signature = new Uint8Array(await file.slice(0, officeContainer.length).arrayBuffer());
    if (!officeContainer.every((byte, index) => signature[index] === byte)) return file;
    if (file.size > maxEncryptedBytes) throw new Error('Choose a password-protected Word file of 128 MB or less.');
    return new Promise((resolve, reject) => {
      const worker = new Worker(new URL('./word-password-worker.ts', import.meta.url), { type: 'module' });
      let opened: File | undefined;
      let failure: Error | undefined;
      name.textContent = file.name;
      status.textContent = '';
      password.disabled = submit.disabled = false;
      password.value = '';
      dialog.addEventListener('close', () => {
        worker.terminate();
        form.onsubmit = null;
        password.value = '';
        if (failure) reject(failure);
        else resolve(opened);
      }, { once: true });
      form.onsubmit = (event) => {
        event.preventDefault();
        if (submit.disabled || !password.value) return;
        worker.postMessage({ file, password: password.value } satisfies PasswordAttempt);
        password.value = '';
        password.disabled = submit.disabled = true;
        status.classList.remove('error');
        status.textContent = 'Unlocking the document…';
      };
      worker.onmessage = ({ data }: MessageEvent<PasswordResult>) => {
        if (!dialog.open) return;
        if (data.kind === 'wrong') {
          password.disabled = submit.disabled = false;
          status.classList.add('error');
          status.textContent = 'The document password is incorrect.';
          password.focus();
          return;
        }
        if (data.kind === 'open') opened = new File([data.bytes], file.name, { type: file.type, lastModified: file.lastModified });
        else failure = new Error(data.kind === 'unsupported'
          ? 'Quire opens files that use Office Agile Encryption. Open older encrypted formats in Word and save a new copy.'
          : 'Quire could not unlock this Word file. The file may be damaged.');
        dialog.close();
      };
      worker.onerror = () => {
        if (!dialog.open) return;
        failure = new Error('Quire could not start the Word password verifier.');
        dialog.close();
      };
      dialog.showModal();
      password.focus();
    });
  };
}
