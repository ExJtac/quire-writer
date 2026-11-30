import type { PasswordResult, PasswordAttempt } from './word-password-worker';
import type { ProtectWordRequest, ProtectWordResult } from './word-encrypt-worker';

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

export const protectWordMarkup = `
  <dialog id="word-protect" class="app-dialog" aria-labelledby="word-protect-title" aria-describedby="word-protect-hint">
    <form>
      <h2 id="word-protect-title">Save password-protected DOCX</h2>
      <p id="word-protect-hint" class="dialog-hint">The password protects the exported copy. Quire keeps an editable draft on this device.</p>
      <label for="word-protect-password">Password</label>
      <input id="word-protect-password" type="password" autocomplete="new-password" maxlength="255" required>
      <label for="word-protect-confirm">Confirm password</label>
      <input id="word-protect-confirm" type="password" autocomplete="new-password" maxlength="255" required>
      <p id="word-protect-status" class="dialog-hint" role="status"></p>
      <div class="dialog-actions">
        <button id="word-protect-cancel" type="button">Cancel</button>
        <button class="primary" type="submit">Save protected copy</button>
      </div>
    </form>
  </dialog>`;

export function bindProtectWord(dialog: HTMLDialogElement) {
  const form = dialog.querySelector('form')!;
  const password = dialog.querySelector<HTMLInputElement>('#word-protect-password')!;
  const confirmation = dialog.querySelector<HTMLInputElement>('#word-protect-confirm')!;
  const status = dialog.querySelector('#word-protect-status')!;
  dialog.querySelector('#word-protect-cancel')!.addEventListener('click', () => dialog.close());
  return () => new Promise<string | undefined>((resolve) => {
    form.reset();
    status.textContent = '';
    let value: string | undefined;
    dialog.addEventListener('close', () => {
      form.onsubmit = null;
      form.reset();
      resolve(value);
    }, { once: true });
    form.onsubmit = (event) => {
      event.preventDefault();
      if (!password.value) return;
      if (password.value !== confirmation.value) {
        status.textContent = 'The passwords do not match.';
        confirmation.focus();
        return;
      }
      value = password.value;
      dialog.close();
    };
    dialog.showModal();
    password.focus();
  });
}

export async function protectWord(file: Blob, password: string): Promise<Blob> {
  if (file.size >= maxEncryptedBytes) throw new Error('Save a smaller document to create a protected copy of 128 MB or less.');
  const worker = new Worker(new URL('./word-encrypt-worker.ts', import.meta.url), { type: 'module' });
  try {
    const bytes = await new Promise<ArrayBuffer>((resolve, reject) => {
      const failed = () => reject(new Error('Quire could not create the password-protected copy.'));
      worker.onmessage = ({ data }: MessageEvent<ProtectWordResult>) => {
        if (data.kind !== 'protected') failed();
        else resolve(data.bytes);
      };
      worker.onerror = failed;
      worker.onmessageerror = failed;
      worker.postMessage({ file, password } satisfies ProtectWordRequest);
    });
    if (bytes.byteLength > maxEncryptedBytes) throw new Error('Save a smaller document to create a protected copy of 128 MB or less.');
    return new Blob([bytes], { type: file.type });
  } finally {
    worker.terminate();
  }
}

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
