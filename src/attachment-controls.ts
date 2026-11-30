import { attachmentPreview, fileSize, type Attachment } from './attachments';
import { bindAttachmentPreview } from './attachment-preview';

export const attachmentMarkup = `
  <dialog id="attachment-dialog" class="app-dialog attachment-dialog" aria-labelledby="attachment-title">
    <form method="dialog">
      <h2 id="attachment-title">Document attachments</h2>
      <div class="attachment-toolbar">
        <button class="primary" id="attach-files" type="button">Attach files…</button>
        <input id="attachment-input" type="file" multiple aria-label="Select attachments" hidden>
        <p class="dialog-hint" id="attachment-notice" role="status" hidden></p>
        <button id="attachment-retry" type="button" hidden>Refresh shared attachments</button>
      </div>
      <div class="attachment-layout">
        <div id="attachment-list" aria-label="Attached files"></div>
        <section id="attachment-selection" aria-labelledby="attachment-name" hidden>
          <h3 id="attachment-name"></h3>
          <div id="attachment-preview"></div>
          <p id="attachment-preview-status" class="dialog-hint" role="status"></p>
          <div class="dialog-actions">
            <button id="attachment-insert-media" type="button" hidden>Insert media link</button>
            <button id="attachment-download" type="button">Download attachment</button>
            <button id="attachment-remove" type="button">Remove attachment</button>
          </div>
        </section>
      </div>
      <p id="attachment-status" class="dialog-hint" role="status"></p>
      <div class="dialog-actions"><button id="attachment-done">Done</button></div>
    </form>
  </dialog>`;

type AttachmentActions = {
  items: () => readonly Attachment[];
  editable: () => boolean;
  shared?: { ready: () => boolean; notice: () => string; canRetry: () => boolean; refresh: () => Promise<void> };
  add: (files: File[]) => Promise<void>;
  remove: (attachment: Attachment) => Promise<void>;
  read: (attachment: Attachment) => Promise<ArrayBuffer>;
  insertMedia?: (attachment: Attachment) => void;
  download: (attachment: Attachment) => Promise<boolean>;
};

export function bindAttachments(dialog: HTMLDialogElement) {
  const list = dialog.querySelector('#attachment-list')!;
  const selection = dialog.querySelector<HTMLElement>('#attachment-selection')!;
  const name = dialog.querySelector('#attachment-name')!;
  const player = bindAttachmentPreview(dialog.querySelector('#attachment-preview')!, dialog.querySelector('#attachment-preview-status')!);
  const status = dialog.querySelector('#attachment-status')!;
  const notice = dialog.querySelector<HTMLElement>('#attachment-notice')!;
  const retry = dialog.querySelector<HTMLButtonElement>('#attachment-retry')!;
  const input = dialog.querySelector<HTMLInputElement>('#attachment-input')!;
  const attach = dialog.querySelector<HTMLButtonElement>('#attach-files')!;
  const insertMedia = dialog.querySelector<HTMLButtonElement>('#attachment-insert-media')!;
  const download = dialog.querySelector<HTMLButtonElement>('#attachment-download')!;
  const remove = dialog.querySelector<HTMLButtonElement>('#attachment-remove')!;
  const done = dialog.querySelector<HTMLButtonElement>('#attachment-done')!;
  let actions: AttachmentActions | undefined;
  let selected: Attachment | undefined;
  let busy = false;
  let pendingRefresh = false;

  function showStatus(text: string, error = false): void {
    status.textContent = text;
    status.classList.toggle('error', error);
  }

  function showPreview(attachment: Attachment): void {
    const read = actions?.read;
    if (read) void player.show(attachment, read);
  }

  function enable(locked: boolean): void {
    busy = locked;
    attach.disabled = input.disabled = locked || !actions?.editable();
    remove.disabled = locked || !actions?.editable() || !selected;
    const format = selected && attachmentPreview(selected);
    insertMedia.hidden = !actions?.insertMedia || !format || format.tag === 'img';
    insertMedia.disabled = locked || !actions?.editable();
    download.disabled = locked || !selected;
    done.disabled = locked;
    retry.disabled = locked;
    for (const button of list.querySelectorAll('button')) button.disabled = locked;
  }

  function render(preferred = selected?.id): void {
    const items = actions?.items() ?? [];
    const next = items.find((item) => item.id === preferred) ?? items[0];
    const changed = next?.id !== selected?.id || next?.digest !== selected?.digest;
    selected = next;
    selection.hidden = !selected;
    name.textContent = selected?.name ?? '';
    const shared = actions?.shared;
    notice.hidden = !shared;
    notice.textContent = shared?.notice() ?? '';
    retry.hidden = !shared?.canRetry();
    list.replaceChildren();
    if (!items.length && (!shared || shared.ready())) {
      const empty = document.createElement('p');
      empty.className = 'dialog-hint';
      empty.textContent = 'This document has no attachments.';
      list.append(empty);
    }
    for (const item of items) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'attachment-row';
      button.setAttribute('aria-pressed', String(item.id === selected?.id));
      const title = document.createElement('span');
      title.textContent = item.name;
      const size = document.createElement('small');
      size.textContent = fileSize(item.size);
      size.setAttribute('aria-hidden', 'true');
      button.append(title, size);
      button.addEventListener('click', () => {
        // Update selection in place so keyboard focus stays on the clicked row.
        for (const row of list.querySelectorAll('button')) row.setAttribute('aria-pressed', String(row === button));
        if (selected?.id === item.id) return;
        selected = item;
        name.textContent = item.name;
        enable(busy);
        showPreview(item);
      });
      list.append(button);
    }
    enable(busy);
    if (changed) {
      if (selected) showPreview(selected);
      else player.clear();
    }
  }

  async function perform(action: () => Promise<void>): Promise<void> {
    if (busy) return;
    enable(true);
    showStatus('');
    try {
      await action();
    } catch (error) {
      render();
      showStatus(error instanceof Error ? error.message : String(error), true);
    } finally {
      enable(false);
      if (pendingRefresh) {
        pendingRefresh = false;
        render();
      }
    }
  }

  function addFiles(files: File[]): void {
    const handler = actions;
    if (!files.length || !handler?.editable()) return;
    void perform(async () => {
      showStatus('Saving attachments…');
      const count = handler.items().length;
      await handler.add(files);
      render(handler.items()[count]?.id);
      showStatus(files.length === 1 ? 'Attachment added.' : 'Attachments added.');
    });
  }

  attach.addEventListener('click', () => input.click());
  input.addEventListener('change', () => {
    const files = Array.from(input.files ?? []);
    input.value = '';
    addFiles(files);
  });
  retry.addEventListener('click', () => {
    const shared = actions?.shared;
    if (shared) void perform(async () => { await shared.refresh(); render(); });
  });
  dialog.addEventListener('dragover', (event) => {
    if (!event.dataTransfer?.types.includes('Files')) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = actions?.editable() && !busy ? 'copy' : 'none';
  });
  dialog.addEventListener('drop', (event) => {
    if (!event.dataTransfer?.types.includes('Files')) return;
    event.preventDefault();
    addFiles(Array.from(event.dataTransfer.files));
  });
  insertMedia.addEventListener('click', () => {
    if (!actions?.insertMedia || !actions.editable() || !selected) return;
    try {
      actions.insertMedia(selected);
      dialog.close();
    } catch (error) {
      showStatus(error instanceof Error ? error.message : String(error), true);
    }
  });
  download.addEventListener('click', () => {
    const handler = actions;
    const attachment = selected;
    if (!handler || !attachment) return;
    void perform(async () => {
      if (await handler.download(attachment)) showStatus('Attachment exported.');
    });
  });
  remove.addEventListener('click', () => {
    const handler = actions;
    const attachment = selected;
    if (!handler?.editable() || !attachment) return;
    void perform(async () => {
      await handler.remove(attachment);
      render();
      showStatus('Attachment removed.');
    });
  });
  dialog.addEventListener('cancel', (event) => { if (busy) event.preventDefault(); });
  dialog.addEventListener('close', () => {
    actions = undefined;
    selected = undefined;
    pendingRefresh = false;
    player.clear();
  });

  return {
    open(next: AttachmentActions) {
      actions = next;
      showStatus('');
      dialog.showModal();
      render();
    },
    refresh() {
      if (!dialog.open) return;
      if (busy) pendingRefresh = true;
      else render();
    },
  };
}
