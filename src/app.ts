import '@fontsource-variable/manrope';
import './styles.css';
import './print';
import { attachmentMarkup, bindAttachments } from './attachment-controls';
import { packageAttachments } from './attachment-package';
import { readAttachmentFiles, type Attachment } from './attachments';
import {
  archiveName, DOCX, documentName, downloadName, importedDocumentName, loadWordFile, saveWordTemplate, starterDocument,
  styledDocument, wordFormats, type LegacyWordFormat, type MacroFormat, type WordFormat,
} from './docx';
import { connectRoom, localCollaborationServer, newInvitation, type SharedRoom } from './coauthor';
import { invitationLabels } from './collaboration-invitations';
import { bindDocumentMedia, documentMediaId, documentMediaLink, documentMediaMarkup } from './document-media';
import { documentCaretHasFocus, handleSequenceFieldInput, insertRunningPageField, insertSectionBreak, loadEditor, prepareMediaLink, prepareMergeField, prepareVbaEdits, selectedDocumentText, type DocumentMode,
  type EditorView } from './editor';
import { drawIcons } from './icons';
import { bindPageLayout, pageLayoutMarkup } from './layout-controls';
import { mergeDocuments } from './mail-merge';
import { bindMailMerge, mailMergeMarkup } from './mail-merge-controls';
import { mailingEnvelopes } from './mailing-envelopes';
import { mailingLabels } from './mailing-labels';
import { openMacroDocument, saveMacroDocument } from './macro-word';
import { maxReviewQuote } from './review-contract';
import { bindReview, reviewMarkup } from './review-controls';
import {
  listPersonalTemplates, listVersions, readDraft, readDrafts, readPersonalTemplate, readVersion, removePersonalTemplate,
  savePersonalTemplate, saveVersion, writeDraft, type DraftExtras, type DraftSummary, type LoadedAttachmentBytes,
  type SavedDocument,
} from './storage';
import { bindTemplates, templateMarkup } from './template-controls';
import { bindVbaInspector, vbaMarkup } from './vba-controls';
import { bindProtectWord, bindWordPassword, protectWord, protectWordMarkup, wordPasswordMarkup } from './word-password';

declare global {
  interface Window {
    quireDesktop?: {
      saveDocx: (name: string, bytes: ArrayBuffer) => Promise<boolean>;
      saveDocm: (name: string, bytes: ArrayBuffer) => Promise<boolean>;
      saveDotx: (name: string, bytes: ArrayBuffer) => Promise<boolean>;
      saveDotm: (name: string, bytes: ArrayBuffer) => Promise<boolean>;
      saveLegacyWord: (name: string, bytes: ArrayBuffer, format: LegacyWordFormat) => Promise<boolean>;
      importLegacyWord: (bytes: ArrayBuffer, format: LegacyWordFormat) => Promise<ArrayBuffer>;
      saveZip: (name: string, bytes: ArrayBuffer) => Promise<boolean>;
      saveAttachment: (name: string, bytes: ArrayBuffer) => Promise<boolean>;
      print: () => Promise<void>;
    };
  }
}

const app = document.querySelector<HTMLDivElement>('#app')!;
app.innerHTML = `
  <header class="app-header">
    <div class="app-identity"><span class="app-mark" aria-hidden="true">Q</span><span>Quire<span class="brand-detail"> Writer</span></span></div>
    <div class="file-heading">
      <input id="doc-name" aria-label="Document name" autocomplete="off" spellcheck="false" maxlength="140" disabled>
      <div class="save-indicator" id="save-indicator" role="status"><span></span><span id="save-label">Opening workspace…</span></div>
    </div>
    <div class="app-actions">
      <button class="icon-button outline-toggle" title="Toggle document sidebar" aria-label="Toggle document sidebar" aria-controls="sidebar" aria-expanded="true" data-action="sidebar"><i data-lucide="panel-left"></i></button>
      <details class="file-menu" id="file-menu">
        <summary>File <i data-lucide="chevron-down"></i></summary>
        <div class="menu-items">
          <button data-action="new"><i data-lucide="file-plus-2"></i>New document</button>
          <button data-action="templates"><i data-lucide="file-text"></i>Templates…</button>
          <button data-action="open"><i data-lucide="folder-open"></i>Open Word file…</button>
          <button data-action="download"><i data-lucide="download"></i>Save DOCX as…</button>
          <button data-action="save-protected">Save password-protected DOCX…</button>
          <button data-action="save-macro" id="save-macro-action" hidden>Save DOCM with VBA…</button>
          <button data-action="save-template">Save Word template (.dotx)…</button>
          <button data-action="save-macro-template" id="save-macro-template-action" hidden>Save Word template with VBA (.dotm)…</button>
          <button data-action="keep-template">Add to My templates</button>
          <button data-action="inspect-vba" id="inspect-vba-action">Create VBA project…</button>
          ${window.quireDesktop ? '<button data-action="save-legacy">Save Word 97–2003 (.doc)…</button>' +
            '<button data-action="save-legacy-template">Save Word 97–2003 template (.dot)…</button>' : ''}
          <button data-action="duplicate"><i data-lucide="file-text"></i>Duplicate local draft</button>
          <button data-action="save-version">Save a version</button>
          <button data-action="history">Version history…</button>
          <button data-action="coauthor" id="coauthor-menu">Share and coauthor…</button>
          <button data-action="print"><i data-lucide="printer"></i>Print / Save as PDF…</button>
        </div>
      </details>
      <button class="primary" data-action="download" aria-label="Save DOCX" disabled><i data-lucide="download"></i><span>Save DOCX</span></button>
      <input id="file-input" type="file" accept="${Object.entries(wordFormats).flatMap(([extension, format]) => ['.' + extension, format.mime]).join(',')}${window.quireDesktop ? ',.doc,.dot,application/msword' : ''}" hidden>
    </div>
  </header>
  <section class="tools" aria-label="Editing controls">
    <div class="document-controls">
      <details class="file-menu quick-menu">
        <summary>Document <i data-lucide="chevron-down"></i></summary>
        <div class="menu-items">
          <button data-action="heading-1">Apply Heading 1</button>
          <button data-action="heading-2">Apply Heading 2</button>
          <button data-action="heading-3">Apply Heading 3</button>
          <button data-action="page-layout">Page layout…</button>
          <button data-action="page-break">Insert page break</button>
          <button data-action="section-break">Insert section break after paragraph</button>
          <button data-action="page-number">Insert page number</button>
          <button data-action="total-page-number">Insert total pages</button>
          <button data-action="ruler">Toggle ruler</button>
          <button data-action="formatting-marks">Toggle formatting marks</button>
          <button data-action="comment">Add comment…</button>
          <button data-action="shared-review" id="shared-review-action" hidden>Review comments…</button>
          <button data-action="footnote">Insert footnote…</button>
          <button data-action="endnote">Insert endnote…</button>
          <button data-action="attachments">Attachments…</button>
          <button data-action="mail-merge">Mail merge…</button>
        </div>
      </details>
    </div>
    <div id="toolbar-host"></div>
    <div class="mode-picker">
      <select id="mode" aria-label="Document mode" disabled>
        <option value="editing">Editing</option>
        <option value="suggesting">Suggesting</option>
        <option value="viewing">Viewing</option>
      </select>
      <i data-lucide="chevron-down"></i>
    </div>
  </section>
  <div class="workspace">
    <aside class="sidebar" id="sidebar" aria-label="Document sidebar">
      <section class="sidebar-section">
        <h2><i data-lucide="list-tree"></i> Outline</h2>
        <div id="outline"><p class="sidebar-hint">Headings appear here as you write.</p></div>
      </section>
      <section class="sidebar-section attachment-section">
        <button class="draft-row" data-action="attachments">
          <span>Attachments</span><span id="attachment-count" class="attachment-count" hidden></span>
        </button>
      </section>
      <section class="sidebar-section draft-section">
        <div class="section-heading">
          <h2><i data-lucide="folder-open"></i> Local drafts</h2>
          <button class="icon-button small" title="New document" aria-label="New document" data-action="new"><i data-lucide="plus"></i></button>
        </div>
        <div id="drafts"><p class="sidebar-hint">Saved drafts appear here.</p></div>
      </section>
    </aside>
    <main class="canvas" id="canvas" aria-label="Document workspace" aria-busy="true">
      <div id="editor-host"></div>
      <p id="placeholder">Opening document…</p>
    </main>
  </div>
  <dialog id="annotation-dialog" class="app-dialog" aria-labelledby="annotation-title">
    <form method="dialog">
      <h2 id="annotation-title"></h2>
      <label id="annotation-label" for="annotation-text"></label>
      <textarea id="annotation-text" rows="4" required></textarea>
      <div class="dialog-actions">
        <button type="button" id="cancel-annotation">Cancel</button>
        <button class="primary" id="annotation-submit" value="add"></button>
      </div>
    </form>
  </dialog>
  <dialog id="history-dialog" class="app-dialog" aria-labelledby="history-title">
    <form method="dialog">
      <h2 id="history-title">Version history</h2>
      <div id="version-list"></div>
      <div class="dialog-actions">
        <button class="primary">Close</button>
      </div>
    </form>
  </dialog>
  <dialog id="coauthor-dialog" class="app-dialog coauthor-dialog" aria-labelledby="coauthor-title">
    <form method="dialog">
      <h2 id="coauthor-title">Share and coauthor</h2>
      <section id="coauthor-connect">
        <label>Collaboration server <input id="coauthor-server" type="url" spellcheck="false" autocomplete="off"></label>
        <p class="dialog-hint">Starting a shared session uploads this document and its attachments to the selected server.</p>
        <div class="dialog-actions"><button data-action="coauthor-start" type="button">Start sharing</button></div>
        <label>Invitation to join <input id="coauthor-join" type="url" spellcheck="false" autocomplete="off"></label>
        <div class="dialog-actions"><button data-action="coauthor-join" type="button">Join document</button></div>
      </section>
      <section id="coauthor-connected" hidden>
        <p id="coauthor-connection" role="status"></p>
        <label><span id="coauthor-invite-label">Editor invitation</span> <input id="coauthor-invite" type="url" spellcheck="false" readonly></label>
        <p id="coauthor-role-hint" class="dialog-hint">Anyone with this invitation can edit the shared document.</p>
        <div class="dialog-actions">
          <button data-action="coauthor-leave" type="button">Leave shared session</button>
          <button data-action="coauthor-copy" type="button" class="primary">Copy invitation</button>
        </div>
        <section id="coauthor-share-view" hidden>
          <div class="dialog-actions"><button data-action="coauthor-make-view" type="button">Get view-only invitation</button></div>
          <div id="coauthor-view-link" hidden>
            <label>View-only invitation <input id="coauthor-view-invite" type="url" spellcheck="false" readonly></label>
            <p class="dialog-hint">Recipients can read the live document and download its attachments.</p>
            <div class="dialog-actions"><button data-action="coauthor-copy-view" type="button">Copy view-only invitation</button></div>
          </div>
        </section>
        <section id="coauthor-share-comment" hidden>
          <div class="dialog-actions"><button data-action="coauthor-make-comment" type="button">Get commenter invitation</button></div>
          <div id="coauthor-comment-link" hidden>
            <label>Commenter invitation <input id="coauthor-comment-invite" type="url" spellcheck="false" readonly></label>
            <p class="dialog-hint">Recipients can post review comments, read the document, and download attachments.</p>
            <div class="dialog-actions"><button data-action="coauthor-copy-comment" type="button">Copy commenter invitation</button></div>
          </div>
        </section>
      </section>
      <div class="dialog-actions"><button>Done</button></div>
    </form>
  </dialog>
  ${pageLayoutMarkup}
  ${mailMergeMarkup}
  ${attachmentMarkup}
  ${documentMediaMarkup}
  ${templateMarkup}
  ${vbaMarkup}
  ${reviewMarkup}
  ${wordPasswordMarkup}
  ${protectWordMarkup}
  <footer class="status-bar">
    <div class="document-stats"><span id="pages">Page —</span><span id="words">— words</span></div>
    <span class="notice" id="notice" role="status"></span>
    <div class="zoom-controls">
      <button class="icon-button small" title="Zoom out" aria-label="Zoom out" data-action="zoom-out"><i data-lucide="minus"></i></button>
      <button id="zoom" class="zoom-value" title="Fit page width" aria-label="Fit page width" data-action="fit">—</button>
      <button class="icon-button small" title="Zoom in" aria-label="Zoom in" data-action="zoom-in"><i data-lucide="plus"></i></button>
    </div>
  </footer>
`;

function element<T extends HTMLElement>(id: string): T {
  return document.getElementById(id) as T;
}

const nameInput = element<HTMLInputElement>('doc-name');
const fileInput = element<HTMLInputElement>('file-input');
const modeInput = element<HTMLSelectElement>('mode');
const toolbarHost = element('toolbar-host');
const canvas = element('canvas');
const editorHost = element('editor-host');
const draftsPanel = element('drafts');
const outlinePanel = element('outline');
const annotationDialog = element<HTMLDialogElement>('annotation-dialog');
const annotationText = element<HTMLTextAreaElement>('annotation-text');
const historyDialog = element<HTMLDialogElement>('history-dialog');
const coauthorDialog = element<HTMLDialogElement>('coauthor-dialog');
const coauthorServer = element<HTMLInputElement>('coauthor-server');
const coauthorInvite = element<HTMLInputElement>('coauthor-invite');
const coauthorViewInvite = element<HTMLInputElement>('coauthor-view-invite');
coauthorServer.value = localCollaborationServer;
const pageLayoutDialog = element<HTMLDialogElement>('page-layout-dialog');
const showPageLayout = bindPageLayout(pageLayoutDialog);
const mailMergeDialog = element<HTMLDialogElement>('mail-merge-dialog');
const mailMerge = bindMailMerge(mailMergeDialog);
const attachmentDialog = element<HTMLDialogElement>('attachment-dialog');
const attachmentControls = bindAttachments(attachmentDialog);
const documentMedia = bindDocumentMedia(element('document-media'));
const vbaDialog = element<HTMLDialogElement>('vba-dialog');
const openVbaInspector = bindVbaInspector(vbaDialog, (name, file) => saveFile(name, file, 'attachment'));
const openReview = bindReview(element<HTMLDialogElement>('shared-review'));
const templateDialog = element<HTMLDialogElement>('template-dialog');
const showTemplates = bindTemplates(templateDialog, (template) => {
  void work(async () => openDocument(unsavedDocument(await styledDocument(template.blocks, template.palette), template.name)));
}, {
  list: listPersonalTemplates,
  use(id) {
    void work(async () => {
      const template = await readPersonalTemplate(id);
      if (!template) throw new Error('This template was removed from My templates.');
      await openDocument({
        ...unsavedDocument(template.file, template.name, { attachments: template.attachments }),
        attachmentBytes: template.attachmentBytes,
      });
    });
  },
  remove: removePersonalTemplate,
});

const annotationLabels = {
  comment: { title: 'Add comment', label: 'Comment' },
  footnote: { title: 'Insert footnote', label: 'Footnote' },
  endnote: { title: 'Insert endnote', label: 'Endnote' },
};
type AnnotationKind = keyof typeof annotationLabels;
let annotationKind: AnnotationKind = 'comment';
const status = element('save-indicator');
const actions = [...app.querySelectorAll<HTMLButtonElement>('button[data-action]')];

type Session = SavedDocument & {
  view: EditorView;
  room?: SharedRoom;
  attachmentBytes: Map<string, ArrayBuffer>;
  attachmentReads: Map<string, Promise<ArrayBuffer>>;
  changes: number;
  saved: number;
  edits: number;
  serializedEdits: number;
  pages: number;
  zoom: number;
};

let current: Session | undefined;
let busy = false;
let saveTimer: number | undefined;
let statsTimer: number | undefined;
let lastWrite: Promise<void> = Promise.resolve();
let drafts: DraftSummary[] = [];

function message(error: unknown): string {
  return error instanceof Error ? error.message : String(error ?? 'Unknown error');
}

function tell(text: string, error = false): void {
  const notice = element('notice');
  notice.textContent = text;
  notice.classList.toggle('error', error);
  // The full message is available even where the status bar needs to truncate it.
  notice.title = text;
}

function saveState(text: string, state: 'saved' | 'dirty' | 'error' = 'dirty'): void {
  element('save-label').textContent = text;
  status.dataset.state = state;
}

function setBusy(value: boolean): void {
  busy = value;
  canvas.setAttribute('aria-busy', String(value));
  const viewingShared = current?.room?.readOnly ?? false;
  nameInput.disabled = value || !current || viewingShared;
  modeInput.disabled = value || !current || viewingShared;
  actions.forEach((button) => {
    const action = button.dataset.action;
    button.disabled = action !== 'sidebar' && (value || (!current && action !== 'new' && action !== 'open' && action !== 'templates'));
  });
  editorHost.inert = value;
  toolbarHost.inert = value;
  draftsPanel.inert = value;
  element('placeholder').hidden = Boolean(current) || !value;
}

function renderDrafts(): void {
  const visible = drafts;
  draftsPanel.replaceChildren();
  for (const draft of visible) {
    const button = document.createElement('button');
    button.className = 'draft-row';
    button.type = 'button';
    button.dataset.draft = draft.id;
    button.title = draft.name;
    button.textContent = draft.name;
    if (draft.id === current?.id) button.setAttribute('aria-current', 'true');
    draftsPanel.append(button);
  }
  if (!visible.length) {
    const hint = document.createElement('p');
    hint.className = 'sidebar-hint';
    hint.textContent = 'Saved drafts appear here.';
    draftsPanel.append(hint);
  }
}

function renderStats(): void {
  const doc = current?.view.engine.activeEditor?.doc;
  if (!doc || !current) return;

  const info = doc.info({});
  element('words').textContent = `${info.counts.words.toLocaleString()} ${info.counts.words === 1 ? 'word' : 'words'}`;
  outlinePanel.replaceChildren();
  const fallbackText = info.outline.some(({ text }) => !text)
    ? new Map(doc.extract({}).blocks.map(({ nodeId, text }) => [nodeId, text]))
    : new Map<string, string>();
  for (const heading of info.outline) {
    const text = heading.text || fallbackText.get(heading.nodeId);
    if (!text?.trim()) continue;
    const button = document.createElement('button');
    button.className = 'heading-row';
    button.type = 'button';
    button.style.setProperty('--level', String(heading.level));
    button.textContent = text;
    button.title = text;
    button.addEventListener('click', () => void current?.view.engine.scrollToElement(heading.nodeId));
    outlinePanel.append(button);
  }
  if (!outlinePanel.childElementCount) {
    const hint = document.createElement('p');
    hint.className = 'sidebar-hint';
    hint.textContent = 'Headings appear here as you write.';
    outlinePanel.append(hint);
  }
}

function renderPages(session: Session): void {
  element('pages').textContent = `${session.pages} ${session.pages === 1 ? 'page' : 'pages'}`;
}

function renderZoom(session: Session): void {
  element('zoom').textContent = `${Math.round(session.zoom)}%`;
}

async function flush(session: Session): Promise<void> {
  const task = lastWrite.catch(() => {}).then(async () => {
    if (session.saved === session.changes) return;
    const changes = session.changes;
    const edits = session.edits;
    const name = session.name;
    const macros = session.macros;
    const attachments = session.attachments;
    const attachmentBytes = new Map(session.attachmentBytes);
    try {
      const file = session.serializedEdits === edits
        ? session.file
        : await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
      const draft = { id: session.id, name, revision: session.revision + 1, modified: Date.now() };
      await writeDraft({ ...draft, file, macros, macroFormat: session.macroFormat, attachments },
        session.revision, attachmentBytes);
      session.file = file;
      session.serializedEdits = edits;
      session.revision = draft.revision;
      session.modified = draft.modified;
      session.saved = changes;
      drafts = [draft, ...drafts.filter(({ id }) => id !== draft.id)];
      if (current === session) {
        renderDrafts();
        if (session.saved === session.changes) saveState('Saved on this device', 'saved');
      }
    } catch (error) {
      if (current === session) {
        saveState('Local save failed', 'error');
        tell(message(error), true);
      }
      throw error;
    }
  });
  lastWrite = task;
  return task;
}

function change(session: Session, edit: boolean): void {
  if (current !== session) return;
  if (edit) session.edits += 1;
  session.changes += 1;
  saveState('Saving locally…');
  window.clearTimeout(saveTimer);
  saveTimer = window.setTimeout(() => void flush(session).catch(() => {}), 650);
  if (edit) {
    window.clearTimeout(statsTimer);
    statsTimer = window.setTimeout(renderStats, 200);
  }
}

async function openDocument(
  draft: SavedDocument & Partial<LoadedAttachmentBytes>, sharing?: { room: SharedRoom; create: boolean },
): Promise<void> {
  const preceding = current;
  window.clearTimeout(saveTimer);
  if (preceding) await flush(preceding);

  // Keep the bytes for this tab's snapshot available even if another tab
  // removes the last persisted reference while this document is open.
  const attachmentBytes = new Map(draft.attachmentBytes);

  let session: Session | undefined;
  let pages = 1;
  let zoom = 86;
  const view = await loadEditor(draft.file, editorHost, toolbarHost, {
    changed: () => { if (session) change(session, true); },
    pagination: (value) => {
      pages = value;
      if (session) session.pages = value;
      if (session && session === current) renderPages(session);
    },
    zoom: (value) => {
      zoom = value;
      if (session) session.zoom = value;
      if (session && session === current) renderZoom(session);
    },
    error: (error) => { if (session === current) tell(message(error), true); },
  }, sharing && !sharing.create ? sharing.room : undefined);
  if (sharing) {
    try {
      const { room } = sharing;
      await room.attachments.refresh();
      if (sharing.create) {
        await view.engine.upgradeToCollaboration({ ydoc: room.doc, provider: room.provider });
        await room.publish(draft.name);
        const payloads = (draft.attachments ?? []).map((attachment) => {
          const bytes = attachmentBytes.get(attachment.digest);
          if (!bytes) throw new Error('“' + attachment.name + '” is missing from local storage.');
          return { attachment, bytes };
        });
        await room.attachments.upload(payloads);
      }
    } catch (error) {
      view.destroy();
      throw error;
    }
  }
  const joined = Boolean(sharing && !sharing.create);
  session = {
    ...draft, view, pages, zoom, room: sharing?.room,
    attachmentBytes, attachmentReads: new Map(),
    changes: draft.revision === 0 ? 1 : 0, saved: 0, edits: joined ? 1 : 0, serializedEdits: 0,
  };
  documentMedia.close();
  current = session;
  const opened = session;
  session.room?.attachments.subscribe(() => synchronizeSharedAttachments(opened));
  mailMerge.reset();
  try { preceding?.view.destroy(); } finally { preceding?.room?.close(); }
  view.canvas.classList.remove('staging');
  view.toolbar.classList.remove('staging');
  canvas.scrollTop = 0;
  canvas.scrollLeft = 0;
  modeInput.value = session.room?.readOnly ? 'viewing' : 'editing';
  nameInput.value = session.name;
  renderVbaActions(session);
  element('coauthor-menu').textContent = session.room ? 'Shared document…' : 'Share and coauthor…';
  element('shared-review-action').hidden = !session.room;
  document.title = `${session.name} · Quire Writer`;
  try { localStorage.setItem('quire.active-document', session.id); } catch { /* Private browser storage. */ }
  saveState(draft.revision ? 'Saved on this device' : 'Saving locally…', draft.revision ? 'saved' : 'dirty');
  renderDrafts();
  renderAttachmentCount(session);
  renderStats();
  renderPages(session);
  renderZoom(session);
  if (!draft.revision) void flush(session).catch(() => {});
}

function unsavedDocument(file: Blob, name: string, extras: DraftExtras = {}): SavedDocument {
  return { ...extras, id: crypto.randomUUID(), name, file, revision: 0, modified: Date.now() };
}

function renderVbaActions(session: Session): void {
  const saveMacro = element('save-macro-action');
  saveMacro.hidden = !session.macros && session.macroFormat !== 'docm';
  saveMacro.textContent = session.macros ? 'Save DOCM with VBA…' : 'Save DOCM…';
  const saveMacroTemplate = element('save-macro-template-action');
  saveMacroTemplate.hidden = !session.macros && session.macroFormat !== 'dotm';
  saveMacroTemplate.textContent = session.macros ? 'Save Word template with VBA (.dotm)…' : 'Save macro-enabled Word template (.dotm)…';
  element('inspect-vba-action').textContent = session.macros ? 'Inspect VBA project…' : 'Create VBA project…';
}

async function work(action: () => Promise<void>): Promise<void> {
  if (busy) return;
  tell('');
  setBusy(true);
  try {
    await action();
  } catch (error) {
    tell(message(error), true);
  } finally {
    setBusy(false);
  }
}

async function saveCopy(): Promise<void> {
  const session = current;
  if (!session) return;
  const filename = downloadName(nameInput.value);
  const blob = await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
  await saveFile(filename, await withAttachments(session, blob), 'docx');
}

async function saveProtectedCopy(): Promise<void> {
  const session = current;
  if (!session) return;
  const password = await requestExportPassword();
  if (password === undefined) return;
  tell('Encrypting the Word copy…');
  const blob = await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
  const protectedCopy = await protectWord(await withAttachments(session, blob), password);
  if (!await saveFile(downloadName(session.name), protectedCopy, 'docx')) tell('');
}

async function saveLegacyCopy(format: LegacyWordFormat): Promise<void> {
  const session = current;
  if (!session || !window.quireDesktop) return;
  const attachments = session.room ? await session.room.attachments.snapshot() : session.attachments;
  if (attachments?.length) throw new Error('Save in a modern Word format to keep this document’s attachments.');
  const filename = archiveName(nameInput.value, `.${format}`);
  const blob = await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
  const source = format === 'dot' ? await saveWordTemplate(blob) : blob;
  if (await window.quireDesktop.saveLegacyWord(filename, await source.arrayBuffer(), format)) tell(`Saved ${filename}`);
}

async function saveMacroCopy(format: MacroFormat): Promise<void> {
  const session = current;
  if (!session || (!session.macros && session.macroFormat !== format)) return;
  const filename = archiveName(nameInput.value, `.${format}`);
  const blob = await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
  await saveFile(filename, await withAttachments(session, await saveMacroDocument(blob, format, session.macros)), format);
}

async function saveTemplateCopy(): Promise<void> {
  const session = current;
  if (!session) return;
  const file = await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
  const template = await saveWordTemplate(file);
  await saveFile(archiveName(nameInput.value, '.dotx'), await withAttachments(session, template), 'dotx');
}

async function keepPersonalTemplate(): Promise<void> {
  const session = current;
  if (!session) return;
  const file = await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
  const { attachments, attachmentBytes } = await snapshotAttachments(session);
  await savePersonalTemplate({ id: crypto.randomUUID(), name: session.name, file, attachments, modified: Date.now() }, attachmentBytes);
  tell(`Added “${session.name}” to My templates.${session.macros ? ' VBA stays with this draft.' : ''}`);
}

async function saveFile(filename: string, blob: Blob, kind: WordFormat | 'zip' | 'attachment'): Promise<boolean> {
  if (window.quireDesktop) {
    const { saveDocx, saveDocm, saveDotx, saveDotm, saveZip, saveAttachment } = window.quireDesktop;
    const save = { docx: saveDocx, docm: saveDocm, dotx: saveDotx, dotm: saveDotm, zip: saveZip, attachment: saveAttachment }[kind];
    const saved = await save(filename, await blob.arrayBuffer());
    if (saved) tell(`Saved ${filename}`);
    return saved;
  }
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 30_000);
  tell(`Download started for ${filename}`);
  return true;
}

async function getAttachmentBytes(session: Session, attachment: Attachment): Promise<ArrayBuffer> {
  const bytes = session.attachmentBytes.get(attachment.digest);
  if (bytes) return bytes;
  const shared = session.room?.attachments;
  if (!shared) throw new Error('“' + attachment.name + '” is missing from local storage.');
  const pending = session.attachmentReads.get(attachment.digest);
  if (pending) return pending;
  const read = shared.read(attachment).then((downloaded) => {
    if (current === session && shared.files.some(({ digest }) => digest === attachment.digest)) {
      session.attachmentBytes.set(attachment.digest, downloaded);
      synchronizeSharedAttachments(session, false);
    }
    return downloaded;
  }).finally(() => { session.attachmentReads.delete(attachment.digest); });
  session.attachmentReads.set(attachment.digest, read);
  return read;
}

async function snapshotAttachments(session: Session): Promise<{ attachments: Attachment[]; attachmentBytes: Map<string, ArrayBuffer> }> {
  if (!session.room) return { attachments: session.attachments ?? [], attachmentBytes: session.attachmentBytes };
  const attachments = [...await session.room.attachments.snapshot()];
  const attachmentBytes = new Map<string, ArrayBuffer>();
  for (const attachment of attachments) {
    if (!attachmentBytes.has(attachment.digest)) attachmentBytes.set(attachment.digest, await getAttachmentBytes(session, attachment));
  }
  return { attachments, attachmentBytes };
}

async function withAttachments(session: Session, file: Blob): Promise<Blob> {
  const attachments = session.room ? await session.room.attachments.snapshot() : session.attachments ?? [];
  return packageAttachments(file, attachments, (attachment) => getAttachmentBytes(session, attachment));
}

function documentAttachments(session: Session): readonly Attachment[] {
  return session.room?.attachments.files ?? session.attachments ?? [];
}

function synchronizeSharedAttachments(session: Session, refresh = true): void {
  if (current !== session || !session.room) return;
  const shared = session.room.attachments;
  if (shared.available) {
    const activeDigests = new Set(shared.files.map(({ digest }) => digest));
    for (const digest of session.attachmentBytes.keys()) {
      if (!activeDigests.has(digest)) session.attachmentBytes.delete(digest);
    }
    // The local draft holds the verified bytes this device can use offline.
    const cached = shared.files.filter(({ digest }) => session.attachmentBytes.has(digest));
    const previous = session.attachments ?? [];
    if (previous.length !== cached.length || cached.some(({ id }, i) => previous[i].id !== id)) {
      session.attachments = cached;
      change(session, false);
    }
  }
  if (refresh) {
    renderAttachmentCount(session);
    attachmentControls.refresh();
  }
}

function renderAttachmentCount(session: Session): void {
  const count = documentAttachments(session).length;
  const label = element('attachment-count');
  label.hidden = count === 0;
  label.textContent = String(count);
}

function openAttachments(session: Session): void {
  const items = () => documentAttachments(session);
  const shared = session.room?.attachments;
  const insertLink = modeInput.value === 'editing' && !session.room?.readOnly ? prepareMediaLink(session.view.engine) : undefined;
  attachmentControls.open({
    items,
    insertMedia: insertLink && ((attachment) => {
      if (current !== session || modeInput.value !== 'editing') throw new Error('Open the document in Editing mode.');
      insertLink(documentMediaLink(attachment), 'Play ' + attachment.name);
      tell('Media link inserted.');
    }),
    editable: () => modeInput.value !== 'viewing' && (!shared || shared.editable),
    shared: shared && {
      ready: () => shared.available, notice: () => shared.notice, canRetry: () => shared.canRetry,
      refresh: () => shared.refresh(),
    },
    read: (attachment) => getAttachmentBytes(session, attachment),
    async add(files) {
      const assets = await readAttachmentFiles(files, items());
      if (shared) await shared.upload(assets);
      for (const { attachment, bytes } of assets) session.attachmentBytes.set(attachment.digest, bytes);
      if (shared) {
        synchronizeSharedAttachments(session);
      } else {
        session.attachments = [...items(), ...assets.map(({ attachment }) => attachment)];
        renderAttachmentCount(session);
        change(session, false);
      }
      await flush(session);
    },
    async remove(attachment) {
      if (shared) await shared.remove(attachment.id);
      else {
        session.attachments = items().filter(({ id }) => id !== attachment.id);
        if (!items().some(({ digest }) => digest === attachment.digest)) session.attachmentBytes.delete(attachment.digest);
        renderAttachmentCount(session);
        change(session, false);
      }
      await flush(session);
    },
    async download(attachment) {
      const bytes = await getAttachmentBytes(session, attachment);
      return saveFile(attachment.name, new Blob([bytes], { type: 'application/octet-stream' }), 'attachment');
    },
  });
  void shared?.refresh();
}

async function duplicateDraft(): Promise<void> {
  if (!current) return;
  const session = current;
  const file = await session.view.engine.export({ commentsType: 'external', triggerDownload: false });
  if (session.room) {
    const snapshot = await snapshotAttachments(session);
    await openDocument({
      ...unsavedDocument(file, session.name + ' copy', { macros: session.macros, macroFormat: session.macroFormat }),
      ...snapshot,
    });
    return;
  }
  await lastWrite.catch(() => {});
  const next = { id: crypto.randomUUID(), name: `${session.name} copy`, revision: 1, modified: Date.now() };
  await writeDraft({ ...next, file, macros: session.macros, macroFormat: session.macroFormat, attachments: session.attachments },
    0, session.attachmentBytes);
  session.id = next.id;
  mailMerge.reset();
  session.name = next.name;
  session.file = file;
  session.revision = next.revision;
  session.modified = next.modified;
  session.saved = session.changes;
  session.serializedEdits = session.edits;
  drafts = [next, ...drafts];
  nameInput.value = session.name;
  document.title = `${session.name} · Quire Writer`;
  try { localStorage.setItem('quire.active-document', session.id); } catch { /* Private browser storage. */ }
  saveState('Saved on this device', 'saved');
  renderDrafts();
}

function showCoauthorDialog(): void {
  const room = current?.room;
  element('coauthor-connect').hidden = Boolean(room);
  element('coauthor-connected').hidden = !room;
  if (room) {
    coauthorInvite.value = room.invite;
    coauthorViewInvite.value = '';
    element<HTMLInputElement>('coauthor-comment-invite').value = '';
    element('coauthor-invite-label').textContent = invitationLabels[room.role];
    element('coauthor-role-hint').textContent = {
      editor: 'Anyone with this invitation can edit the shared document.',
      viewer: 'This invitation opens the live document for viewing and downloading.',
      commenter: 'This invitation gives access to the live document and lets recipients post review comments.',
    }[room.role];
    element('coauthor-share-view').hidden = element('coauthor-share-comment').hidden = !room.makeInvitation;
    element('coauthor-view-link').hidden = true;
    element('coauthor-comment-link').hidden = true;
    element('coauthor-connection').textContent = room.provider.isConnected ? 'Connected to the shared document.' : 'Reconnecting to the shared document…';
  }
  coauthorDialog.showModal();
}

async function startCoauthoring(): Promise<void> {
  const session = current;
  if (!session || session.room) return;
  await flush(session);
  const room = await connectRoom(newInvitation(coauthorServer.value));
  try {
    await openDocument({ ...session }, { room, create: true });
  } catch (error) {
    room.close();
    throw error;
  }
  showCoauthorDialog();
}

async function joinCoauthoring(): Promise<void> {
  const input = element<HTMLInputElement>('coauthor-join');
  const room = await connectRoom(input.value);
  try {
    const name = room.name();
    if (!name) throw new Error('This shared document is unavailable. Ask the owner for its current invitation.');
    await openDocument(unsavedDocument(await starterDocument(false), documentName(name).slice(0, 140)), { room, create: false });
  } catch (error) {
    room.close();
    throw error;
  }
  input.value = '';
  tell({ editor: 'Joined the shared document.', viewer: 'Joined the shared document with view-only access.',
    commenter: 'Joined the shared document with commenting access.' }[room.role]);
}

async function leaveCoauthoring(): Promise<void> {
  const session = current;
  if (!session?.room) return;
  await flush(session);
  const remaining = session.room.attachments.files.length - (session.attachments?.length ?? 0);
  await openDocument({ ...session });
  tell(remaining > 0
    ? 'Left the shared session. Unopened attachments are still on the collaboration server.'
    : 'Left the shared session. Your local draft is saved.');
}

async function keepVersion(): Promise<void> {
  if (!current) return;
  const session = current;
  await flush(session);
  const snapshot = await snapshotAttachments(session);
  await saveVersion({
    id: crypto.randomUUID(),
    documentId: session.id,
    name: session.name,
    file: session.file,
    macros: session.macros,
    macroFormat: session.macroFormat,
    attachments: snapshot.attachments,
    modified: Date.now(),
  }, snapshot.attachmentBytes);
  tell('Version saved on this device.');
}

async function showHistory(): Promise<void> {
  if (!current) return;
  const versions = await listVersions(current.id);
  const list = element('version-list');
  list.replaceChildren();
  if (!versions.length) {
    const empty = document.createElement('p');
    empty.textContent = 'Use File → Save a version to keep a snapshot of this draft.';
    list.append(empty);
  }
  for (const version of versions) {
    const row = document.createElement('div');
    row.className = 'version-row';
    const label = document.createElement('span');
    label.textContent = new Date(version.modified).toLocaleString();
    const open = document.createElement('button');
    open.type = 'button';
    open.textContent = 'Open as copy';
    open.addEventListener('click', () => {
      historyDialog.close();
      void work(async () => {
        const stored = await readVersion(version.id);
        if (stored) await openDocument({
          ...unsavedDocument(stored.file, `${stored.name} version`,
            { macros: stored.macros, macroFormat: stored.macroFormat, attachments: stored.attachments }),
          attachmentBytes: stored.attachmentBytes,
        });
      });
    });
    row.append(label, open);
    list.append(row);
  }
  historyDialog.showModal();
}

function showAnnotation(kind: AnnotationKind): void {
  const editor = current?.view.engine.activeEditor;
  if (!editor || modeInput.value === 'viewing') return;
  if (kind === 'comment' && editor.state.selection.empty) {
    tell('Select text in the document to anchor your comment.');
    return;
  }

  annotationKind = kind;
  const { title, label } = annotationLabels[kind];
  element('annotation-title').textContent = title;
  element('annotation-label').textContent = label;
  element('annotation-submit').textContent = title;
  annotationDialog.returnValue = '';
  annotationText.value = '';
  annotationDialog.showModal();
  annotationText.focus();
}

function toggleSidebar(button: HTMLButtonElement): void {
  const collapsed = app.classList.toggle('sidebar-closed');
  button.setAttribute('aria-expanded', String(!collapsed));
}

function onAction(action: string, button?: HTMLButtonElement): void {
  if (action === 'sidebar' && button) {
    toggleSidebar(button);
    return;
  }
  if (busy) return;
  for (const menu of document.querySelectorAll<HTMLDetailsElement>('.file-menu[open]')) menu.open = false;
  const engine = current?.view.engine;
  switch (action) {
    case 'new':
      void work(async () => openDocument(unsavedDocument(await starterDocument(false), 'Untitled document')));
      break;
    case 'templates':
      showTemplates();
      break;
    case 'open':
      fileInput.click();
      break;
    case 'download':
      void work(saveCopy);
      break;
    case 'save-protected':
      void work(saveProtectedCopy);
      break;
    case 'save-legacy':
      void work(() => saveLegacyCopy('doc'));
      break;
    case 'save-legacy-template':
      void work(() => saveLegacyCopy('dot'));
      break;
    case 'save-macro':
      void work(() => saveMacroCopy('docm'));
      break;
    case 'save-template':
      void work(saveTemplateCopy);
      break;
    case 'save-macro-template':
      void work(() => saveMacroCopy('dotm'));
      break;
    case 'keep-template':
      void work(keepPersonalTemplate);
      break;
    case 'inspect-vba': {
      const session = current;
      if (!session) break;
      const editing = modeInput.value === 'editing';
      const applyEdits = editing ? prepareVbaEdits(session.view.engine) : undefined;
      void openVbaInspector(session.macros, editing ? (expected, updated) => {
        if (current !== session || session.macros !== expected || modeInput.value !== 'editing' || busy) {
          throw new Error('Return to Editing in the original draft to apply VBA changes.');
        }
        session.macros = updated;
        renderVbaActions(session);
        change(session, false);
      } : undefined, applyEdits && ((edits) => {
        if (current !== session || modeInput.value !== 'editing' || busy) {
          throw new Error('Return to Editing in the original draft to apply macro changes.');
        }
        applyEdits(edits);
      }));
      break;
    }
    case 'duplicate':
      void work(duplicateDraft);
      break;
    case 'save-version':
      void work(keepVersion);
      break;
    case 'history':
      void work(showHistory);
      break;
    case 'coauthor':
      showCoauthorDialog();
      break;
    case 'coauthor-start':
    case 'coauthor-join':
    case 'coauthor-leave':
      coauthorDialog.close();
      void work(action === 'coauthor-start' ? startCoauthoring : action === 'coauthor-join' ? joinCoauthoring : leaveCoauthoring);
      break;
    case 'coauthor-make-view':
    case 'coauthor-make-comment': {
      const room = current?.room;
      const createInvitation = room?.makeInvitation;
      const comment = action === 'coauthor-make-comment';
      const kind = comment ? 'comment' : 'view';
      if (createInvitation) void work(async () => {
        try {
          const invitation = await createInvitation(comment ? 'commenter' : 'viewer');
          if (!coauthorDialog.open || current?.room !== room) return;
          element<HTMLInputElement>(`coauthor-${kind}-invite`).value = invitation;
          element(`coauthor-${kind}-link`).hidden = false;
          element('coauthor-connection').textContent = comment ? 'The commenter invitation is ready.' : 'The view-only invitation is ready.';
        } catch (error) {
          element('coauthor-connection').textContent = message(error);
        }
      });
      break;
    }
    case 'coauthor-copy':
    case 'coauthor-copy-view':
    case 'coauthor-copy-comment': {
      const invitation = action === 'coauthor-copy' ? coauthorInvite : action === 'coauthor-copy-view' ? coauthorViewInvite
        : element<HTMLInputElement>('coauthor-comment-invite');
      invitation.select();
      void navigator.clipboard?.writeText(invitation.value).then(() => {
        element('coauthor-connection').textContent = 'Invitation copied.';
      }, () => {
        element('coauthor-connection').textContent = 'Copy the selected invitation.';
      });
      break;
    }
    case 'shared-review':
      if (engine && current?.room) openReview(current.room.review, selectedDocumentText(current.view, maxReviewQuote));
      break;
    case 'print':
      if (engine) void work(async () => {
        if (window.quireDesktop) await window.quireDesktop.print();
        else window.print();
      });
      break;
    case 'heading-1':
    case 'heading-2':
    case 'heading-3':
      if (modeInput.value !== 'viewing') {
        engine?.activeEditor?.commands.setHeading({ level: Number(action.at(-1)) });
        engine?.activeEditor?.focus();
      }
      break;
    case 'page-layout':
      if (modeInput.value !== 'editing') {
        tell('Switch to Editing to change the page layout.');
      } else if (engine?.activeEditor) {
        try {
          showPageLayout(engine.activeEditor.doc);
        } catch (error) {
          tell(message(error), true);
        }
      }
      break;
    case 'page-break':
      if (modeInput.value !== 'viewing') {
        const editor = engine?.activeEditor;
        editor?.commands.insertPageBreak();
        editor?.focus();
      }
      break;
    case 'attachments':
      if (current) openAttachments(current);
      break;
    case 'mail-merge':
      if (current && engine) {
        const session = current;
        mailMerge.open({
          prepareInsert: (insertion) => {
            if (modeInput.value !== 'editing') throw new Error('Switch to Editing to insert a merge field.');
            return prepareMergeField(engine, insertion);
          },
          save: async (recipients, destination, mapping, ask) => {
            const template = await engine.export({ commentsType: 'external', triggerDownload: false });
            const merged = await mergeDocuments(await withAttachments(session, template), nameInput.value, recipients, destination, mapping, ask);
            return saveFile(merged.name, merged.file, merged.kind);
          },
          saveLabels: async (layout, contents, recipients, mapping, output) => {
            const labels = await mailingLabels(layout, contents, recipients, mapping, output);
            return saveFile(labels.name, labels.file, labels.kind);
          },
          saveEnvelopes: async (layout, contents, source, output) => {
            const envelope = await mailingEnvelopes(layout, contents, source, output);
            return saveFile(envelope.name, envelope.file, envelope.kind);
          },
          prepareEmail: async (recipients, destination, mapping, ask) => {
            const draft = await engine.export({ commentsType: 'external', triggerDownload: false });
            const template = destination.attachDocument ? await withAttachments(session, draft) : draft;
            return (await mergeDocuments(template, session.name, recipients, destination, mapping, ask)).messages;
          },
        });
      }
      break;
    case 'section-break':
      if (engine && modeInput.value === 'editing') {
        try {
          insertSectionBreak(engine);
        } catch (error) {
          tell(message(error), true);
        }
      } else {
        tell('Switch to Editing to insert a section break.');
      }
      break;
    case 'page-number':
    case 'total-page-number':
      if (engine && modeInput.value === 'editing') {
        try {
          insertRunningPageField(engine, action);
        } catch (error) {
          tell(message(error), true);
        }
      } else {
        tell('Switch to Editing to insert a page field.');
      }
      break;
    case 'ruler':
      engine?.toggleRuler();
      break;
    case 'formatting-marks':
      engine?.toggleFormattingMarks();
      break;
    case 'comment':
    case 'footnote':
    case 'endnote':
      showAnnotation(action);
      break;
    case 'fit':
      engine?.setZoomMode('fit-width');
      break;
    case 'zoom-in':
    case 'zoom-out':
      if (engine) engine.setZoom(Math.min(200, Math.max(10, engine.getZoom() + (action === 'zoom-in' ? 10 : -10))));
      break;
  }
}

app.querySelector('.quick-menu')!.addEventListener('mousedown', (event) => {
  // Keep the document selection when a pointer opens the Document menu.
  const mouse = event as MouseEvent;
  if (mouse.button === 0 && (editorHost.contains(document.activeElement) ||
      (current && (documentCaretHasFocus(current.view.engine) ||
        selectedDocumentText(current.view, maxReviewQuote))))) mouse.preventDefault();
});
function mediaLinkFrom(event: Event) {
  const session = current;
  const link = event.target instanceof Element ? event.target.closest<HTMLAnchorElement>('a[href]') : null;
  if (!session || !link || !session.view.canvas.contains(link)) return;
  const href = link.getAttribute('href') ?? '';
  const id = documentMediaId(href);
  if (id) return { session, link, href, id };
}

function activateMediaLink(event: MouseEvent): void {
  const source = mediaLinkFrom(event);
  if (!source) return;
  event.preventDefault();
  event.stopPropagation();
  const { session, link, href, id } = source;
  // Screen readers may activate the link in the semantic editing surface.
  const displayed = link.closest('.superdoc-page') ? link
    : session.view.canvas.querySelector<HTMLAnchorElement>(`.superdoc-page a[href="${href}"]`);
  if (!displayed) return;
  if (displayed !== link) displayed.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  void documentMedia.open(displayed, async () => {
    const shared = session.room?.attachments;
    if (shared && !shared.available) await shared.refresh();
    return documentAttachments(session).find((attachment) => attachment.id === id);
  }, (attachment) => getAttachmentBytes(session, attachment));
}

// The presentation editor handles ordinary links on pointerdown and redirects
// link focus to its semantic editor. A document media link is a player control.
for (const type of ['pointerdown', 'focusin']) {
  editorHost.addEventListener(type, (event) => {
    if (mediaLinkFrom(event)) event.stopPropagation();
  }, { capture: true });
}
editorHost.addEventListener('click', activateMediaLink, { capture: true });
editorHost.addEventListener('auxclick', (event) => {
  if (event.button === 1) activateMediaLink(event);
}, { capture: true });

app.addEventListener('click', (event) => {
  const target = (event.target as HTMLElement).closest<HTMLButtonElement>('button[data-action], button[data-draft]');
  if (!target) return;
  if (target.dataset.action) onAction(target.dataset.action, target);
  const id = target.dataset.draft;
  if (id && current?.id !== id) {
    void work(async () => {
      // Load the latest local version when a document is switched from another tab.
      // Keep the cached list for the current view until that read succeeds.
      const latest = await readDraft(id);
      if (latest) await openDocument(latest);
    });
  }
});
document.addEventListener('click', (event) => {
  for (const menu of document.querySelectorAll<HTMLDetailsElement>('.file-menu[open]')) {
    if (!menu.contains(event.target as Node)) menu.open = false;
  }
});
document.addEventListener('beforeinput', (event) => {
  if (current) handleSequenceFieldInput(current.view.engine, event);
}, true);
document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape') {
    const menu = document.querySelector<HTMLDetailsElement>('.file-menu[open]');
    if (menu) {
      menu.open = false;
      menu.querySelector('summary')?.focus();
    }
  }
  if (annotationDialog.open || historyDialog.open || coauthorDialog.open || pageLayoutDialog.open || mailMergeDialog.open || attachmentDialog.open || templateDialog.open || vbaDialog.open ||
    (!event.metaKey && !event.ctrlKey) || event.altKey || event.shiftKey) return;
  const action = { s: 'download', o: 'open', p: 'print' }[event.key.toLowerCase()];
  if (action) {
    event.preventDefault();
    onAction(action);
  }
});

element('cancel-annotation').addEventListener('click', () => annotationDialog.close());
annotationDialog.addEventListener('close', () => {
  const editor = current?.view.engine.activeEditor;
  const content = annotationText.value.trim();
  if (annotationDialog.returnValue === 'add' && content && editor) {
    try {
      if (annotationKind === 'comment') {
        if (!editor.commands.addComment({ content, isInternal: false })) {
          throw new Error('Could not add the comment to the current selection.');
        }
      } else {
        const result = editor.doc.footnotes.insert({ type: annotationKind, content });
        if (!result.success) throw new Error(result.failure.message);
      }
    } catch (error) {
      tell(message(error), true);
    }
  }
  editor?.focus();
});

const unlockWordFile = bindWordPassword(document.querySelector<HTMLDialogElement>('#word-password')!);
const requestExportPassword = bindProtectWord(document.querySelector<HTMLDialogElement>('#word-protect')!);
fileInput.addEventListener('change', () => {
  const file = fileInput.files?.[0];
  fileInput.value = '';
  if (file) void work(async () => {
    const format = /\.([^.]+)$/.exec(file.name)?.[1].toLowerCase();
    const opened = await unlockWordFile(file, format);
    if (!opened) return;
    const imported = format === 'docm' || format === 'dotm'
      ? await openMacroDocument(opened, format)
      : { ...await loadWordFile(opened, format, window.quireDesktop?.importLegacyWord), macros: undefined, macroFormat: undefined };
    const attachments = imported.payloads.map(({ attachment }) => attachment);
    await openDocument({
      ...unsavedDocument(imported.file, importedDocumentName(file.name),
        { macros: imported.macros, macroFormat: imported.macroFormat, attachments }),
      attachmentBytes: new Map(imported.payloads.map(({ attachment, bytes }) => [attachment.digest, bytes])),
    });
    if (format === 'doc') tell('Imported the .doc file as a DOCX draft.');
    if (format === 'dot') tell('Imported the .dot template as an editable draft.');
    if (imported.macros && imported.macroFormat) tell(`Opened the ${imported.macroFormat.toUpperCase()} and retained its VBA project.`);
  });
});
modeInput.addEventListener('change', () => {
  if (current?.room?.readOnly) {
    modeInput.value = 'viewing';
    return;
  }
  current?.view.engine.setDocumentMode(modeInput.value as DocumentMode);
});
nameInput.addEventListener('input', () => {
  if (!current || current.room?.readOnly) return;
  const next = documentName(nameInput.value);
  if (next === current.name) return;
  current.name = next;
  document.title = `${next} · Quire Writer`;
  change(current, false);
});
nameInput.addEventListener('blur', () => { if (current) nameInput.value = current.name; });
nameInput.addEventListener('keydown', (event) => {
  if (event.key === 'Enter') nameInput.blur();
});
window.addEventListener('beforeunload', (event) => {
  if (current && current.saved !== current.changes) event.preventDefault();
});
document.addEventListener('visibilitychange', () => {
  if (document.hidden && current) void flush(current).catch(() => {});
});

drawIcons();
if (window.matchMedia('(max-width: 720px)').matches) {
  toggleSidebar(app.querySelector<HTMLButtonElement>('.outline-toggle')!);
}
void work(async () => {
  let previous: (SavedDocument & LoadedAttachmentBytes) | undefined;
  try {
    const activeId = localStorage.getItem('quire.active-document');
    drafts = await readDrafts();
    const selected = drafts.find((draft) => draft.id === activeId) ?? drafts[0];
    if (selected) previous = await readDraft(selected.id);
  } catch (error) {
    tell(`Local storage is unavailable. ${message(error)}`, true);
  }
  if (previous) {
    try { await openDocument(previous); return; } catch (error) {
      tell(`Could not reopen ${previous.name}. ${message(error)}`, true);
    }
  }
  await openDocument(unsavedDocument(await starterDocument(true), 'Welcome to Quire'));
});
