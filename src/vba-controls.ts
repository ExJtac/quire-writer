import { attachmentName } from './attachment-contract';
import { replaceVbaSource, type VbaProject } from './macro-word';
import { readVba, type VbaInventory } from './vba-inspector';

export const vbaMarkup = `
  <dialog id="vba-dialog" class="app-dialog vba-dialog" aria-labelledby="vba-title">
    <form method="dialog">
      <h2 id="vba-title">VBA project</h2>
      <p id="vba-details" class="dialog-hint" hidden></p>
      <p id="vba-signatures" class="dialog-hint" hidden></p>
      <div class="merge-control" id="vba-module-controls" hidden>
        <label for="vba-module">Module<select id="vba-module"></select></label>
        <button type="button" id="vba-export">Save source text…</button>
        <button type="button" id="vba-edit" hidden>Edit source</button>
      </div>
      <p id="vba-module-details" class="dialog-hint" hidden></p>
      <pre id="vba-source" aria-label="Module source" tabindex="0" hidden></pre>
      <textarea id="vba-source-edit" aria-label="Edit module source" spellcheck="false" autocapitalize="off" wrap="off" hidden></textarea>
      <p id="vba-status" role="status" class="dialog-hint"></p>
      <div class="dialog-actions">
        <button type="button" id="vba-cancel" hidden>Cancel edit</button>
        <button type="button" id="vba-apply" class="primary" hidden>Apply source changes</button>
        <button id="vba-done">Done</button>
      </div>
    </form>
  </dialog>`;

export function bindVbaInspector(dialog: HTMLDialogElement, save: (name: string, file: Blob) => Promise<boolean>) {
  const details = dialog.querySelector<HTMLElement>('#vba-details')!;
  const signatures = dialog.querySelector<HTMLElement>('#vba-signatures')!;
  const controls = dialog.querySelector<HTMLElement>('#vba-module-controls')!;
  const moduleSelect = dialog.querySelector<HTMLSelectElement>('#vba-module')!;
  const moduleDetails = dialog.querySelector<HTMLElement>('#vba-module-details')!;
  const exportButton = dialog.querySelector<HTMLButtonElement>('#vba-export')!;
  const editButton = dialog.querySelector<HTMLButtonElement>('#vba-edit')!;
  const applyButton = dialog.querySelector<HTMLButtonElement>('#vba-apply')!;
  const cancelButton = dialog.querySelector<HTMLButtonElement>('#vba-cancel')!;
  const doneButton = dialog.querySelector<HTMLButtonElement>('#vba-done')!;
  const input = dialog.querySelector<HTMLTextAreaElement>('#vba-source-edit')!;
  const source = dialog.querySelector<HTMLElement>('#vba-source')!;
  const status = dialog.querySelector<HTMLElement>('#vba-status')!;
  let current: AbortController | undefined;
  let inventory: VbaInventory | undefined;
  let project: VbaProject | undefined;
  let apply: ((expected: VbaProject, updated: VbaProject) => void) | undefined;

  function notice(message: string, error = false) {
    status.textContent = message;
    status.classList.toggle('error', error);
  }

  function renderModule() {
    const module = inventory?.modules[moduleSelect.selectedIndex];
    moduleDetails.hidden = !module;
    moduleDetails.textContent = module ? [module.kind, module.readOnly && 'Read-only', module.private && 'Private'].filter(Boolean).join(' · ') : '';
    source.hidden = module?.source === undefined;
    source.textContent = module?.source ?? '';
    exportButton.disabled = !module?.source;
    editButton.hidden = !apply || module?.source === undefined || module.readOnly;
    moduleSelect.disabled = false;
    notice(module?.error ?? (module?.source === '' ? 'This module has no source text.' : ''), Boolean(module?.error));
  }

  function renderSignatures() {
    const profiles = project?.bundle?.parts.flatMap((part) => part.signature ? [part.signature] : []) ?? [];
    signatures.hidden = !profiles.length;
    signatures.textContent = profiles.length ? `Stored signature parts (${profiles.join(', ')}). Signer verification is handled by Word.` : '';
  }

  function finishEdit() {
    input.value = '';
    input.hidden = applyButton.hidden = cancelButton.hidden = true;
    renderModule();
  }

  editButton.addEventListener('click', () => {
    const module = inventory?.modules[moduleSelect.selectedIndex];
    if (!apply || module?.source === undefined || module.readOnly) return;
    source.hidden = editButton.hidden = true;
    moduleSelect.disabled = exportButton.disabled = true;
    input.hidden = applyButton.hidden = cancelButton.hidden = false;
    input.value = module.source;
    notice(signatures.hidden ? 'Keep the VBA Attribute lines unchanged.' : 'Applying source changes removes the stored signatures. Keep the VBA Attribute lines unchanged.');
    input.focus();
  });
  cancelButton.addEventListener('click', () => {
    finishEdit();
    editButton.focus();
  });
  applyButton.addEventListener('click', async () => {
    if (!current || !project || !apply || input.hidden) return;
    const opening = current;
    const original = project;
    const replace = apply;
    const removedSignatures = !signatures.hidden;
    const active = () => current === opening && dialog.open;
    applyButton.disabled = cancelButton.disabled = doneButton.disabled = input.readOnly = true;
    notice('Applying VBA source changes…');
    try {
      const updated = await readVba(original.project, opening.signal, { moduleIndex: moduleSelect.selectedIndex, source: input.value });
      if (!active()) return;
      if (updated.project) {
        const next = replaceVbaSource(original, updated.project);
        replace(original, next);
        project = next;
      }
      inventory = updated.inventory;
      renderSignatures();
      finishEdit();
      notice(updated.project
        ? 'VBA source applied to this draft.' + (removedSignatures ? ' Stored signatures were removed.' : '')
        : 'The VBA source is unchanged.');
      editButton.focus();
    } catch (error) {
      if (active()) notice(error instanceof Error ? error.message : String(error), true);
    } finally {
      if (active()) applyButton.disabled = cancelButton.disabled = doneButton.disabled = input.readOnly = false;
    }
  });
  moduleSelect.addEventListener('change', renderModule);
  exportButton.addEventListener('click', async () => {
    const module = inventory?.modules[moduleSelect.selectedIndex];
    if (!module?.source) return;
    const opening = current;
    try {
      const saved = await save(attachmentName(module.name.slice(0, 150) + '.txt'), new Blob([module.source], { type: 'text/plain;charset=utf-8' }));
      if (saved && current === opening && dialog.open) notice('Saved the module source as UTF-8 text.');
    } catch (error) {
      if (current === opening && dialog.open) notice(error instanceof Error ? error.message : String(error), true);
    }
  });
  dialog.addEventListener('close', () => {
    current?.abort();
    current = undefined;
    inventory = undefined;
    project = undefined;
    apply = undefined;
    input.value = '';
    source.textContent = '';
  });

  return async (openedProject: VbaProject, applySource?: typeof apply) => {
    current?.abort();
    const opening = current = new AbortController();
    inventory = undefined;
    project = openedProject;
    apply = applySource;
    details.hidden = controls.hidden = moduleDetails.hidden = source.hidden = true;
    source.textContent = '';
    moduleSelect.replaceChildren();
    editButton.hidden = input.hidden = applyButton.hidden = cancelButton.hidden = true;
    applyButton.disabled = cancelButton.disabled = doneButton.disabled = input.readOnly = false;
    exportButton.disabled = true;
    renderSignatures();
    notice('Inspecting the stored VBA project…');
    dialog.showModal();
    try {
      const { inventory: inspected } = await readVba(openedProject.project, opening.signal);
      if (current !== opening || !dialog.open) return;
      inventory = inspected;
      details.textContent = inspected.name;
      details.hidden = false;
      if (inspected.access !== 'visible') {
        notice(inspected.access === 'protected' ? 'The VBA project is protected.' : 'The VBA project’s visibility could not be determined.');
        return;
      }
      if (!inspected.modules.length) {
        notice('This project has no VBA modules.');
        return;
      }
      inspected.modules.forEach((module, index) => moduleSelect.add(new Option(module.name, String(index))));
      controls.hidden = false;
      renderModule();
    } catch (error) {
      if (current === opening && dialog.open) notice(error instanceof Error ? error.message : String(error), true);
    }
  };
}
