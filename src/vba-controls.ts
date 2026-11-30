import { attachmentName } from './attachment-contract';
import { newVbaProject, replaceVbaSource, type VbaProject } from './macro-word';
import { readVba, type VbaInventory } from './vba-inspector';
import { compileVba, previewVba, type CompiledVba, type VbaEdit, type VbaPreview } from './vba-runtime';

export const vbaMarkup = `
  <dialog id="vba-dialog" class="app-dialog vba-dialog" aria-labelledby="vba-title">
    <form method="dialog">
      <h2 id="vba-title">VBA project</h2>
      <p id="vba-details" class="dialog-hint" hidden></p>
      <p id="vba-signatures" class="dialog-hint" hidden></p>
      <div class="merge-control"><button type="button" id="vba-add" hidden>Add standard module</button></div>
      <div class="merge-control" id="vba-module-controls" hidden>
        <label for="vba-module">Module<select id="vba-module"></select></label>
        <button type="button" id="vba-export">Save source text…</button>
        <button type="button" id="vba-edit" hidden>Edit source</button>
      </div>
      <p id="vba-module-details" class="dialog-hint" hidden></p>
      <pre id="vba-source" aria-label="Module source" tabindex="0" hidden></pre>
      <label id="vba-new-name-label" for="vba-new-name" hidden>New module name <input id="vba-new-name" type="text" maxlength="31" spellcheck="false"></label>
      <textarea id="vba-source-edit" aria-label="Edit module source" spellcheck="false" autocapitalize="off" wrap="off" hidden></textarea>
      <section id="vba-runtime" aria-label="Macro execution" hidden>
        <div class="merge-control">
          <button type="button" id="vba-compile">Compile module</button>
          <label id="vba-procedure-label" hidden>Procedure<select id="vba-procedure"></select></label>
          <button type="button" id="vba-run" hidden>Preview run</button>
        </div>
        <pre id="vba-preview" aria-label="Macro preview" tabindex="0" hidden></pre>
        <button type="button" id="vba-commit" class="primary" hidden>Apply macro changes</button>
      </section>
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
  const addButton = dialog.querySelector<HTMLButtonElement>('#vba-add')!;
  const applyButton = dialog.querySelector<HTMLButtonElement>('#vba-apply')!;
  const cancelButton = dialog.querySelector<HTMLButtonElement>('#vba-cancel')!;
  const doneButton = dialog.querySelector<HTMLButtonElement>('#vba-done')!;
  const input = dialog.querySelector<HTMLTextAreaElement>('#vba-source-edit')!;
  const source = dialog.querySelector<HTMLElement>('#vba-source')!;
  const status = dialog.querySelector<HTMLElement>('#vba-status')!;
  const nameLabel = dialog.querySelector<HTMLElement>('#vba-new-name-label')!;
  const nameInput = dialog.querySelector<HTMLInputElement>('#vba-new-name')!;
  const runtime = dialog.querySelector<HTMLElement>('#vba-runtime')!;
  const compileButton = dialog.querySelector<HTMLButtonElement>('#vba-compile')!;
  const procedureLabel = dialog.querySelector<HTMLElement>('#vba-procedure-label')!;
  const procedure = dialog.querySelector<HTMLSelectElement>('#vba-procedure')!;
  const runButton = dialog.querySelector<HTMLButtonElement>('#vba-run')!;
  const preview = dialog.querySelector<HTMLElement>('#vba-preview')!;
  const commitButton = dialog.querySelector<HTMLButtonElement>('#vba-commit')!;
  let current: AbortController | undefined;
  let inventory: VbaInventory | undefined;
  let project: VbaProject | undefined;
  let apply: ((expected: VbaProject | undefined, updated: VbaProject) => void) | undefined;
  let commit: ((edits: VbaEdit[]) => void) | undefined;
  let compiled: CompiledVba | undefined;
  let pending: VbaPreview | undefined;
  let adding = false;

  function notice(message: string, error = false) {
    status.textContent = message;
    status.classList.toggle('error', error);
  }

  function clearPreview() {
    pending = undefined;
    preview.hidden = commitButton.hidden = true;
    preview.textContent = '';
  }

  function clearRuntime() {
    compiled = undefined;
    procedure.replaceChildren();
    procedureLabel.hidden = runButton.hidden = true;
    clearPreview();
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
    clearRuntime();
    runtime.hidden = module?.kind !== 'Standard module' || !module.source;
    notice(module?.error ?? (module?.source === '' ? 'This module has no source text.' : ''), Boolean(module?.error));
  }

  function renderSignatures() {
    const profiles = project?.bundle?.parts.flatMap((part) => part.signature ? [part.signature] : []) ?? [];
    signatures.hidden = !profiles.length;
    signatures.textContent = profiles.length ? `Stored signature parts (${profiles.join(', ')}). Signer verification is handled by Word.` : '';
  }

  function finishEdit() {
    adding = false;
    input.value = '';
    nameInput.value = '';
    input.hidden = applyButton.hidden = cancelButton.hidden = nameLabel.hidden = true;
    addButton.hidden = !apply || (project !== undefined && inventory?.access !== 'visible');
    renderModule();
  }

  function beginEdit(initialSource: string) {
    source.hidden = editButton.hidden = addButton.hidden = runtime.hidden = true;
    clearRuntime();
    moduleSelect.disabled = exportButton.disabled = true;
    input.hidden = applyButton.hidden = cancelButton.hidden = false;
    input.value = initialSource;
  }

  function renderInventory(selected?: string) {
    if (!inventory) return;
    details.textContent = inventory.name;
    details.hidden = false;
    renderSignatures();
    moduleSelect.replaceChildren(...inventory.modules.map((module, index) => new Option(module.name, String(index))));
    if (selected) moduleSelect.selectedIndex = inventory.modules.findIndex((module) => module.name === selected);
    controls.hidden = !inventory.modules.length;
    finishEdit();
  }

  compileButton.addEventListener('click', () => {
    clearRuntime();
    const module = inventory?.modules[moduleSelect.selectedIndex];
    if (module?.kind !== 'Standard module' || !module.source) return;
    try {
      compiled = compileVba(module.source);
      procedure.replaceChildren(...compiled.entries.map((name) => new Option(name, name)));
      procedureLabel.hidden = runButton.hidden = !compiled.entries.length;
      notice(compiled.entries.length ? 'Module compiled. Choose a public Sub to preview.' : 'Module compiled. There is no public Sub to run.');
    } catch (error) { notice(error instanceof Error ? error.message : String(error), true); }
  });
  procedure.addEventListener('change', () => { clearPreview(); notice('Choose Preview run to see this procedure’s output.'); });
  runButton.addEventListener('click', () => {
    clearPreview();
    if (!compiled) return;
    try {
      pending = previewVba(compiled, procedure.value);
      const sections = pending.edits.map(({ target, text }) => `${target === 'selection' ? 'At the selection' : 'At the end of the document'}\n${text}`);
      if (pending.output.length) sections.push(`Debug output\n${pending.output.join('\n')}`);
      preview.textContent = sections.join('\n\n');
      preview.hidden = !sections.length;
      commitButton.hidden = !commit || !pending.edits.length;
      notice(pending.edits.length ? (commit ? 'Preview is ready. Apply it to update the document.' : 'Preview is ready. Switch to Editing to apply document changes.')
        : 'The procedure finished without document changes.');
    } catch (error) { notice(error instanceof Error ? error.message : String(error), true); }
  });
  commitButton.addEventListener('click', () => {
    if (!pending?.edits.length || !commit) return;
    try {
      commit(pending.edits);
      clearPreview();
      notice('Macro changes applied to the document.');
    } catch (error) { notice(error instanceof Error ? error.message : String(error), true); }
  });
  editButton.addEventListener('click', () => {
    const module = inventory?.modules[moduleSelect.selectedIndex];
    if (!apply || module?.source === undefined || module.readOnly) return;
    beginEdit(module.source);
    applyButton.textContent = 'Apply source changes';
    notice(signatures.hidden ? 'Keep the VBA Attribute lines unchanged.' : 'Applying source changes removes the stored signatures. Keep the VBA Attribute lines unchanged.');
    input.focus();
  });
  addButton.addEventListener('click', () => {
    if (!apply || (project && inventory?.access !== 'visible')) return;
    adding = true;
    nameLabel.hidden = false;
    const used = new Set(inventory?.modules.map(({ name }) => name.toUpperCase()));
    let index = 1;
    while (used.has('MODULE' + index)) index += 1;
    nameInput.value = 'Module' + index;
    beginEdit('Option Explicit\n');
    applyButton.textContent = 'Add module';
    notice(signatures.hidden ? '' : 'Adding a module removes the stored signatures.');
    nameInput.select();
    nameInput.focus();
  });
  cancelButton.addEventListener('click', () => {
    const focus = adding ? addButton : editButton;
    finishEdit();
    focus.focus();
  });
  applyButton.addEventListener('click', async () => {
    if (!current || !apply || input.hidden) return;
    const opening = current;
    const original = project;
    const replace = apply;
    const removedSignatures = !signatures.hidden;
    const active = () => current === opening && dialog.open;
    const newName = nameInput.value.trim();
    const selected = inventory?.modules[moduleSelect.selectedIndex]?.name;
    applyButton.disabled = cancelButton.disabled = doneButton.disabled = input.readOnly = nameInput.readOnly = true;
    notice(adding ? 'Adding the VBA module…' : 'Applying VBA source changes…');
    const wasAdding = adding;
    try {
      const updated = await readVba(original?.project, opening.signal, wasAdding
        ? { kind: 'add', name: newName, source: input.value }
        : { kind: 'edit', moduleIndex: moduleSelect.selectedIndex, source: input.value });
      if (!active()) return;
      if (updated.project) {
        const next = original ? replaceVbaSource(original, updated.project) : newVbaProject(updated.project);
        replace(original, next);
        project = next;
      }
      inventory = updated.inventory;
      renderInventory(wasAdding ? newName : selected);
      notice(updated.project
        ? (wasAdding ? 'VBA module added to this draft.' : 'VBA source applied to this draft.') +
          (removedSignatures ? ' Stored signatures were removed.' : '')
        : 'The VBA source is unchanged.');
      editButton.focus();
    } catch (error) {
      if (active()) notice(error instanceof Error ? error.message : String(error), true);
    } finally {
      if (active()) applyButton.disabled = cancelButton.disabled = doneButton.disabled = input.readOnly = nameInput.readOnly = false;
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
    commit = undefined;
    clearRuntime();
    input.value = '';
    nameInput.value = '';
    source.textContent = '';
  });

  return async (openedProject: VbaProject | undefined, applySource?: typeof apply, applyEdits?: typeof commit) => {
    current?.abort();
    const opening = current = new AbortController();
    inventory = undefined;
    project = openedProject;
    apply = applySource;
    commit = applyEdits;
    clearRuntime();
    details.hidden = controls.hidden = moduleDetails.hidden = source.hidden = runtime.hidden = true;
    source.textContent = '';
    moduleSelect.replaceChildren();
    adding = false;
    editButton.hidden = addButton.hidden = input.hidden = applyButton.hidden = cancelButton.hidden = nameLabel.hidden = true;
    applyButton.disabled = cancelButton.disabled = doneButton.disabled = input.readOnly = nameInput.readOnly = false;
    exportButton.disabled = true;
    renderSignatures();
    notice(openedProject ? 'Inspecting the stored VBA project…' :
      apply ? 'Add a standard module to create a VBA project.' : 'Switch to Editing to create a VBA project.');
    dialog.showModal();
    if (!openedProject) {
      addButton.hidden = !apply;
      return;
    }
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
      renderInventory();
      if (!inspected.modules.length) notice('This project has no VBA modules.');
    } catch (error) {
      if (current === opening && dialog.open) notice(error instanceof Error ? error.message : String(error), true);
    }
  };
}
