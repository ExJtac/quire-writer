import { attachmentName } from './attachment-contract';
import type { VbaProject } from './macro-word';
import { inspectVba, type VbaInventory } from './vba-inspector';

export const vbaMarkup = `
  <dialog id="vba-dialog" class="app-dialog vba-dialog" aria-labelledby="vba-title">
    <form method="dialog">
      <h2 id="vba-title">VBA project</h2>
      <p id="vba-details" class="dialog-hint" hidden></p>
      <p id="vba-signatures" class="dialog-hint" hidden></p>
      <div class="merge-control" id="vba-module-controls" hidden>
        <label for="vba-module">Module<select id="vba-module"></select></label>
        <button type="button" id="vba-export">Save source text…</button>
      </div>
      <p id="vba-module-details" class="dialog-hint" hidden></p>
      <pre id="vba-source" aria-label="Module source" tabindex="0" hidden></pre>
      <p id="vba-status" role="status" class="dialog-hint"></p>
      <div class="dialog-actions"><button>Done</button></div>
    </form>
  </dialog>`;

export function bindVbaInspector(dialog: HTMLDialogElement, save: (name: string, file: Blob) => Promise<boolean>) {
  const details = dialog.querySelector<HTMLElement>('#vba-details')!;
  const signatures = dialog.querySelector<HTMLElement>('#vba-signatures')!;
  const controls = dialog.querySelector<HTMLElement>('#vba-module-controls')!;
  const moduleSelect = dialog.querySelector<HTMLSelectElement>('#vba-module')!;
  const moduleDetails = dialog.querySelector<HTMLElement>('#vba-module-details')!;
  const exportButton = dialog.querySelector<HTMLButtonElement>('#vba-export')!;
  const source = dialog.querySelector<HTMLElement>('#vba-source')!;
  const status = dialog.querySelector<HTMLElement>('#vba-status')!;
  let current: AbortController | undefined;
  let inventory: VbaInventory | undefined;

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
    notice(module?.error ?? (module?.source === '' ? 'This module has no source text.' : ''), Boolean(module?.error));
  }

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
    source.textContent = '';
  });

  return async (project: VbaProject) => {
    current?.abort();
    const opening = current = new AbortController();
    inventory = undefined;
    details.hidden = controls.hidden = moduleDetails.hidden = source.hidden = true;
    source.textContent = '';
    moduleSelect.replaceChildren();
    exportButton.disabled = true;
    const profiles = project.bundle?.parts.flatMap((part) => part.signature ? [part.signature] : []) ?? [];
    signatures.hidden = !profiles.length;
    signatures.textContent = profiles.length ? `Stored signature parts (${profiles.join(', ')}). Signer verification is handled by Word.` : '';
    notice('Inspecting the stored VBA project…');
    dialog.showModal();
    try {
      const inspected = await inspectVba(project.project, opening.signal);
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
