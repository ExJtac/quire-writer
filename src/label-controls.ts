import { labelSheetCount, labelStock, previewLabel, type LabelLayout, type LabelOutput } from './mailing-labels';
import { mailingFieldToken, type MailingContents } from './mailing-content';
import type { MergeMapping } from './merge-mapping';
import type { Recipients } from './recipient-data';

const geometry = {
  paperWidth: 'Paper width', paperHeight: 'Paper height', labelWidth: 'Label width', labelHeight: 'Label height',
  left: 'Left margin', top: 'Top margin', horizontalGap: 'Horizontal gap', verticalGap: 'Vertical gap',
  columns: 'Columns', rows: 'Rows',
} satisfies Partial<Record<keyof LabelLayout, string>>;
const measurement = (key: string, label: string, step: string) =>
  `<label>${label}<input type="number" min="0" step="${step}" data-measure="${key}"></label>`;

export const mailLabelsMarkup = `
  <details class="merge-options-group" id="merge-labels">
    <summary>Mailing labels</summary>
    <fieldset class="label-fields">
      <label>Label stock <select id="label-stock">
        ${Object.entries(labelStock).map(([key, { name }]) => `<option value="${key}">${name}</option>`).join('')}
        <option value="custom">Custom stock</option>
      </select></label>
      <div id="label-custom-stock" hidden>
        <p class="dialog-hint">Measure the sheet in millimetres.</p>
        <div class="label-measurements">${Object.entries(geometry).map(([key, label]) =>
          measurement(key, label, key === 'columns' || key === 'rows' ? '1' : 'any')).join('')}</div>
      </div>
      <div class="label-measurements">
        ${measurement('firstLabel', 'First label position', '1')}
        ${measurement('fontSize', 'Font size (pt)', '0.5')}
      </div>
      <label>Label contents <select id="label-contents">
        <option value="address">Address block</option>
        <option value="custom">Custom text and fields</option>
      </select></label>
      <div id="label-address"><label><input type="checkbox" id="label-include-country" checked> Include country or region</label></div>
      <div id="label-custom-text" hidden>
        <label>Label text <textarea id="label-text" rows="3" maxlength="4000"></textarea></label>
        <div class="merge-control">
          <label>Recipient column <select id="label-column"></select></label>
          <button type="button" id="label-insert">Add field to label</button>
        </div>
      </div>
      <p class="dialog-hint" id="label-summary"></p>
      <output class="label-preview" id="label-preview" aria-label="Label preview"></output>
      <div class="dialog-actions">
        <button type="button" id="label-template">Save label template</button>
        <button type="button" id="label-sheets">Save labels DOCX</button>
      </div>
    </fieldset>
  </details>`;

type Request = (layout: LabelLayout, contents: MailingContents, output: LabelOutput) => void;

export function bindMailLabels(panel: HTMLDetailsElement, request: Request) {
  const fields = panel.querySelector('fieldset')!;
  const stock = panel.querySelector<HTMLSelectElement>('#label-stock')!;
  const customStock = panel.querySelector<HTMLElement>('#label-custom-stock')!;
  const mode = panel.querySelector<HTMLSelectElement>('#label-contents')!;
  const address = panel.querySelector<HTMLElement>('#label-address')!;
  const country = panel.querySelector<HTMLInputElement>('#label-include-country')!;
  const customText = panel.querySelector<HTMLElement>('#label-custom-text')!;
  const body = panel.querySelector<HTMLTextAreaElement>('#label-text')!;
  const column = panel.querySelector<HTMLSelectElement>('#label-column')!;
  const insert = panel.querySelector<HTMLButtonElement>('#label-insert')!;
  const summary = panel.querySelector<HTMLElement>('#label-summary')!;
  const preview = panel.querySelector<HTMLOutputElement>('#label-preview')!;
  const sheets = panel.querySelector<HTMLButtonElement>('#label-sheets')!;
  const template = panel.querySelector<HTMLButtonElement>('#label-template')!;
  const inputs = Object.fromEntries([...panel.querySelectorAll<HTMLInputElement>('[data-measure]')]
    .map((input) => [input.dataset.measure, input])) as Record<keyof LabelLayout, HTMLInputElement>;
  let data: Recipients | undefined;
  let row = 0;
  let mapping: MergeMapping = {};

  function applyStock(key: keyof typeof labelStock) {
    const { layout } = labelStock[key];
    for (const name of Object.keys(inputs) as (keyof LabelLayout)[]) inputs[name].valueAsNumber = layout[name];
  }

  function settings(): LabelLayout {
    return Object.fromEntries(Object.entries(inputs).map(([key, input]) => [key, input.valueAsNumber])) as LabelLayout;
  }

  function contents(): MailingContents {
    return mode.value === 'custom' ? { kind: 'custom', text: body.value } : { kind: 'address', includeCountry: country.checked };
  }

  function refresh() {
    if (!panel.open) return;
    customStock.hidden = stock.value !== 'custom';
    customText.hidden = mode.value !== 'custom';
    address.hidden = !customText.hidden;
    insert.disabled = !column.value;
    summary.classList.remove('error');
    summary.textContent = '';
    preview.value = '';
    sheets.disabled = template.disabled = true;
    if (!data) return;
    try {
      const count = data.rows.length;
      const pages = labelSheetCount(settings(), count);
      preview.value = previewLabel(contents(), data, row, mapping);
      summary.textContent = pages ? `${count.toLocaleString()} ${count === 1 ? 'label' : 'labels'} on ${pages.toLocaleString()} ${pages === 1 ? 'sheet' : 'sheets'}.` :
        'No recipients match the current filter.';
      sheets.disabled = !pages;
      template.disabled = false;
    } catch (error) {
      summary.textContent = error instanceof Error ? error.message : String(error);
      summary.classList.add('error');
    }
  }

  stock.addEventListener('change', () => {
    if (stock.value !== 'custom') applyStock(stock.value as keyof typeof labelStock);
    refresh();
  });
  panel.addEventListener('input', refresh);
  panel.addEventListener('toggle', refresh);
  insert.addEventListener('click', () => {
    body.setRangeText(mailingFieldToken(column.value), body.selectionStart, body.selectionEnd, 'end');
    body.focus();
    refresh();
  });
  sheets.addEventListener('click', () => request(settings(), contents(), 'sheet'));
  template.addEventListener('click', () => request(settings(), contents(), 'template'));

  return {
    update(next: Recipients | undefined, selected: number, matches: MergeMapping) {
      if (data?.columns !== next?.columns) {
        column.replaceChildren(...(next?.columns ?? []).map((name) => new Option(name, name)));
      }
      data = next;
      row = selected;
      mapping = matches;
      refresh();
    },
    lock(locked: boolean) {
      fields.disabled = locked;
    },
    reset() {
      stock.value = 'letter30';
      mode.value = 'address';
      country.checked = true;
      body.value = '';
      applyStock('letter30');
      panel.open = false;
    },
  };
}
