import { mergePictures, previewCondition, readCsvRecipients, type MergeFieldOptions, type MergePicture } from './mail-merge';
import { mergeComparisons, type MergeComparison, type MergeCondition } from './merge-condition';
import { recipientText, type Recipients, type RecipientValue } from './recipient-data';
import { RecipientWorkbook, workbookTypes, type WorkbookRange } from './recipient-workbook';

export const mailMergeMarkup = `
  <dialog id="mail-merge-dialog" class="app-dialog mail-merge-dialog" aria-labelledby="mail-merge-title">
    <form method="dialog">
      <h2 id="mail-merge-title">Mail merge</h2>
      <label for="merge-source">Recipients (CSV or Excel)</label>
      <input id="merge-source" type="file" accept=".csv,text/csv,${workbookTypes.join(',')}">
      <div id="merge-workbook" hidden>
        <div class="merge-control" id="merge-named-ranges" hidden>
          <label>Named range <select id="merge-named-range"></select></label>
        </div>
        <div class="merge-control">
          <label>Worksheet <select id="merge-sheet"></select></label>
          <label>Cell range <input id="merge-range" type="text" placeholder="Entire worksheet" maxlength="24" spellcheck="false"></label>
          <button type="button" id="merge-apply-range">Apply range</button>
        </div>
      </div>
      <p id="merge-count" class="dialog-hint">Use the first data row for column names. Export creates a separate DOCX per recipient.</p>
      <div id="merge-options" hidden>
        <div class="merge-control">
          <label>Merge field <select id="merge-field"></select></label>
          <button type="button" id="merge-insert">Insert field</button>
        </div>
        <details class="merge-options-group">
          <summary>Field options</summary>
          <label>Text before a value <input id="merge-before" type="text" maxlength="240"></label>
          <label>Text after a value <input id="merge-after" type="text" maxlength="240"></label>
          <label>Capitalization <select id="merge-case">
            <option value="">Keep original</option>
            <option value="Upper">Uppercase</option>
            <option value="Lower">Lowercase</option>
          </select></label>
          <label>Number or date format <select id="merge-picture">
            <option value="">Keep original</option>
          </select></label>
        </details>
        <details class="merge-options-group" id="merge-condition">
          <summary>Conditional text</summary>
          <label>Comparison <select id="merge-comparison"></select></label>
          <label id="merge-compare-label">Compare to <input id="merge-compare-to" type="text" maxlength="240"></label>
          <label>When true <textarea id="merge-condition-yes" rows="2" maxlength="1000"></textarea></label>
          <label>Otherwise <textarea id="merge-condition-no" rows="2" maxlength="1000"></textarea></label>
          <p id="merge-conditional-preview" class="dialog-hint" hidden>Recipient result <output id="merge-result"></output></p>
          <div class="merge-control"><button type="button" id="merge-insert-if">Insert conditional text</button></div>
        </details>
        <details class="merge-options-group">
          <summary>Filter and sort recipients</summary>
          <label>Filter column <select id="merge-filter-column"></select></label>
          <label>Contains <input id="merge-search" type="search"></label>
          <label>Sort by <select id="merge-sort-column"></select></label>
          <label>Sort direction <select id="merge-order"><option value="ascending">Ascending</option><option value="descending">Descending</option></select></label>
        </details>
        <label>Preview recipient <input type="number" id="merge-recipient" min="1" step="1" value="1"></label>
        <dl id="merge-preview"></dl>
        <div class="dialog-actions">
          <button type="button" id="merge-one">Save recipient DOCX</button>
          <button type="button" id="merge-all" class="primary">Save all as ZIP</button>
        </div>
      </div>
      <p id="merge-status" role="status" class="dialog-hint"></p>
      <div class="dialog-actions"><button id="merge-close">Done</button></div>
    </form>
  </dialog>`;

type MergeActions = {
  insert: (name: string, options: MergeFieldOptions | MergeCondition) => void;
  save: (recipients: Recipients, selectedRow?: number) => Promise<boolean>;
};

export function bindMailMerge(dialog: HTMLDialogElement) {
  const source = dialog.querySelector<HTMLInputElement>('#merge-source')!;
  const workbookControls = dialog.querySelector<HTMLElement>('#merge-workbook')!;
  const namedRanges = dialog.querySelector<HTMLElement>('#merge-named-ranges')!;
  const namedRange = dialog.querySelector<HTMLSelectElement>('#merge-named-range')!;
  const sheet = dialog.querySelector<HTMLSelectElement>('#merge-sheet')!;
  const range = dialog.querySelector<HTMLInputElement>('#merge-range')!;
  const applyRange = dialog.querySelector<HTMLButtonElement>('#merge-apply-range')!;
  const count = dialog.querySelector('#merge-count')!;
  const options = dialog.querySelector<HTMLElement>('#merge-options')!;
  const field = dialog.querySelector<HTMLSelectElement>('#merge-field')!;
  const before = dialog.querySelector<HTMLInputElement>('#merge-before')!;
  const after = dialog.querySelector<HTMLInputElement>('#merge-after')!;
  const capitalization = dialog.querySelector<HTMLSelectElement>('#merge-case')!;
  const picture = dialog.querySelector<HTMLSelectElement>('#merge-picture')!;
  for (const [pattern, format] of Object.entries(mergePictures)) picture.add(new Option(format.label, pattern));
  const conditional = dialog.querySelector<HTMLDetailsElement>('#merge-condition')!;
  const comparison = dialog.querySelector<HTMLSelectElement>('#merge-comparison')!;
  for (const [value, label] of Object.entries(mergeComparisons)) comparison.add(new Option(label, value));
  const compareLabel = dialog.querySelector<HTMLElement>('#merge-compare-label')!;
  const compareTo = dialog.querySelector<HTMLInputElement>('#merge-compare-to')!;
  const yes = dialog.querySelector<HTMLTextAreaElement>('#merge-condition-yes')!;
  const no = dialog.querySelector<HTMLTextAreaElement>('#merge-condition-no')!;
  const conditionPreview = dialog.querySelector<HTMLElement>('#merge-conditional-preview')!;
  const conditionResult = dialog.querySelector<HTMLOutputElement>('#merge-result')!;
  const filter = dialog.querySelector<HTMLSelectElement>('#merge-filter-column')!;
  const search = dialog.querySelector<HTMLInputElement>('#merge-search')!;
  const sort = dialog.querySelector<HTMLSelectElement>('#merge-sort-column')!;
  const order = dialog.querySelector<HTMLSelectElement>('#merge-order')!;
  const recipient = dialog.querySelector<HTMLInputElement>('#merge-recipient')!;
  const preview = dialog.querySelector('#merge-preview')!;
  const status = dialog.querySelector('#merge-status')!;
  const insert = dialog.querySelector<HTMLButtonElement>('#merge-insert')!;
  const insertCondition = dialog.querySelector<HTMLButtonElement>('#merge-insert-if')!;
  const single = dialog.querySelector<HTMLButtonElement>('#merge-one')!;
  const all = dialog.querySelector<HTMLButtonElement>('#merge-all')!;
  const close = dialog.querySelector<HTMLButtonElement>('#merge-close')!;
  const instructions = count.textContent;
  const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
  let recipients: Recipients | undefined;
  let visible: Recipients | undefined;
  let actions: MergeActions | undefined;
  let workbook: RecipientWorkbook | undefined;
  let namedSelections: WorkbookRange[] = [];
  let generation = 0;
  let busy = false;

  function condition(): MergeCondition {
    return { comparison: comparison.value as MergeComparison, compareTo: compareTo.value, yes: yes.value, no: no.value };
  }

  function updateCondition(row = visible?.rows[recipient.valueAsNumber - 1]) {
    compareLabel.hidden = comparison.value === 'blank' || comparison.value === 'filled';
    conditionPreview.hidden = !row || (!yes.value && !no.value);
    const column = visible?.columns.indexOf(field.value) ?? -1;
    const result = row && column >= 0 ? previewCondition(field.value, condition(), recipientText(row[column])) : '';
    conditionResult.value = result || 'No text';
  }

  function updatePreview() {
    const data = visible;
    const row = data?.rows[recipient.valueAsNumber - 1];
    single.disabled = busy || !row;
    updateCondition(row);
    preview.replaceChildren();
    if (!data || !row) return;
    data.columns.forEach((name, index) => {
      const label = document.createElement('dt');
      label.textContent = name;
      const value = document.createElement('dd');
      value.textContent = recipientText(row[index]);
      preview.append(label, value);
    });
  }

  function compareRecipients(left: RecipientValue, right: RecipientValue): number {
    if (typeof left === 'string') return typeof right === 'string' ? collator.compare(left, right) : 1;
    if (typeof right === 'string') return -1;
    if (left.kind === 'number') return right.kind === 'number' ? Math.sign(left.value - right.value) : -1;
    return right.kind === 'date' ? collator.compare(left.value, right.value) : 1;
  }

  function applyRecipientOptions() {
    visible = undefined;
    if (recipients) {
      const { columns, rows } = recipients;
      const query = search.value.toLocaleLowerCase();
      const column = columns.indexOf(filter.value);
      const sortIndex = columns.indexOf(sort.value);
      const matching = query ? rows.filter((row) => column < 0
        ? row.some((value) => recipientText(value).toLocaleLowerCase().includes(query))
        : recipientText(row[column]).toLocaleLowerCase().includes(query)) : rows;
      const direction = order.value === 'descending' ? -1 : 1;
      const sorted = sortIndex < 0 ? matching : [...matching].sort(
        (left, right) => direction * compareRecipients(left[sortIndex], right[sortIndex]),
      );
      visible = { ...recipients, rows: sorted };
    }
    count.textContent = !recipients || !visible ? instructions
      : visible.rows.length === recipients.rows.length
        ? recipients.rows.length.toLocaleString() + (recipients.rows.length === 1 ? ' recipient loaded' : ' recipients loaded')
        : visible.rows.length.toLocaleString() + ' of ' + recipients.rows.length.toLocaleString() + ' recipients match';
    recipient.max = String(Math.max(1, visible?.rows.length ?? 0));
    recipient.value = '1';
    updatePreview();
    enable(busy);
  }

  function render() {
    options.hidden = !recipients;
    field.replaceChildren();
    filter.replaceChildren(new Option('Any column', ''));
    sort.replaceChildren(new Option('Source order', ''));
    for (const name of recipients?.columns ?? []) {
      for (const control of [field, filter, sort]) control.add(new Option(name, name));
    }
    search.value = '';
    order.value = 'ascending';
    applyRecipientOptions();
  }

  function showStatus(text: string, error = false) {
    status.textContent = text;
    status.classList.toggle('error', error);
  }

  function enable(locked: boolean) {
    busy = locked;
    for (const control of [source, sheet, range, namedRange, applyRange, field, before, after, capitalization, picture, comparison, compareTo, yes, no,
      filter, search, sort, order, insert, insertCondition, close]) {
      control.disabled = locked;
    }
    all.disabled = recipient.disabled = locked || !visible?.rows.length;
    single.disabled = locked || !visible?.rows[recipient.valueAsNumber - 1];
  }

  async function doWork(action: () => Promise<void>) {
    if (busy) return;
    const current = generation;
    showStatus('');
    enable(true);
    try {
      await action();
    } catch (error) {
      if (current === generation) showStatus(error instanceof Error ? error.message : String(error), true);
    } finally {
      if (current === generation) enable(false);
    }
  }

  function exportRecipients(row?: number) {
    if (!visible?.rows.length || !actions) return;
    const data = visible;
    const save = actions.save;
    void doWork(async () => {
      showStatus('Merging recipients…');
      if (await save(data, row)) showStatus(row === undefined ? 'Merged documents exported.' : 'Recipient document exported.');
      else showStatus('');
    });
  }

  function clearWorkbook() {
    workbook?.close();
    workbook = undefined;
    namedSelections = [];
    namedRange.replaceChildren();
    namedRanges.hidden = true;
    sheet.replaceChildren();
    range.value = '';
    workbookControls.hidden = true;
  }

  async function readWorksheet() {
    const reader = workbook;
    if (!reader) return;
    recipients = undefined;
    render();
    showStatus('Reading worksheet…');
    const data = await reader.read(Number(sheet.value), range.value);
    if (workbook !== reader) return;
    recipients = data;
    showStatus('');
    render();
  }

  source.addEventListener('change', () => {
    const file = source.files?.[0];
    if (!file || busy) return;
    generation += 1;
    const current = generation;
    void doWork(async () => {
      clearWorkbook();
      recipients = undefined;
      render();
      if (/\.csv$/i.test(file.name)) {
        try {
          const data = await readCsvRecipients(file);
          if (current !== generation) return;
          recipients = data;
          render();
        } catch (error) {
          if (current === generation) source.value = '';
          throw error;
        }
        return;
      }
      if (!workbookTypes.some((extension) => file.name.toLowerCase().endsWith(extension))) {
        source.value = '';
        throw new Error('Choose a CSV or Excel workbook.');
      }
      const reader = new RecipientWorkbook();
      workbook = reader;
      showStatus('Opening workbook…');
      try {
        const { sheets: worksheets, ranges } = await reader.open(file);
        if (workbook !== reader) return;
        worksheets.forEach(({ name, hidden }, index) => sheet.add(new Option(hidden ? name + ' (hidden)' : name, String(index))));
        sheet.selectedIndex = Math.max(0, worksheets.findIndex(({ hidden }) => !hidden));
        namedSelections = ranges;
        namedRange.add(new Option('Choose a named range', ''));
        ranges.forEach(({ name, sheet: index }, i) => namedRange.add(new Option(`${name} (${worksheets[index].name})`, String(i))));
        namedRanges.hidden = !ranges.length;
        workbookControls.hidden = false;
      } catch (error) {
        if (workbook === reader) {
          clearWorkbook();
          source.value = '';
        }
        throw error;
      }
      await readWorksheet();
    });
  });
  sheet.addEventListener('change', () => {
    range.value = '';
    namedRange.value = '';
    void doWork(readWorksheet);
  });
  range.addEventListener('input', () => { namedRange.value = ''; });
  namedRange.addEventListener('change', () => {
    if (!namedRange.value) return;
    const selection = namedSelections[Number(namedRange.value)];
    sheet.value = String(selection.sheet);
    range.value = selection.cells;
    void doWork(readWorksheet);
  });
  applyRange.addEventListener('click', () => { void doWork(readWorksheet); });
  range.addEventListener('keydown', (event) => {
    if (event.key !== 'Enter') return;
    event.preventDefault();
    void doWork(readWorksheet);
  });
  for (const control of [filter, sort, order]) control.addEventListener('change', applyRecipientOptions);
  search.addEventListener('input', applyRecipientOptions);
  recipient.addEventListener('input', updatePreview);
  function insertField(fieldOptions: MergeFieldOptions | MergeCondition): void {
    try {
      actions?.insert(field.value, fieldOptions);
      dialog.close();
    } catch (error) {
      showStatus(error instanceof Error ? error.message : String(error), true);
    }
  }
  insert.addEventListener('click', () => {
    const letterCase = capitalization.value === 'Upper' || capitalization.value === 'Lower' ? capitalization.value : '';
    const selected = Object.hasOwn(mergePictures, picture.value) ? picture.value as MergePicture : '';
    insertField({ before: before.value, after: after.value, letterCase, picture: selected });
  });
  for (const control of [field, comparison, compareTo, yes, no]) control.addEventListener('input', () => updateCondition());
  insertCondition.addEventListener('click', () => {
    if (!yes.value && !no.value) showStatus('Enter text for at least one result.', true);
    else insertField(condition());
  });
  single.addEventListener('click', () => exportRecipients(recipient.valueAsNumber - 1));
  all.addEventListener('click', () => exportRecipients());
  dialog.addEventListener('cancel', (event) => { if (busy) event.preventDefault(); });
  return {
    reset() {
      generation += 1;
      clearWorkbook();
      recipients = undefined;
      actions = undefined;
      source.value = '';
      before.value = after.value = capitalization.value = picture.value = '';
      compareTo.value = yes.value = no.value = '';
      comparison.value = '=';
      conditional.open = false;
      enable(false);
      render();
    },
    open(next: MergeActions) {
      showStatus('');
      actions = next;
      dialog.showModal();
    },
  };
}
