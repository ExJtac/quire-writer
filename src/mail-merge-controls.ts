import { mergePictures, previewCondition, readCsvRecipients, recordRules, type MergeDestination, type MergeFieldOptions,
  type MergeInsertion, type MergePicture } from './mail-merge';
import { mergeComparisons, type MergeComparison, type MergeCondition } from './merge-condition';
import { barcodeTypes, type BarcodeType } from './merge-barcode';
import { previewCorrespondence, type CorrespondenceInsertion } from './merge-correspondence';
import { wordMergeFields, type MergeMapping, type WordMergeField } from './merge-mapping';
import { recipientText, type Recipients, type RecipientValue } from './recipient-data';
import { RecipientWorkbook, workbookTypes, type WorkbookRange } from './recipient-workbook';
import { bindMailLabels, mailLabelsMarkup } from './label-controls';
import type { LabelLayout, LabelOutput } from './mailing-labels';
import type { MailingContents } from './mailing-content';
import { bindEnvelopes, envelopeMarkup } from './envelope-controls';
import type { EnvelopeContents, EnvelopeLayout, EnvelopeOutput, EnvelopeSource } from './mailing-envelopes';
import { bindMergeAnswer, bindMergePrompts, mergeAnswerDialog, mergePromptFields } from './merge-prompt-controls';
import type { RequestMergeAnswer } from './merge-prompts';
import { bindEmailMerge, emailMarkup } from './email-controls';
import type { EmailDestination } from './merge-email';
import type { EmailMessage } from './merge-email-contract';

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
        <details class="merge-options-group" id="merge-record-rules">
          <summary>Record rules</summary>
          <label>Rule <select id="merge-rule"></select></label>
          <div id="merge-rule-condition" hidden>
            <label>Rule field <select id="merge-rule-field"></select></label>
            <label>Rule comparison <select id="merge-rule-comparison"></select></label>
            <label id="merge-rule-value-label">Rule value <input id="merge-rule-value" type="text" maxlength="240"></label>
          </div>
          <p id="merge-rule-hint" class="dialog-hint"></p>
          <div class="merge-control"><button type="button" id="merge-insert-rule">Insert rule</button></div>
        </details>
        <details class="merge-options-group" id="merge-matching">
          <summary>Match recipient columns</summary>
          <label>Recipient field <select id="merge-match-field"></select></label>
          <label>Recipient column <select id="merge-match-column"></select></label>
          <div class="merge-control"><button type="button" id="merge-insert-mapped">Insert matched field</button></div>
        </details>
        <details class="merge-options-group" id="merge-correspondence">
          <summary>Address and greeting</summary>
          <label><input type="checkbox" id="merge-address-country" checked> Include country or region in the address</label>
          <p class="dialog-hint" id="merge-address-result"></p>
          <div class="merge-control"><button type="button" id="merge-insert-address">Insert address block</button></div>
          <label>Greeting name <select id="merge-greeting-name">
            <option value="first">First name</option>
            <option value="formal">Title and last name</option>
            <option value="full">First name, last name, and suffix</option>
          </select></label>
          <label>Before the name <input id="merge-greeting-before" type="text" maxlength="120" value="Dear "></label>
          <label>After the name <input id="merge-greeting-after" type="text" maxlength="40" value=","></label>
          <label>Greeting for a missing name <input id="merge-greeting-alternate" type="text" maxlength="240" value="Hello,"></label>
          <p class="dialog-hint" id="merge-greeting-result"></p>
          <div class="merge-control"><button type="button" id="merge-insert-greeting">Insert greeting line</button></div>
        </details>
        <details class="merge-options-group" id="merge-barcode">
          <summary>Barcodes</summary>
          <div class="merge-control">
            <label>Barcode column <select id="barcode-column"></select></label>
            <label>Barcode type <select id="barcode-type"></select></label>
          </div>
          <label><input type="checkbox" id="barcode-text"> Print the value below the barcode</label>
          <div class="merge-control"><button type="button" id="barcode-insert">Insert barcode field</button></div>
        </details>
        <details class="merge-options-group">
          <summary>Filter and sort recipients</summary>
          <label>Filter column <select id="merge-filter-column"></select></label>
          <label>Contains <input id="merge-search" type="search"></label>
          <label>Sort by <select id="merge-sort-column"></select></label>
          <label>Sort direction <select id="merge-order"><option value="ascending">Ascending</option><option value="descending">Descending</option></select></label>
        </details>
        ${mergePromptFields}
        ${mailLabelsMarkup}
        ${emailMarkup}
        <details class="merge-options-group" id="merge-directory">
          <summary>Directory merge</summary>
          <p class="dialog-hint">Repeat the document body into one catalog or roster. Leave the range blank to use every filtered recipient.</p>
          <div class="merge-control">
            <label>First recipient <input type="number" id="directory-first" min="1" step="1" placeholder="1"></label>
            <label>Last recipient <input type="number" id="directory-last" min="1" step="1" placeholder="Last"></label>
          </div>
          <div class="dialog-actions">
            <button type="button" id="directory-template">Save directory template</button>
            <button type="button" id="directory-save" class="primary">Save directory DOCX</button>
          </div>
        </details>
        <label>Preview recipient <input type="number" id="merge-recipient" min="1" step="1" value="1"></label>
        <dl id="merge-preview"></dl>
        <div class="dialog-actions">
          <button type="button" id="merge-one">Save recipient DOCX</button>
          <button type="button" id="merge-all" class="primary">Save all as ZIP</button>
        </div>
      </div>
      ${envelopeMarkup}
      <p id="merge-status" role="status" class="dialog-hint"></p>
      <div class="dialog-actions"><button id="merge-close">Done</button></div>
    </form>
  </dialog>
  ${mergeAnswerDialog}`;

type MergeActions = {
  prepareInsert: (insertion: MergeInsertion) => () => void;
  save: (recipients: Recipients, destination: MergeDestination | undefined, mapping: MergeMapping, ask: RequestMergeAnswer) => Promise<boolean>;
  saveLabels: (layout: LabelLayout, contents: MailingContents, recipients: Recipients, mapping: MergeMapping,
    output: LabelOutput) => Promise<boolean>;
  saveEnvelopes: (layout: EnvelopeLayout, contents: EnvelopeContents, source: EnvelopeSource, output: EnvelopeOutput) => Promise<boolean>;
  prepareEmail: (recipients: Recipients, destination: EmailDestination, mapping: MergeMapping, ask: RequestMergeAnswer) => Promise<EmailMessage[]>;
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
  const recordOptions = dialog.querySelector<HTMLDetailsElement>('#merge-record-rules')!;
  const rule = dialog.querySelector<HTMLSelectElement>('#merge-rule')!;
  const ruleCondition = dialog.querySelector<HTMLElement>('#merge-rule-condition')!;
  const ruleField = dialog.querySelector<HTMLSelectElement>('#merge-rule-field')!;
  const ruleComparison = dialog.querySelector<HTMLSelectElement>('#merge-rule-comparison')!;
  const ruleValueLabel = dialog.querySelector<HTMLElement>('#merge-rule-value-label')!;
  const ruleValue = dialog.querySelector<HTMLInputElement>('#merge-rule-value')!;
  const ruleHint = dialog.querySelector<HTMLElement>('#merge-rule-hint')!;
  const correspondence = dialog.querySelector<HTMLDetailsElement>('#merge-correspondence')!;
  const matching = dialog.querySelector<HTMLDetailsElement>('#merge-matching')!;
  const matchField = dialog.querySelector<HTMLSelectElement>('#merge-match-field')!;
  const matchColumn = dialog.querySelector<HTMLSelectElement>('#merge-match-column')!;
  const insertMapped = dialog.querySelector<HTMLButtonElement>('#merge-insert-mapped')!;
  const addressCountry = dialog.querySelector<HTMLInputElement>('#merge-address-country')!;
  const addressResult = dialog.querySelector<HTMLElement>('#merge-address-result')!;
  const insertAddress = dialog.querySelector<HTMLButtonElement>('#merge-insert-address')!;
  const greetingName = dialog.querySelector<HTMLSelectElement>('#merge-greeting-name')!;
  const greetingBefore = dialog.querySelector<HTMLInputElement>('#merge-greeting-before')!;
  const greetingAfter = dialog.querySelector<HTMLInputElement>('#merge-greeting-after')!;
  const greetingAlternate = dialog.querySelector<HTMLInputElement>('#merge-greeting-alternate')!;
  const greetingResult = dialog.querySelector<HTMLElement>('#merge-greeting-result')!;
  const insertGreeting = dialog.querySelector<HTMLButtonElement>('#merge-insert-greeting')!;
  for (const [field, [label]] of Object.entries(wordMergeFields)) matchField.add(new Option(label, field));
  for (const [value, label] of Object.entries(recordRules)) rule.add(new Option(label, value));
  for (const [value, label] of Object.entries(mergeComparisons)) ruleComparison.add(new Option(label, value));
  const filter = dialog.querySelector<HTMLSelectElement>('#merge-filter-column')!;
  const search = dialog.querySelector<HTMLInputElement>('#merge-search')!;
  const sort = dialog.querySelector<HTMLSelectElement>('#merge-sort-column')!;
  const order = dialog.querySelector<HTMLSelectElement>('#merge-order')!;
  const recipient = dialog.querySelector<HTMLInputElement>('#merge-recipient')!;
  const preview = dialog.querySelector('#merge-preview')!;
  const status = dialog.querySelector('#merge-status')!;
  const insert = dialog.querySelector<HTMLButtonElement>('#merge-insert')!;
  const insertCondition = dialog.querySelector<HTMLButtonElement>('#merge-insert-if')!;
  const insertRule = dialog.querySelector<HTMLButtonElement>('#merge-insert-rule')!;
  const single = dialog.querySelector<HTMLButtonElement>('#merge-one')!;
  const all = dialog.querySelector<HTMLButtonElement>('#merge-all')!;
  const directoryPanel = dialog.querySelector<HTMLDetailsElement>('#merge-directory')!;
  const directoryFirst = dialog.querySelector<HTMLInputElement>('#directory-first')!;
  const directoryLast = dialog.querySelector<HTMLInputElement>('#directory-last')!;
  const directorySave = dialog.querySelector<HTMLButtonElement>('#directory-save')!;
  const directoryTemplate = dialog.querySelector<HTMLButtonElement>('#directory-template')!;
  const barcodePanel = dialog.querySelector<HTMLDetailsElement>('#merge-barcode')!;
  const barcodeColumn = dialog.querySelector<HTMLSelectElement>('#barcode-column')!;
  const barcodeType = dialog.querySelector<HTMLSelectElement>('#barcode-type')!;
  const barcodeText = dialog.querySelector<HTMLInputElement>('#barcode-text')!;
  const barcodeInsert = dialog.querySelector<HTMLButtonElement>('#barcode-insert')!;
  for (const [value, label] of Object.entries(barcodeTypes)) barcodeType.add(new Option(label, value));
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
  let columnMatches: MergeMapping = {};
  const email = bindEmailMerge(dialog.querySelector<HTMLDetailsElement>('#merge-email')!, (options) => {
    if (!visible?.rows.length || !actions) return;
    const data = visible;
    const prepare = actions.prepareEmail;
    const mapping = { ...columnMatches };
    void doWork(async () => {
      showStatus('Preparing personalized emails…');
      try {
        email.review(await prepare(data, options, mapping, ask));
        showStatus('');
      } catch (error) {
        if (!(error instanceof DOMException && error.name === 'AbortError')) throw error;
        showStatus('Merge canceled.');
      }
    });
  }, (action) => { void doWork(action); });
  dialog.querySelector('#merge-email')!.addEventListener('keydown', (event) => {
    if (event instanceof KeyboardEvent && event.key === 'Enter' && event.target instanceof HTMLInputElement) event.preventDefault();
  });
  dialog.addEventListener('close', () => email.clearToken());
  const prompts = bindMergePrompts(dialog.querySelector<HTMLDetailsElement>('#merge-prompts')!, insertField);
  const ask = bindMergeAnswer(document.querySelector<HTMLDialogElement>('#merge-answer-dialog')!);
  const labels = bindMailLabels(dialog.querySelector<HTMLDetailsElement>('#merge-labels')!, (layout, contents, output) => {
    if (!visible || !actions) return;
    const data = visible;
    const mapping = { ...columnMatches };
    const save = actions.saveLabels;
    void doWork(async () => {
      showStatus('Preparing mailing labels…');
      const saved = await save(layout, contents, data, mapping, output);
      showStatus(saved ? (output === 'sheet' ? 'Mailing labels exported.' : 'Mailing label template exported.') : '');
    });
  });
  const envelopes = bindEnvelopes(dialog.querySelector<HTMLDetailsElement>('#merge-envelopes')!, (layout, contents, source, output) => {
    if (!actions) return;
    const save = actions.saveEnvelopes;
    void doWork(async () => {
      showStatus('Preparing envelopes…');
      const saved = await save(layout, contents, source, output);
      const result = { selected: 'Envelope exported.', batch: 'Envelopes exported.', template: 'Envelope template exported.' };
      showStatus(saved ? result[output] : '');
    });
  });

  function condition(): MergeCondition {
    return { comparison: comparison.value as MergeComparison, compareTo: compareTo.value, yes: yes.value, no: no.value };
  }

  function updateRule() {
    const kind = rule.value as keyof typeof recordRules;
    ruleCondition.hidden = kind !== 'NEXTIF' && kind !== 'SKIPIF';
    ruleValueLabel.hidden = ruleComparison.value === 'blank' || ruleComparison.value === 'filled';
    ruleHint.textContent = {
      MERGEREC: 'Position in the filtered and sorted recipient list.',
      MERGESEQ: 'Counts records included in this export.',
      NEXT: 'Starts using the next recipient in the same document.',
      NEXTIF: 'Continues in the same document when the comparison matches. Otherwise the next record starts a new document.',
      SKIPIF: 'Drops this document when the comparison matches.',
    }[kind];
  }

  function updateCondition(row = visible?.rows[recipient.valueAsNumber - 1]) {
    compareLabel.hidden = comparison.value === 'blank' || comparison.value === 'filled';
    conditionPreview.hidden = !row || (!yes.value && !no.value);
    const column = visible?.columns.indexOf(field.value) ?? -1;
    const result = row && column >= 0 ? previewCondition(field.value, condition(), recipientText(row[column])) : '';
    conditionResult.value = result || 'No text';
  }

  function address(): CorrespondenceInsertion {
    return { kind: 'ADDRESSBLOCK', country: addressCountry.checked ? '1' : '0' };
  }

  function greeting(): CorrespondenceInsertion {
    const value = greetingName.value;
    return { kind: 'GREETINGLINE', name: value === 'formal' || value === 'first' ? value : 'full', before: greetingBefore.value,
      after: greetingAfter.value, alternate: greetingAlternate.value };
  }

  function updateCorrespondence() {
    const row = recipient.valueAsNumber - 1;
    const format = (insertion: CorrespondenceInsertion) => {
      if (!visible?.rows[row]) return '';
      try {
        return previewCorrespondence(insertion, visible, row, columnMatches) || 'No content for this recipient';
      } catch (error) {
        return error instanceof Error ? error.message : String(error);
      }
    };
    addressResult.textContent = format(address());
    greetingResult.textContent = format(greeting());
  }

  function renderMatchColumn() {
    const names = recipients?.columns ?? [];
    const fieldName = matchField.value as WordMergeField;
    matchColumn.replaceChildren(new Option('Use template mapping or match by name', ''), new Option('Leave blank', 'none'));
    names.forEach((name, index) => matchColumn.add(new Option(name, String(index))));
    const choice = columnMatches[fieldName];
    const index = choice ? names.indexOf(choice) : -1;
    matchColumn.value = choice === '' ? 'none' : index < 0 ? '' : String(index);
  }

  function updatePreview() {
    const data = visible;
    const row = data?.rows[recipient.valueAsNumber - 1];
    single.disabled = busy || !row;
    updateCondition(row);
    updateCorrespondence();
    labels.update(data, recipient.valueAsNumber - 1, columnMatches);
    envelopes.update(data, recipient.valueAsNumber - 1, columnMatches);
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
    email.rows(Boolean(visible?.rows.length));
    updatePreview();
    enable(busy);
  }

  function render() {
    options.hidden = !recipients;
    field.replaceChildren();
    ruleField.replaceChildren();
    barcodeColumn.replaceChildren();
    email.columns(recipients?.columns ?? []);
    filter.replaceChildren(new Option('Any column', ''));
    sort.replaceChildren(new Option('Source order', ''));
    for (const name of recipients?.columns ?? []) {
      for (const control of [field, ruleField, barcodeColumn, filter, sort]) control.add(new Option(name, name));
    }
    search.value = '';
    order.value = 'ascending';
    renderMatchColumn();
    updateRule();
    applyRecipientOptions();
  }

  function showStatus(text: string, error = false) {
    status.textContent = text;
    status.classList.toggle('error', error);
  }

  function enable(locked: boolean) {
    busy = locked;
    for (const control of [source, sheet, range, namedRange, applyRange, field, before, after, capitalization, picture, comparison, compareTo, yes, no,
      filter, search, sort, order, insert, insertCondition, rule, ruleField, ruleComparison, ruleValue, insertRule, close,
      matchField, matchColumn, insertMapped, addressCountry, insertAddress, greetingName, greetingBefore, greetingAfter, greetingAlternate, insertGreeting]) {
      control.disabled = locked;
    }
    all.disabled = recipient.disabled = locked || !visible?.rows.length;
    directoryFirst.disabled = directoryLast.disabled = directorySave.disabled = directoryTemplate.disabled = all.disabled;
    single.disabled = locked || !visible?.rows[recipient.valueAsNumber - 1];
    barcodeColumn.disabled = barcodeType.disabled = barcodeText.disabled = barcodeInsert.disabled = locked;
    labels.lock(locked);
    envelopes.lock(locked);
    email.lock(locked);
    prompts.lock(locked);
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

  function exportRecipients(destination?: MergeDestination) {
    if (!visible?.rows.length || !actions) return;
    const data = visible;
    const matches = { ...columnMatches };
    const save = actions.save;
    void doWork(async () => {
      showStatus('Merging recipients…');
      try {
        if (!await save(data, destination, matches, ask)) { showStatus(''); return; }
        if (typeof destination === 'object') showStatus(destination.kind === 'directory-template' ? 'Directory template exported.' : 'Directory exported.');
        else showStatus(destination === undefined ? 'Merged documents exported.' : 'Recipient document exported.');
      } catch (error) {
        if (!(error instanceof DOMException && error.name === 'AbortError')) throw error;
        showStatus('Merge canceled.');
      }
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
      columnMatches = {};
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
  function insertField(insertion: MergeInsertion): void {
    if (!actions) return;
    try {
      const insert = actions.prepareInsert(insertion);
      // Commit the edit after the dialog releases the editor's input surface.
      dialog.addEventListener('close', () => {
        try {
          insert();
        } catch (error) {
          dialog.showModal();
          showStatus(error instanceof Error ? error.message : String(error), true);
        }
      }, { once: true });
      dialog.close();
    } catch (error) {
      showStatus(error instanceof Error ? error.message : String(error), true);
    }
  }
  function fieldOptions(): MergeFieldOptions {
    const letterCase = capitalization.value === 'Upper' || capitalization.value === 'Lower' ? capitalization.value : '';
    const selected = Object.hasOwn(mergePictures, picture.value) ? picture.value as MergePicture : '';
    return { before: before.value, after: after.value, letterCase, picture: selected };
  }
  insert.addEventListener('click', () => insertField({ kind: 'field', name: field.value, options: fieldOptions() }));
  for (const control of [field, comparison, compareTo, yes, no]) control.addEventListener('input', () => updateCondition());
  insertCondition.addEventListener('click', () => {
    if (!yes.value && !no.value) showStatus('Enter text for at least one result.', true);
    else insertField({ kind: 'conditional', name: field.value, condition: condition() });
  });
  rule.addEventListener('change', updateRule);
  ruleComparison.addEventListener('change', updateRule);
  insertRule.addEventListener('click', () => {
    const kind = rule.value as keyof typeof recordRules;
    if (kind === 'NEXTIF' || kind === 'SKIPIF') {
      insertField({ kind, name: ruleField.value,
        condition: { comparison: ruleComparison.value as MergeComparison, compareTo: ruleValue.value } });
    } else insertField({ kind });
  });
  matchField.addEventListener('change', renderMatchColumn);
  matchColumn.addEventListener('change', () => {
    const fieldName = matchField.value as WordMergeField;
    if (!matchColumn.value) delete columnMatches[fieldName];
    else columnMatches[fieldName] = matchColumn.value === 'none' ? '' : recipients?.columns[Number(matchColumn.value)];
    updateCorrespondence();
    labels.update(visible, recipient.valueAsNumber - 1, columnMatches);
    envelopes.update(visible, recipient.valueAsNumber - 1, columnMatches);
  });
  insertMapped.addEventListener('click', () => insertField({ kind: 'mappedField', field: matchField.value as WordMergeField, options: fieldOptions() }));
  for (const control of [addressCountry, greetingName, greetingBefore, greetingAfter, greetingAlternate]) {
    control.addEventListener('input', updateCorrespondence);
  }
  insertAddress.addEventListener('click', () => insertField(address()));
  insertGreeting.addEventListener('click', () => insertField(greeting()));
  barcodeInsert.addEventListener('click', () => insertField({ kind: 'MERGEBARCODE', column: barcodeColumn.value,
    code: barcodeType.value as BarcodeType, showText: barcodeText.checked }));
  single.addEventListener('click', () => exportRecipients(recipient.valueAsNumber - 1));
  all.addEventListener('click', () => exportRecipients());
  directorySave.addEventListener('click', () => {
    exportRecipients({ kind: 'directory', first: directoryFirst.value ? directoryFirst.valueAsNumber : 1,
      last: directoryLast.value ? directoryLast.valueAsNumber : visible?.rows.length ?? 0 });
  });
  directoryTemplate.addEventListener('click', () => exportRecipients({ kind: 'directory-template' }));
  dialog.addEventListener('cancel', (event) => { if (busy) event.preventDefault(); });
  return {
    reset() {
      generation += 1;
      clearWorkbook();
      recipients = undefined;
      actions = undefined;
      columnMatches = {};
      source.value = '';
      before.value = after.value = capitalization.value = picture.value = '';
      compareTo.value = yes.value = no.value = '';
      comparison.value = '=';
      conditional.open = false;
      rule.value = 'MERGEREC';
      ruleComparison.value = '=';
      ruleValue.value = '';
      recordOptions.open = false;
      directoryPanel.open = false;
      directoryFirst.value = directoryLast.value = '';
      barcodePanel.open = false;
      barcodeType.value = 'QR';
      barcodeText.checked = false;
      correspondence.open = matching.open = false;
      addressCountry.checked = true;
      greetingName.value = 'first';
      greetingBefore.value = 'Dear ';
      greetingAfter.value = ',';
      greetingAlternate.value = 'Hello,';
      labels.reset();
      envelopes.reset();
      prompts.reset();
      email.reset();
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
