import type { DocumentApi } from 'superdoc';

type Section = ReturnType<DocumentApi['sections']['list']>['items'][number];
type Orientation = NonNullable<NonNullable<Section['pageSetup']>['orientation']>;
type SectionNumberFormat = NonNullable<NonNullable<Section['pageNumbering']>['format']>;
type SectionBreak = NonNullable<Section['breakType']>;
type LayoutMutation = ReturnType<DocumentApi['sections']['setPageSetup']>
  | ReturnType<DocumentApi['sections']['setOddEvenHeadersFooters']>
  | ReturnType<DocumentApi['create']['paragraph']>;
type Geometry = { width: number; height: number; orientation: Orientation };
type Margins = Record<'top' | 'right' | 'bottom' | 'left' | 'gutter', number>;
type Columns = { count: number; gap: number };

const inch = 25.4;
const papers = [
  { id: 'letter', label: 'Letter', width: 8.5, height: 11 },
  { id: 'legal', label: 'Legal', width: 8.5, height: 14 },
  { id: 'tabloid', label: 'Tabloid', width: 11, height: 17 },
  { id: 'a3', label: 'A3', width: 297 / inch, height: 420 / inch },
  { id: 'a4', label: 'A4', width: 210 / inch, height: 297 / inch },
  { id: 'a5', label: 'A5', width: 148 / inch, height: 210 / inch },
];
const numberFormats = {
  decimal: '1, 2, 3',
  lowerLetter: 'a, b, c',
  upperLetter: 'A, B, C',
  lowerRoman: 'i, ii, iii',
  upperRoman: 'I, II, III',
  numberInDash: '– 1 –, – 2 –, – 3 –',
} satisfies Record<SectionNumberFormat, string>;
const sectionBreaks = {
  nextPage: 'Next page',
  continuous: 'Continuous',
  evenPage: 'Even page',
  oddPage: 'Odd page',
} satisfies Record<SectionBreak, string>;
const marginFields = [
  ['top', 'Top margin'], ['right', 'Right margin'], ['bottom', 'Bottom margin'],
  ['left', 'Left margin'], ['gutter', 'Gutter'],
] as const;

export const pageLayoutMarkup = `
  <dialog id="page-layout-dialog" class="app-dialog layout-dialog" aria-labelledby="page-layout-title">
    <h2 id="page-layout-title">Page layout</h2>
    <label class="layout-section" for="layout-section">Section
      <select id="layout-section"></select>
    </label>
    <div class="layout-settings">
      <form id="page-geometry" class="layout-card">
        <fieldset>
          <legend>Paper</legend>
          <label for="paper-size">Paper size
            <select name="preset" id="paper-size">
              ${papers.map(({ id, label }) => `<option value="${id}">${label}</option>`).join('')}
              <option value="custom">Custom</option>
            </select>
          </label>
          <label for="paper-orientation">Orientation
            <select name="orientation" id="paper-orientation">
              <option value="portrait">Portrait</option>
              <option value="landscape">Landscape</option>
            </select>
          </label>
          <label for="paper-width">Width (in)
            <input id="paper-width" name="width" type="number" min="0.01" step="any" required>
          </label>
          <label for="paper-height">Height (in)
            <input id="paper-height" name="height" type="number" min="0.01" step="any" required>
          </label>
        </fieldset>
        <button class="primary" type="submit">Apply paper</button>
      </form>
      <form id="page-margins" class="layout-card">
        <fieldset>
          <legend>Margins (in)</legend>
          ${marginFields.map(([name, label]) => `<label for="margin-${name}">${label}
            <input id="margin-${name}" name="${name}" type="number" min="0" step="any" required>
          </label>`).join('')}
        </fieldset>
        <button class="primary" type="submit">Apply margins</button>
      </form>
      <form id="page-columns" class="layout-card">
        <fieldset>
          <legend>Equal columns</legend>
          <label for="column-count">Columns
            <input id="column-count" name="count" type="number" min="1" step="1" required>
          </label>
          <label for="column-gap">Gap (in)
            <input id="column-gap" name="gap" type="number" min="0" step="any" required>
          </label>
        </fieldset>
        <button class="primary" type="submit">Apply equal columns</button>
      </form>
      <form id="running-text" class="layout-card">
        <fieldset>
          <legend>Headers and footers</legend>
          <label for="running-position">Position
            <select id="running-position">
              <option value="header">Header</option>
              <option value="footer">Footer</option>
            </select>
          </label>
          <label for="running-variant">Pages
            <select id="running-variant">
              <option value="default">Default</option>
              <option value="first">First page</option>
              <option value="even">Even pages</option>
            </select>
          </label>
          <label class="wide" for="running-copy">Text to append
            <textarea id="running-copy" rows="2" required></textarea>
          </label>
          <label class="layout-checkbox wide" for="different-first">
            <input id="different-first" type="checkbox"> Different first page for this section
          </label>
          <label class="layout-checkbox wide" for="different-even">
            <input id="different-even" type="checkbox"> Different odd and even pages for the document
          </label>
        </fieldset>
        <button class="primary" type="submit">Add text</button>
        <p class="layout-hint">Double-click a header or footer on the page to edit it.</p>
      </form>
      <form id="section-numbering" class="layout-card">
        <fieldset>
          <legend>Page numbering</legend>
          <label for="number-format">Number format
            <select id="number-format">
              ${Object.entries(numberFormats).map(([key, name]) => `<option value="${key}">${name}</option>`).join('')}
            </select>
          </label>
          <label for="number-start">Restart at
            <input id="number-start" type="number" min="1" step="1" placeholder="Keep current">
          </label>
        </fieldset>
        <button class="primary" type="submit">Apply page numbering</button>
      </form>
      <form id="section-flow" class="layout-card">
        <fieldset>
          <legend>Section break</legend>
          <label class="wide" for="section-break-type">Start this section on
            <select id="section-break-type">
              ${Object.entries(sectionBreaks).map(([key, name]) => `<option value="${key}">${name}</option>`).join('')}
            </select>
          </label>
        </fieldset>
        <button class="primary" type="submit">Apply section break</button>
      </form>
    </div>
    <p class="layout-notice" id="layout-notice" role="status" aria-live="polite"></p>
    <form method="dialog" class="dialog-actions">
      <button class="primary">Done</button>
    </form>
  </dialog>
`;

function orient(width: number, height: number, orientation: Orientation): Geometry {
  const short = Math.min(width, height);
  const long = Math.max(width, height);
  return orientation === 'landscape'
    ? { width: long, height: short, orientation }
    : { width: short, height: long, orientation };
}

function dimensions(section: Section): Geometry {
  const width = section.pageSetup?.width ?? 8.5;
  const height = section.pageSetup?.height ?? 11;
  return { width, height, orientation: section.pageSetup?.orientation ?? (width > height ? 'landscape' : 'portrait') };
}

function margins(section: Section): Margins {
  return {
    top: section.margins?.top ?? 1,
    right: section.margins?.right ?? 1,
    bottom: section.margins?.bottom ?? 1,
    left: section.margins?.left ?? 1,
    gutter: section.margins?.gutter ?? 0,
  };
}

function columns(section: Section): Columns {
  return { count: section.columns?.count ?? 1, gap: section.columns?.gap ?? 0.5 };
}

function checkFit(geometry: Geometry, margin: Margins, column: Columns): void {
  const bodyWidth = geometry.width - margin.left - margin.right - margin.gutter;
  if (geometry.height <= margin.top + margin.bottom || bodyWidth <= 0) {
    throw new Error('The page must have space inside its margins.');
  }
  if (!Number.isSafeInteger(column.count) || (column.count - 1) * column.gap + column.count / 1440 > bodyWidth) {
    throw new Error('The columns and their gaps must fit between the page margins.');
  }
}

export function bindPageLayout(dialog: HTMLDialogElement): (document: DocumentApi) => void {
  const geometryForm = dialog.querySelector<HTMLFormElement>('#page-geometry')!;
  const marginsForm = dialog.querySelector<HTMLFormElement>('#page-margins')!;
  const columnsForm = dialog.querySelector<HTMLFormElement>('#page-columns')!;
  const runningForm = dialog.querySelector<HTMLFormElement>('#running-text')!;
  const positionPicker = dialog.querySelector<HTMLSelectElement>('#running-position')!;
  const variantPicker = dialog.querySelector<HTMLSelectElement>('#running-variant')!;
  const runningCopy = dialog.querySelector<HTMLTextAreaElement>('#running-copy')!;
  const differentFirst = dialog.querySelector<HTMLInputElement>('#different-first')!;
  const differentEven = dialog.querySelector<HTMLInputElement>('#different-even')!;
  const numberingForm = dialog.querySelector<HTMLFormElement>('#section-numbering')!;
  const numberFormat = dialog.querySelector<HTMLSelectElement>('#number-format')!;
  const numberStart = dialog.querySelector<HTMLInputElement>('#number-start')!;
  const sectionForm = dialog.querySelector<HTMLFormElement>('#section-flow')!;
  const sectionBreakType = dialog.querySelector<HTMLSelectElement>('#section-break-type')!;
  const targetPicker = dialog.querySelector<HTMLSelectElement>('#layout-section')!;
  const notice = dialog.querySelector<HTMLElement>('#layout-notice')!;
  const presetPicker = dialog.querySelector<HTMLSelectElement>('#paper-size')!;
  const orientationPicker = dialog.querySelector<HTMLSelectElement>('#paper-orientation')!;
  const widthInput = dialog.querySelector<HTMLInputElement>('#paper-width')!;
  const heightInput = dialog.querySelector<HTMLInputElement>('#paper-height')!;
  let document: DocumentApi | undefined;

  function tell(text: string, error = false): void {
    notice.textContent = text;
    notice.classList.toggle('error', error);
  }

  function selectedSection(): Section | undefined {
    return document?.sections.list().items.find(({ address }) => address.sectionId === targetPicker.value);
  }

  function showDimensions(value: Geometry): void {
    widthInput.value = String(Number(value.width.toFixed(6)));
    heightInput.value = String(Number(value.height.toFixed(6)));
    orientationPicker.value = value.orientation;
  }

  function readOrientation(): Orientation {
    return orientationPicker.value === 'landscape' ? 'landscape' : 'portrait';
  }

  function load(section: Section, form?: HTMLFormElement): void {
    if (!form || form === geometryForm) {
      const geometry = dimensions(section);
      const short = Math.min(geometry.width, geometry.height);
      const long = Math.max(geometry.width, geometry.height);
      const halfTwip = 0.5 / 1440;
      presetPicker.value = papers.find((paper) => Math.abs(paper.width - short) < halfTwip &&
        Math.abs(paper.height - long) < halfTwip)?.id ?? 'custom';
      showDimensions(geometry);
    }
    if (!form || form === marginsForm) {
      const margin = margins(section);
      for (const [name] of marginFields) {
        (marginsForm.elements.namedItem(name) as HTMLInputElement).value = String(Number(margin[name].toFixed(4)));
      }
    }
    if (!form || form === columnsForm) {
      const column = columns(section);
      (columnsForm.elements.namedItem('count') as HTMLInputElement).value = String(column.count);
      (columnsForm.elements.namedItem('gap') as HTMLInputElement).value = String(Number(column.gap.toFixed(4)));
    }
    if (!form || form === runningForm) {
      differentFirst.checked = section.titlePage ?? false;
      differentEven.checked = section.oddEvenHeadersFooters ?? false;
    }
    if (!form || form === numberingForm) {
      numberFormat.value = section.pageNumbering?.format ?? 'decimal';
      numberStart.value = section.pageNumbering?.start?.toString() ?? '';
    }
    if (!form || form === sectionForm) {
      sectionBreakType.value = section.breakType ?? 'nextPage';
    }
  }

  function mutate(
    form: HTMLFormElement,
    operation: (doc: DocumentApi, section: Section) => LayoutMutation,
    confirmation: (section: Section) => string,
  ): void {
    const section = selectedSection();
    if (!document || !section) {
      tell('The selected section is no longer available.', true);
      return;
    }
    try {
      const receipt = operation(document, section);
      if (!receipt.success && receipt.failure.code !== 'NO_OP') throw new Error(receipt.failure.message);
      const updated = selectedSection();
      if (updated) load(updated, form);
      tell(receipt.success ? confirmation(section) : 'The section already uses these settings.');
    } catch (error) {
      tell(error instanceof Error ? error.message : String(error), true);
    }
  }

  function apply(
    form: HTMLFormElement,
    operation: (doc: DocumentApi, section: Section) => LayoutMutation,
    label: string,
  ): void {
    form.addEventListener('submit', (event) => {
      event.preventDefault();
      mutate(form, operation, (section) => `${label} applied to section ${section.index + 1}.`);
    });
  }

  presetPicker.addEventListener('change', () => {
    const paper = papers.find(({ id }) => id === presetPicker.value);
    if (paper) showDimensions(orient(paper.width, paper.height, readOrientation()));
  });
  orientationPicker.addEventListener('change', () => {
    if (widthInput.validity.valid && heightInput.validity.valid) {
      showDimensions(orient(widthInput.valueAsNumber, heightInput.valueAsNumber, readOrientation()));
    }
  });
  for (const input of [widthInput, heightInput]) {
    input.addEventListener('input', () => { presetPicker.value = 'custom'; });
  }
  targetPicker.addEventListener('change', () => {
    const section = selectedSection();
    if (section) load(section);
    runningCopy.value = '';
    tell('');
  });
  dialog.addEventListener('close', () => { document = undefined; });

  apply(geometryForm, (doc, section) => {
    const geometry = orient(widthInput.valueAsNumber, heightInput.valueAsNumber, readOrientation());
    checkFit(geometry, margins(section), columns(section));
    return doc.sections.setPageSetup({ target: section.address, ...geometry });
  }, 'Paper settings');
  apply(marginsForm, (doc, section) => {
    const value = Object.fromEntries(marginFields.map(([name]) => [
      name, (marginsForm.elements.namedItem(name) as HTMLInputElement).valueAsNumber,
    ])) as Margins;
    checkFit(dimensions(section), value, columns(section));
    return doc.sections.setPageMargins({ target: section.address, ...value });
  }, 'Margins');
  apply(columnsForm, (doc, section) => {
    const count = (columnsForm.elements.namedItem('count') as HTMLInputElement).valueAsNumber;
    const gap = (columnsForm.elements.namedItem('gap') as HTMLInputElement).valueAsNumber;
    checkFit(dimensions(section), margins(section), { count, gap });
    return doc.sections.setColumns({ target: section.address, count, gap, equalWidth: true });
  }, 'Columns');


  apply(numberingForm, (doc, section) => {
    const format = numberFormat.value as SectionNumberFormat;
    const start = numberStart.value ? numberStart.valueAsNumber : undefined;
    return doc.sections.setPageNumbering({ target: section.address, format, start });
  }, 'Page numbering');
  apply(sectionForm, (doc, section) => {
    return doc.sections.setBreakType({ target: section.address, breakType: sectionBreakType.value as SectionBreak });
  }, 'Section break');

  runningForm.addEventListener('submit', (event) => {
    event.preventDefault();
    const kind = positionPicker.value === 'footer' ? 'footer' : 'header';
    const variant = variantPicker.value === 'first' || variantPicker.value === 'even' ? variantPicker.value : 'default';
    const text = runningCopy.value;
    mutate(runningForm, (doc, section) => {
      if (!text.trim()) throw new Error('Enter text to add.');
      if (variant === 'first' && !section.titlePage) throw new Error('Enable a different first page to add text to that page.');
      if (variant === 'even' && !section.oddEvenHeadersFooters) throw new Error('Enable different odd and even pages to add text to even pages.');
      const result = doc.create.paragraph({
        in: { kind: 'story', storyType: 'headerFooterSlot', section: section.address, headerFooterKind: kind, variant },
        at: { kind: 'documentEnd' },
        text,
      });
      if (result.success) runningCopy.value = '';
      return result;
    }, (section) => `Text added to the ${kind} in section ${section.index + 1}.`);
  });
  differentFirst.addEventListener('change', () => {
    const enabled = differentFirst.checked;
    mutate(runningForm, (doc, section) => doc.sections.setTitlePage({ target: section.address, enabled }),
      (section) => `First-page behavior updated for section ${section.index + 1}.`);
    const section = selectedSection();
    if (section) differentFirst.checked = section.titlePage ?? false;
  });
  differentEven.addEventListener('change', () => {
    const enabled = differentEven.checked;
    mutate(runningForm, (doc) => doc.sections.setOddEvenHeadersFooters({ enabled }),
      () => 'Odd and even page behavior updated.');
    const section = selectedSection();
    if (section) differentEven.checked = section.oddEvenHeadersFooters ?? false;
  });

  return (editorDocument: DocumentApi) => {
    const sections = editorDocument.sections.list().items;
    const first = sections[0];
    if (!first) throw new Error('No editable sections were found.');
    document = editorDocument;
    targetPicker.replaceChildren(...sections.map(({ address, index }) => new Option(`Section ${index + 1}`, address.sectionId)));
    load(first);
    runningCopy.value = '';
    tell('');
    dialog.showModal();
  };
}
