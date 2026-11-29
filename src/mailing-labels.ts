import { archiveName, escapeXml, saveWordTemplate, wordDocumentFromBody } from './docx';
import { mergeDocuments, mergeFieldAttributes, type MergeInsertion } from './mail-merge';
import { previewCorrespondence, type CorrespondenceInsertion } from './merge-correspondence';
import type { MergeMapping } from './merge-mapping';
import { invalidXmlText, recipientText, type Recipients } from './recipient-data';

type Dimensions = {
  paperWidth: number; paperHeight: number; labelWidth: number; labelHeight: number;
  left: number; top: number; horizontalGap: number; verticalGap: number;
};

export type LabelLayout = Dimensions & { columns: number; rows: number; firstLabel: number; fontSize: number };
export type LabelContents = { kind: 'address'; includeCountry: boolean } | { kind: 'custom'; text: string };
export type LabelOutput = 'sheet' | 'template';
type MeasuredLayout = LabelLayout & { width: number; height: number; capacity: number };
type TextLabelPart = { kind: 'literal'; text: string } | Extract<MergeInsertion, { kind: 'field' }>;

export const labelStock = {
  letter30: {
    name: 'US Letter, 30 address labels',
    layout: { paperWidth: 215.9, paperHeight: 279.4, labelWidth: 66.675, labelHeight: 25.4,
      left: 4.7625, top: 12.7, horizontalGap: 3.175, verticalGap: 0, columns: 3, rows: 10, firstLabel: 1, fontSize: 9 },
  },
  a4: {
    name: 'A4, 24 address labels',
    layout: { paperWidth: 210, paperHeight: 297, labelWidth: 63.5, labelHeight: 33.9,
      left: 7.25, top: 12.9, horizontalGap: 2.5, verticalGap: 0, columns: 3, rows: 8, firstLabel: 1, fontSize: 9 },
  },
} satisfies Record<string, { name: string; layout: LabelLayout }>;

const dimensions: readonly (keyof Dimensions)[] = [
  'paperWidth', 'paperHeight', 'labelWidth', 'labelHeight', 'left', 'top', 'horizontalGap', 'verticalGap',
];
const fieldOptions = { before: '', after: '', letterCase: '', picture: '' } as const;
const horizontalInset = 90;
const topInset = 70;
const separatorHeight = 1;
const maxLabelContentBytes = 16 * 1024 * 1024;

function measure(input: LabelLayout): MeasuredLayout {
  const result = { ...input, width: 0, height: 0, capacity: input.columns * input.rows };
  for (const name of dimensions) {
    const mm = input[name];
    // Word's custom paper limit is 22 inches in either direction.
    if (!Number.isFinite(mm) || mm < 0 || mm > 558.8) throw new Error('Enter measurements from 0 to 558.8 mm.');
    result[name] = Math.round(mm * 1440 / 25.4);
  }
  if (!Number.isInteger(input.columns) || !Number.isInteger(input.rows) || input.columns < 1 || input.rows < 1 || result.capacity > 100) {
    throw new Error('Use whole numbers for rows and columns, with up to 100 labels per sheet.');
  }
  if (!Number.isInteger(input.firstLabel) || input.firstLabel < 1 || input.firstLabel > result.capacity) {
    throw new Error('Choose a first label from 1 to ' + result.capacity + '.');
  }
  if (!Number.isFinite(input.fontSize) || input.fontSize < 6 || input.fontSize > 24 || !Number.isInteger(input.fontSize * 2)) {
    throw new Error('Choose a font size from 6 to 24 points in half-point steps.');
  }
  result.width = result.labelWidth * result.columns + result.horizontalGap * (result.columns - 1);
  result.height = result.labelHeight * result.rows + result.verticalGap * (result.rows - 1);
  if (result.labelWidth <= 2 * horizontalInset || result.labelHeight < input.fontSize * 24 + topInset) {
    throw new Error('Increase the label size or reduce the font size so a line of text fits.');
  }
  if (result.left + result.width > result.paperWidth || result.top + result.height + separatorHeight > result.paperHeight) {
    throw new Error('The label grid extends beyond the sheet. Check the margins, sizes, and gaps.');
  }
  return result;
}

export function labelSheetCount(input: LabelLayout, records: number): number {
  const { capacity, firstLabel } = measure(input);
  return records ? Math.ceil((records + firstLabel - 1) / capacity) : 0;
}

function addressBlock(contents: Extract<LabelContents, { kind: 'address' }>): CorrespondenceInsertion {
  return { kind: 'ADDRESSBLOCK', country: contents.includeCountry ? '1' : '0' };
}

export function labelToken(column: string): string {
  return /[{}]/.test(column) ? '{{"' + column + '"}}' : '{{' + column + '}}';
}

function labelParts(source: string, columns: string[]): TextLabelPart[] {
  if (invalidXmlText.test(source)) throw new Error('The label text contains characters that Word documents cannot store.');
  const parts: TextLabelPart[] = [];
  let cursor = 0;
  const literal = (text: string) => {
    if (text.includes('{{')) throw new Error('Close each label field with two braces.');
    if (text) parts.push({ kind: 'literal', text });
  };
  for (const match of source.matchAll(/\{\{(?:"([^"\r\n]+)"|([^{}\r\n]+))\}\}/g)) {
    literal(source.slice(cursor, match.index));
    const name = match[1] ?? match[2];
    if (!columns.includes(name)) throw new Error('The label uses a missing recipient column named “' + name + '”.');
    parts.push({ kind: 'field', name, options: fieldOptions });
    cursor = match.index + match[0].length;
  }
  literal(source.slice(cursor));
  if (!parts.some((part) => part.kind === 'field')) throw new Error('Insert at least one recipient column in the custom label.');
  return parts;
}

export function previewLabel(contents: LabelContents, data: Recipients, row: number, matches: MergeMapping): string {
  if (contents.kind === 'address') return previewCorrespondence(addressBlock(contents), data, row, matches);
  const parts = labelParts(contents.text, data.columns);
  const record = data.rows[row];
  if (!record) return '';
  return parts.map((part) => part.kind === 'literal' ? part.text :
    recipientText(record[data.columns.indexOf(part.name)])).join('');
}

function fieldRun(part: MergeInsertion, font: string): string {
  const { instruction, resolvedNumber } = mergeFieldAttributes(part);
  return `<w:fldSimple w:instr="${escapeXml(instruction)}"><w:r>${font}<w:t>${escapeXml(resolvedNumber)}</w:t></w:r></w:fldSimple>`;
}

function literalRun(text: string, font: string): string {
  const content = text.split(/(\r\n|\r|\n|\t)/).filter(Boolean).map((segment) =>
    segment === '\t' ? '<w:tab/>' : /^[\r\n]/.test(segment) ? '<w:br/>' :
      `<w:t xml:space="preserve">${escapeXml(segment)}</w:t>`);
  return `<w:r>${font}${content.join('')}</w:r>`;
}

function labelSheet(layout: MeasuredLayout, content: string, font: string, first: number, end: number, sheet: number): string {
  const repeat = fieldRun({ kind: 'NEXT' }, font) + content;
  const lineHeight = Math.round(layout.fontSize * 24);
  const textProperties = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="${lineHeight}" w:lineRule="exact"/>` +
    `<w:ind w:left="${horizontalInset}" w:right="${horizontalInset}"/>${font}</w:pPr>`;
  const emptyParagraph = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="1" w:lineRule="exact"/></w:pPr></w:p>';
  // Zero table margins anchor the grid at the page margin in Word. Indent
  // the text within its paragraph so the inset cannot shift the grid itself.
  const borderedSides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  const borders = borderedSides.map((side) => `<w:${side} w:val="nil"/>`).join('');
  const margins = borderedSides.slice(0, 4).map((side) => `<w:${side} w:w="0" w:type="dxa"/>`).join('');
  const widths = Array.from({ length: layout.columns },
    (_, column) => column && layout.horizontalGap ? [layout.horizontalGap, layout.labelWidth] : [layout.labelWidth]).flat();
  const columnGrid = widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('');
  const cell = (width: number, content: string, inset = 0) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>` +
    (inset ? `<w:tcMar><w:top w:w="${inset}" w:type="dxa"/></w:tcMar>` : '') + `</w:tcPr>${content}</w:tc>`;
  const row = (height: number, cells: string) =>
    `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="${height}" w:hRule="exact"/></w:trPr>${cells}</w:tr>`;
  const spacer = layout.verticalGap && row(layout.verticalGap, widths.map((width) => cell(width, emptyParagraph)).join(''));
  const rows = Array.from({ length: layout.rows }, (_, index) => {
    const cells = widths.map((width, gridColumn) => {
      if (layout.horizontalGap && gridColumn % 2) return cell(width, emptyParagraph);
      const column = layout.horizontalGap ? gridColumn / 2 : gridColumn;
      const slot = sheet * layout.capacity + index * layout.columns + column;
      if (slot < first || slot >= end) return cell(width, emptyParagraph);
      return cell(width, `<w:p>${textProperties}${slot === first ? content : repeat}</w:p>`, topInset);
    });
    return row(layout.labelHeight, cells.join(''));
  }).join(spacer || '');
  return `<w:tbl><w:tblPr><w:tblW w:w="${layout.width}" w:type="dxa"/><w:jc w:val="left"/><w:tblBorders>${borders}</w:tblBorders>` +
    `<w:tblLayout w:type="fixed"/><w:tblCellMar>${margins}</w:tblCellMar></w:tblPr><w:tblGrid>${columnGrid}</w:tblGrid>${rows}</w:tbl>`;
}

export async function mailingLabels(
  input: LabelLayout, contents: LabelContents, recipients: Recipients, matches: MergeMapping, output: LabelOutput,
): Promise<{ file: Blob; name: string; kind: 'docx' | 'dotx' }> {
  const layout = measure(input);
  const template = output === 'template';
  const first = layout.firstLabel - 1;
  const end = template ? layout.capacity : first + recipients.rows.length;
  const pages = Math.ceil(end / layout.capacity);
  if (!template && !recipients.rows.length) throw new Error('No recipients match the current filter.');
  if (pages > 500) throw new Error('A label document can contain up to 500 sheets. Filter or split the recipient list.');
  const font = `<w:rPr><w:sz w:val="${layout.fontSize * 2}"/><w:szCs w:val="${layout.fontSize * 2}"/></w:rPr>`;
  const content = contents.kind === 'address' ? fieldRun(addressBlock(contents), font) :
    labelParts(contents.text, recipients.columns).map((part) =>
      part.kind === 'literal' ? literalRun(part.text, font) : fieldRun(part, font)).join('');
  // The merge engine parses and clones the expanded XML in memory.
  if (new TextEncoder().encode(content).byteLength * (end - first) > maxLabelContentBytes) {
    throw new Error('The repeated label markup exceeds 16 MB. Simplify the label or split the recipient list.');
  }
  const separator = '<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0" w:line="1" w:lineRule="exact"/></w:pPr></w:p>';
  const right = layout.paperWidth - layout.left - layout.width;
  // The fixed grid and explicit breaks set the page boundary. Leaving the
  // remaining page space available accommodates editors that give the
  // separator or the final table row additional layout height.
  const section = `<w:sectPr><w:pgSz w:w="${layout.paperWidth}" w:h="${layout.paperHeight}"/>` +
    `<w:pgMar w:top="${layout.top}" w:right="${right}" w:bottom="0" w:left="${layout.left}" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
  const layoutFile = await wordDocumentFromBody(Array.from({ length: pages }, (_, sheet) =>
    labelSheet(layout, content, font, first, end, sheet)).join(separator) + section);
  const title = 'Mailing labels';
  if (template) return { file: await saveWordTemplate(layoutFile), name: archiveName(title, '.dotx'), kind: 'dotx' };
  const merged = await mergeDocuments(layoutFile, title, recipients, 0, matches);
  return { file: merged.file, name: archiveName(title, '.docx'), kind: 'docx' };
}
