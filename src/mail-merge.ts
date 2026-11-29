import { parse } from 'csv-parse/browser/esm/sync';
import JSZip from 'jszip';
import { keepPackagedMediaUncompressed } from './attachment-package';
import { archiveName, contentNamespace, DOCX, documentName, wordNamespace } from './docx';
import { conditionalFields, conditionalSource, evaluateConditional, fieldKeyword, parseConditional, quoteFieldText,
  type ConditionalInstruction, type MergeCondition, type RawInstruction } from './merge-condition';
import { invalidXmlText, maxRecipientRows, recipientText, validMergeColumn, validateRecipients,
  type Recipients, type RecipientValue } from './recipient-data';

const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const wordPartType = /^application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.(document\.main|header|footer|footnotes|endnotes)\+xml$/;
const settingsPartType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml';
const maxCsvBytes = 4 * 1024 * 1024;
const maxBatchSize = 200 * 1024 * 1024;

export const mergePictures = {
  '#,##0': { kind: '#', label: 'Number with thousands separators', decimals: 0 },
  '#,##0.00': { kind: '#', label: 'Number with two decimals', decimals: 2 },
  '$#,##0.00': { kind: '#', label: 'US dollars', decimals: 2 },
  'yyyy-MM-dd': { kind: '@', label: 'Date YYYY-MM-DD' },
  'MM/dd/yyyy': { kind: '@', label: 'Date MM/DD/YYYY' },
  'MMMM d, yyyy': { kind: '@', label: 'Date with month name' },
} as const;
export type MergePicture = keyof typeof mergePictures | '';
export type MergeFieldOptions = { before: string; after: string; letterCase: '' | 'Upper' | 'Lower'; picture: MergePicture };
type MergeInstruction = MergeFieldOptions & { name: string };
type MergeProgram = { kind: 'merge'; instruction: MergeInstruction } |
  { kind: 'conditional'; condition: ConditionalInstruction<MergeProgram> };

export async function readCsvRecipients(file: File): Promise<Recipients> {
  if (file.size > maxCsvBytes) throw new Error('Choose a CSV file of 4 MB or less.');
  let records: string[][];
  try {
    const source = new TextDecoder('utf-8', { fatal: true }).decode(await file.arrayBuffer());
    records = parse(source, { bom: true, skip_empty_lines: true, to: maxRecipientRows + 2, max_record_size: 128 * 1024 });
  } catch (error) {
    const detail = error instanceof Error && 'lines' in error ? ' Check the CSV near line ' + String(error.lines) + '.' : '';
    throw new Error('Use a UTF-8 CSV with a header row and the same number of columns in every record.' + detail);
  }
  return validateRecipients(records, 'csv');
}

type Field = { program: MergeProgram; first: Element; last: Element; properties?: Element };
type OpenField = { instruction: RawInstruction; start: Element; separator?: Element; nestedResult: boolean };
type FieldLocation = { program: MergeProgram; first: number[]; last: number[]; properties?: Element };
type Story = { path: string; xml: Document; fields: FieldLocation[] };

function wordElement(node: Element, name: string): boolean {
  return node.namespaceURI === wordNamespace && node.localName === name;
}

export function buildMergeInstruction(name: string, options: MergeFieldOptions): string {
  if (!validMergeColumn(name) || invalidXmlText.test(options.before + options.after)) {
    throw new Error('The merge field contains characters that Word documents cannot store.');
  }
  return [
    'MERGEFIELD ' + quoteFieldText(name),
    options.before && '\\b ' + quoteFieldText(options.before),
    options.after && '\\f ' + quoteFieldText(options.after),
    options.letterCase && '\\* ' + options.letterCase,
    options.picture && '\\' + mergePictures[options.picture].kind + ' ' + quoteFieldText(options.picture),
  ].filter(Boolean).join(' ');
}

export function buildConditionalMerge(name: string, condition: MergeCondition) {
  if (invalidXmlText.test(condition.compareTo + condition.yes + condition.no)) {
    throw new Error('The conditional text contains characters that Word documents cannot store.');
  }
  const { prefix, suffix } = conditionalSource(condition);
  const instruction = buildMergeInstruction(name, { before: '', after: '', letterCase: '', picture: '' });
  const run = (node: object) => ({ name: 'w:r', type: 'element', elements: [node] });
  const boundary = (type: string) => run({ name: 'w:fldChar', type: 'element', attributes: { 'w:fldCharType': type } });
  const nested = [boundary('begin'), run({
    name: 'w:instrText', type: 'element', attributes: { 'xml:space': 'preserve' },
    elements: [{ type: 'text', text: ' ' + instruction + ' ' }],
  }), boundary('end')];
  return [prefix, { type: 'field', nodes: nested }, suffix];
}

function parseMergeInstruction(instruction: string): MergeInstruction | undefined {
  if (!/^\s*MERGEFIELD(?:\s|$)/i.test(instruction)) return undefined;
  const invalid = () => new Error('The template contains a MERGEFIELD instruction with unsupported options.');
  const match = /^\s*MERGEFIELD\s+(?:"([^"]+)"|([^\s"\\]+))(?=\s|$)/i.exec(instruction);
  const name = match?.[1] ?? match?.[2];
  if (!match || !name || !validMergeColumn(name)) throw invalid();
  const parsed: MergeInstruction = { name, before: '', after: '', letterCase: '', picture: '' };
  let rest = instruction.slice(match[0].length).trim();
  while (rest) {
    const next = /^\\([#@*bf])\s+(?:"((?:[^"\\]|\\["\\])*)"|([^\s"\\]+))(?=\s|$)/i.exec(rest);
    if (!next) throw invalid();
    const value = next[2]?.replace(/\\(["\\])/g, '$1') ?? next[3];
    const flag = next[1].toLowerCase();
    if (flag === 'b') parsed.before = value;
    else if (flag === 'f') parsed.after = value;
    else if (flag === '#' || flag === '@') {
      if (!Object.hasOwn(mergePictures, value)) throw invalid();
      const picture = value as keyof typeof mergePictures;
      if (mergePictures[picture].kind !== flag || parsed.picture) throw invalid();
      parsed.picture = picture;
    } else {
      switch (value.toLowerCase()) {
        case 'upper': parsed.letterCase = 'Upper'; break;
        case 'lower': parsed.letterCase = 'Lower'; break;
        case 'mergeformat': break;
        default: throw invalid();
      }
    }
    rest = rest.slice(next[0].length).trim();
  }
  return parsed;
}

const longDate = new Intl.DateTimeFormat('en-US', { year: 'numeric', month: 'long', day: 'numeric', timeZone: 'UTC' });
const ungroupedNumber = new Intl.NumberFormat('en-US', { useGrouping: false, maximumSignificantDigits: 21 });

function applyPicture(instruction: MergeInstruction, cell: RecipientValue): string {
  const { name, picture } = instruction;
  const value = recipientText(cell);
  if (!picture) return value;
  const format = mergePictures[picture];
  if (format.kind === '@') {
    const input = typeof cell !== 'string' && cell.kind === 'date' ? cell.value : value.trim();
    if (!value && !input) return '';
    const date = new Date(input + 'T00:00:00Z');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(input) || Number.isNaN(date.valueOf()) || date.toISOString().slice(0, 10) !== input) {
      throw new Error('The “' + name + '” column needs dates in YYYY-MM-DD format.');
    }
    if (picture === 'MMMM d, yyyy') return longDate.format(date);
    if (picture === 'MM/dd/yyyy') return input.slice(5, 7) + '/' + input.slice(8, 10) + '/' + input.slice(0, 4);
    return input;
  }

  if (!value && typeof cell === 'string') return '';
  const input = typeof cell !== 'string' && cell.kind === 'number' ? ungroupedNumber.format(cell.value) : value.trim();
  const amount = /^([+-]?)(\d+)(?:\.(\d+))?$/.exec(input);
  if (!amount) throw new Error('The “' + name + '” column needs numbers with a decimal point and no grouping marks.');
  // Round the requested precision without converting longer decimal values to binary floating point.
  const [, sign, whole, fraction = ''] = amount;
  const { decimals } = format;
  const minor = BigInt(whole + fraction.slice(0, decimals).padEnd(decimals, '0')) + BigInt((fraction[decimals] ?? '0') >= '5');
  const digits = minor.toString().padStart(decimals + 1, '0');
  const integer = digits.slice(0, digits.length - decimals);
  const initialGroup = integer.length % 3 || 3;
  const rest = integer.slice(initialGroup).match(/.{3}/g) ?? [];
  const grouped = [integer.slice(0, initialGroup), ...rest].join(',');
  return (sign === '-' && minor !== 0n ? '-' : '') + (picture.startsWith('$') ? '$' : '') + grouped +
    (decimals ? '.' + digits.slice(-decimals) : '');
}

function runProperties(element: Element): Element | undefined {
  return [...element.children].find((child) => wordElement(child, 'rPr'));
}

function complexResult(field: OpenField, close: Element, program: MergeProgram): Field {
  const first = field.start.parentElement;
  const last = close.parentElement;
  const separator = field.separator?.parentElement;
  const boundaries = [first, last, ...(field.separator ? [separator] : [])];
  if (
    field.nestedResult || !first || !last || first.parentElement !== last.parentElement ||
    boundaries.some((run) => !run || !wordElement(run, 'r') || run.parentElement !== first.parentElement ||
      [...run.children].filter((child) => !wordElement(child, 'rPr')).length !== 1)
  ) {
    throw new Error('A mail merge field spans unsupported document structure.');
  }
  let resultRun: Element | undefined;
  let inResult = false;
  for (let run = first.nextElementSibling; run && run !== last; run = run.nextElementSibling) {
    if (!inResult && program.kind === 'conditional' && wordElement(run, 'fldSimple')) continue;
    if (!wordElement(run, 'r') || [...run.children].some((child) =>
      child.namespaceURI !== wordNamespace || !['rPr', 't', 'tab', 'br', 'instrText', 'fldChar'].includes(child.localName))) {
      throw new Error('A mail merge field spans unsupported document structure.');
    }
    if (run === separator) inResult = true;
    else if (inResult && [...run.children].some((child) => wordElement(child, 't'))) resultRun ??= run;
  }
  return { program, first, last, properties: runProperties(resultRun ?? first) };
}

function usesRecipients(instruction: RawInstruction): boolean {
  return fieldKeyword(instruction) === 'MERGEFIELD' || instruction.some((fragment) =>
    typeof fragment !== 'string' && usesRecipients(fragment));
}

function compileInstruction(raw: RawInstruction): MergeProgram | undefined {
  if (fieldKeyword(raw) === 'IF' && usesRecipients(raw)) {
    return { kind: 'conditional', condition: parseConditional(raw, compileInstruction) };
  }
  if (fieldKeyword(raw) !== 'MERGEFIELD') {
    if (usesRecipients(raw)) throw new Error('A mail merge field is inside an unsupported Word instruction.');
    return undefined;
  }
  if (raw.some((fragment) => typeof fragment !== 'string')) throw new Error('A MERGEFIELD contains an unsupported nested instruction.');
  const instruction = parseMergeInstruction(raw.join(''));
  return instruction && { kind: 'merge', instruction };
}

function appendInstruction(instruction: RawInstruction, text: string): void {
  const before = instruction.at(-1);
  if (typeof before === 'string') instruction[instruction.length - 1] = before + text;
  else instruction.push(text);
}

function scanFields(xml: Document): Field[] {
  const fields: Field[] = [];
  const stack: OpenField[] = [];
  let simple: Element | undefined;
  function nestedInstruction(instruction: RawInstruction, parent?: OpenField): boolean {
    if (!parent) return false;
    if (!parent.separator) parent.instruction.push(instruction);
    else {
      parent.nestedResult = true;
      if (usesRecipients(instruction)) throw new Error('A mail merge field is nested inside another field’s cached result.');
    }
    return true;
  }
  for (const node of xml.getElementsByTagNameNS(wordNamespace, '*')) {
    if (simple?.contains(node)) continue;
    simple = undefined;
    const current = stack.at(-1);
    if (node.localName === 'fldSimple') {
      simple = node;
      const source = [node.getAttributeNS(wordNamespace, 'instr') ?? ''];
      const program = nestedInstruction(source, current) ? undefined : compileInstruction(source);
      if (program) {
        const run = [...node.children].find((child) => wordElement(child, 'r'));
        if ([...node.children].some((child) => !wordElement(child, 'r')) || node.getElementsByTagNameNS(wordNamespace, 'fldChar').length) {
          throw new Error('A mail merge field spans unsupported document structure.');
        }
        fields.push({ program, first: node, last: node, properties: run && runProperties(run) });
      }
    }
    if (node.localName === 'instrText' && current && !current.separator) {
      appendInstruction(current.instruction, node.textContent ?? '');
    }
    if (node.localName !== 'fldChar') continue;
    switch (node.getAttributeNS(wordNamespace, 'fldCharType')) {
      case 'begin':
        stack.push({ start: node, instruction: [], nestedResult: false });
        break;
      case 'separate':
        if (current) current.separator = node;
        break;
      case 'end':
        if (current) {
          stack.pop();
          if (nestedInstruction(current.instruction, stack.at(-1))) break;
          const program = compileInstruction(current.instruction);
          if (program) fields.push(complexResult(current, node, program));
        }
        break;
    }
  }
  if (stack.some(({ instruction }) => usesRecipients(instruction))) throw new Error('The template contains an unclosed merge field.');
  return fields;
}

function parseXml(source: string): Document {
  const xml = new DOMParser().parseFromString(source, 'application/xml');
  if (xml.getElementsByTagNameNS('*', 'parsererror').length) throw new Error('A Word document part contains malformed XML.');
  return xml;
}

function writeField(xml: Document, field: Pick<Field, 'first' | 'last' | 'properties'>, value: string): void {
  const run = xml.createElementNS(wordNamespace, 'w:r');
  if (field.properties) run.append(field.properties.cloneNode(true));
  for (const chunk of value.split(/(\r\n|\n|\r|\t)/)) {
    if (!chunk) continue;
    if (chunk === '\t') run.append(xml.createElementNS(wordNamespace, 'w:tab'));
    else if (/^[\r\n]/.test(chunk)) run.append(xml.createElementNS(wordNamespace, 'w:br'));
    else {
      const text = xml.createElementNS(wordNamespace, 'w:t');
      text.setAttributeNS(xmlNamespace, 'xml:space', 'preserve');
      text.textContent = chunk;
      run.append(text);
    }
  }
  field.first.before(run);
  for (let previous: Element | null = field.first; previous;) {
    const following: Element | null = previous.nextElementSibling;
    previous.remove();
    if (previous === field.last) break;
    previous = following;
  }
}

function elementPath(element: Element): number[] {
  const path: number[] = [];
  for (let current = element; current.parentElement; current = current.parentElement) {
    path.push(Array.from(current.parentElement.children).indexOf(current));
  }
  return path.reverse();
}

function atPath(root: Element, path: number[]): Element {
  return path.reduce((element, index) => element.children[index], root);
}

function columnsFor(program: MergeProgram): string[] {
  return program.kind === 'merge' ? [program.instruction.name] : conditionalFields(program.condition).flatMap(columnsFor);
}

function resolveField(program: MergeProgram, values: Map<string, RecipientValue>): string {
  if (program.kind === 'conditional') return evaluateConditional(program.condition, (field) => resolveField(field, values));
  const { name, before, after, letterCase } = program.instruction;
  const formatted = applyPicture(program.instruction, values.get(name)!);
  const value = letterCase === 'Upper' ? formatted.toUpperCase() : letterCase === 'Lower' ? formatted.toLowerCase() : formatted;
  return value ? before + value + after : '';
}

export function previewCondition(name: string, condition: MergeCondition, value: string): string {
  const { prefix, suffix } = conditionalSource(condition);
  return evaluateConditional(parseConditional([prefix, [name], suffix], () => value), (result) => result);
}

function mergeStory(story: Story, values: Map<string, RecipientValue>): string {
  const xml = story.xml.cloneNode(true) as Document;
  // Resolve all boundaries before changing any siblings in the cloned XML.
  const fields = story.fields.map(({ program, first, last, properties }) => ({
    program, properties, first: atPath(xml.documentElement, first), last: atPath(xml.documentElement, last),
  }));
  for (const field of fields) {
    writeField(xml, field, resolveField(field.program, values));
  }
  return new XMLSerializer().serializeToString(xml);
}

export async function mergeDocuments(
  template: Blob, title: string, recipients: Recipients, selectedRow?: number,
): Promise<{ file: Blob; name: string; kind: 'docx' | 'zip' }> {
  const zip = await JSZip.loadAsync(await template.arrayBuffer());
  keepPackagedMediaUncompressed(zip);
  const manifest = zip.file('[Content_Types].xml');
  if (!manifest) throw new Error('The template has no Word content type manifest.');
  const parts = [...parseXml(await manifest.async('string')).getElementsByTagNameNS(contentNamespace, 'Override')];
  const stories: Story[] = [];
  for (const part of parts) {
    const type = part.getAttribute('ContentType') ?? '';
    if (!wordPartType.test(type) && type !== settingsPartType) continue;
    const path = part.getAttribute('PartName')?.replace(/^\//, '');
    const source = path && zip.file(path);
    if (!source) throw new Error('A Word document part could not be read.');
    const xml = parseXml(await source.async('string'));
    if (type === settingsPartType) {
      const connection = [...xml.getElementsByTagNameNS(wordNamespace, 'mailMerge')];
      for (const element of connection) element.remove();
      if (connection.length) zip.file(path, new XMLSerializer().serializeToString(xml));
      continue;
    }
    const fields = scanFields(xml).map(({ first, last, ...field }) => ({
      ...field, first: elementPath(first), last: elementPath(last),
    }));
    if (fields.length) stories.push({ path, xml, fields });
  }
  if (!stories.length) throw new Error('Insert at least one merge field in the template.');
  const missing = new Set(stories.flatMap(({ fields }) => fields.flatMap(({ program }) => columnsFor(program)))
    .filter((name) => !recipients.columns.includes(name)));
  if (missing.size) {
    const columns = recipients.source === 'csv' ? 'CSV columns' : 'Worksheet columns';
    throw new Error(columns + ' missing for ' + [...missing].slice(0, 8).join(', ') + '.');
  }

  async function build(row: RecipientValue[]): Promise<ArrayBuffer> {
    const values = new Map(recipients.columns.map((name, index) => [name, row[index]]));
    for (const story of stories) zip.file(story.path, mergeStory(story, values));
    return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  }
  const nameForRow = (index: number) => archiveName(documentName(title).slice(0, 120) + ' - ' + (index + 1), '.docx');
  if (selectedRow !== undefined) {
    const row = recipients.rows[selectedRow];
    if (!row) throw new Error('Choose a recipient from the preview.');
    return { kind: 'docx', name: nameForRow(selectedRow), file: new Blob([await build(row)], { type: DOCX }) };
  }
  if (recipients.rows.length > 500) throw new Error('A batch can contain up to 500 recipients. Filter the list or split the recipient source.');
  const archive = new JSZip();
  let total = 0;
  for (const [index, row] of recipients.rows.entries()) {
    const document = await build(row);
    total += document.byteLength;
    if (total > maxBatchSize) throw new Error('This batch exceeds 200 MB. Filter the list or split the recipient source.');
    archive.file(nameForRow(index), document);
  }
  const file = await archive.generateAsync({ type: 'blob', mimeType: 'application/zip' });
  return { kind: 'zip', name: archiveName(documentName(title).slice(0, 120) + ' - merged', '.zip'), file };
}
