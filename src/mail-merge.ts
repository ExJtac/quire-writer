import { parse } from 'csv-parse/browser/esm/sync';
import JSZip from 'jszip';
import { keepPackagedMediaUncompressed } from './attachment-package';
import { archiveName, DOCX, documentName, setWordFormat, wordNamespace, wordSettingsType, writeWordPackage } from './docx';
import { comparisonFields, comparisonSource, conditionalSource, evaluateConditional, expressionFields, fieldKeyword,
  parseConditional, parseRecordComparison, quoteFieldText, resolveComparison, resolveExpression,
  type ComparisonInstruction, type ComparisonOptions, type ConditionalInstruction, type MergeCondition, type RawInstruction,
} from './merge-condition';
import { correspondenceInstruction, parseCorrespondence, renderCorrespondence, type CorrespondenceField, type CorrespondenceInsertion,
} from './merge-correspondence';
import { directoryBody, drawingIdAllocator, setDirectoryTemplate, type DirectoryDestination } from './merge-directory';
import { barcodeImages, barcodeInstruction, parseBarcode, type BarcodeField, type BarcodeInsertion, type BarcodeValue } from './merge-barcode';
import { emailHeaders, emailMessage, type EmailDestination } from './merge-email';
import type { EmailMessage } from './merge-email-contract';
import { matchMergeColumns, readMergeMapping, wordMergeField, wordMergeFields, type MergeMapping, type WordMergeField } from './merge-mapping';
import { declaredBookmark, parseAssignment, parsePrompt, parseReference, promptFieldInstruction, referencedBookmark,
  type BookmarkAssignment, type BookmarkReference, type PromptField, type PromptInsertion, type RequestMergeAnswer,
} from './merge-prompts';
import { manifestPath, overrides, readManifest, readRelationships, relationshipNamespace, relationshipPath, writeXml } from './package-xml';
import { invalidXmlText, maxRecipientRows, recipientText, validMergeColumn, validateRecipients,
  type Recipients, type RecipientValue } from './recipient-data';

const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const wordPartType = /^application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.(document\.main|header|footer|footnotes|endnotes)\+xml$/;
const recipientPartTypes = new Set([
  'application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml',
  'application/vnd.ms-word.mailMergeRecipientData+xml',
]);
const officeRelationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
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
export type MergeDestination = number | DirectoryDestination;
export const recordRules = {
  MERGEREC: 'Record number', MERGESEQ: 'Merge sequence number', NEXT: 'Next record',
  NEXTIF: 'Next record if', SKIPIF: 'Skip record if',
} as const;
type ConditionalRule = 'NEXTIF' | 'SKIPIF';
type Counter = 'MERGEREC' | 'MERGESEQ';
export type MergeInsertion = { kind: 'field'; name: string; options: MergeFieldOptions } |
  { kind: 'mappedField'; field: WordMergeField; options: MergeFieldOptions } |
  { kind: 'conditional'; name: string; condition: MergeCondition } |
  { kind: Counter | 'NEXT' } |
  { kind: ConditionalRule; name: string; condition: ComparisonOptions } | CorrespondenceInsertion | PromptInsertion | BarcodeInsertion;
type MergeInstruction = MergeFieldOptions & { name: string; mapped?: WordMergeField };
type ValueProgram = { kind: 'merge'; instruction: MergeInstruction } |
  { kind: 'conditional'; condition: ConditionalInstruction<ValueProgram> } | { kind: Counter } | CorrespondenceField |
  Extract<PromptField, { kind: 'FILLIN' }> | BookmarkReference;
type RecordRule = { kind: 'NEXT' } | { kind: ConditionalRule; condition: ComparisonInstruction<ValueProgram> };
type Binding = Extract<PromptField, { kind: 'ASK' }> | BookmarkAssignment<ValueProgram>;
type MergeProgram = ValueProgram | RecordRule | Binding | BarcodeField;
const mergeKeywords = new Set(['MERGEFIELD', 'MERGEREC', 'MERGESEQ', 'ADDRESSBLOCK', 'GREETINGLINE', 'MERGEBARCODE', 'ASK', 'FILLIN', 'SET']);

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
type OpenField = { instruction: RawInstruction; textNodes?: Element[]; start: Element; separator?: Element; nestedResult: boolean };
type Instruction = { raw: RawInstruction; simple: Element } | { raw: RawInstruction; begin: OpenField; end: Element };
type StorySource = { path: string; xml: Document; main: boolean; instructions: Instruction[]; cached: RawInstruction[]; unclosed: OpenField[] };
type FieldLocation = { program: MergeProgram; first: number[]; last: number[]; properties?: Element };
type Story = { path: string; xml: Document; fields: FieldLocation[]; main: boolean };

function wordElement(node: Element, name: string): boolean {
  return node.namespaceURI === wordNamespace && node.localName === name;
}

function buildMergeInstruction(name: string, options: MergeFieldOptions, mapped = false): string {
  if (!validMergeColumn(name) || invalidXmlText.test(options.before + options.after)) {
    throw new Error('The merge field contains characters that Word documents cannot store.');
  }
  return [
    'MERGEFIELD ' + quoteFieldText(name),
    mapped && '\\m',
    options.before && '\\b ' + quoteFieldText(options.before),
    options.after && '\\f ' + quoteFieldText(options.after),
    options.letterCase && '\\* ' + options.letterCase,
    options.picture && '\\' + mergePictures[options.picture].kind + ' ' + quoteFieldText(options.picture),
  ].filter(Boolean).join(' ');
}

function nestedMergeTokens(name: string, prefix: string, suffix: string) {
  if (invalidXmlText.test(suffix)) throw new Error('The merge rule contains characters that Word documents cannot store.');
  const instruction = buildMergeInstruction(name, { before: '', after: '', letterCase: '', picture: '' });
  const run = (node: object) => ({ name: 'w:r', type: 'element', elements: [node] });
  const boundary = (type: string) => run({ name: 'w:fldChar', type: 'element', attributes: { 'w:fldCharType': type } });
  const nested = [boundary('begin'), run({
    name: 'w:instrText', type: 'element', attributes: { 'xml:space': 'preserve' },
    elements: [{ type: 'text', text: ' ' + instruction + ' ' }],
  }), boundary('end')];
  return [prefix, { type: 'field', nodes: nested }, suffix];
}

export function mergeFieldAttributes(insertion: MergeInsertion) {
  switch (insertion.kind) {
    case 'field':
      return {
        instruction: buildMergeInstruction(insertion.name, insertion.options), instructionTokens: null,
        identifier: 'MERGEFIELD', resolvedNumber: `«${insertion.name}»`,
      };
    case 'mappedField': {
      const [label] = wordMergeFields[insertion.field];
      return {
        instruction: buildMergeInstruction(insertion.field, insertion.options, true), instructionTokens: null,
        identifier: 'MERGEFIELD', resolvedNumber: `«${label}»`,
      };
    }
    case 'conditional':
      return {
        instruction: ' IF ', instructionTokens: nestedMergeTokens(insertion.name, ' IF ', conditionalSource(insertion.condition)),
        identifier: 'IF', resolvedNumber: `«If ${insertion.name}»`,
      };
    case 'NEXTIF':
    case 'SKIPIF': {
      const prefix = ` ${insertion.kind} `;
      return {
        instruction: prefix, instructionTokens: nestedMergeTokens(insertion.name, prefix, comparisonSource(insertion.condition) + ' '),
        identifier: insertion.kind, resolvedNumber: `«${recordRules[insertion.kind]}»`,
      };
    }
    case 'ADDRESSBLOCK':
    case 'GREETINGLINE':
      return {
        instruction: correspondenceInstruction(insertion), instructionTokens: null, identifier: insertion.kind,
        resolvedNumber: insertion.kind === 'ADDRESSBLOCK' ? '«Address block»' : '«Greeting line»',
      };
    case 'MERGEBARCODE':
      return {
        instruction: barcodeInstruction(insertion), instructionTokens: null, identifier: insertion.kind,
        resolvedNumber: `«Barcode: ${insertion.column}»`,
      };
    case 'FILLIN':
    case 'ASK':
    case 'SET':
    case 'REF': {
      const label = insertion.kind === 'FILLIN' ? 'Fill in' : insertion.kind === 'REF' ? insertion.bookmark
        : (insertion.kind === 'ASK' ? 'Ask ' : 'Set ') + insertion.bookmark;
      return { instruction: promptFieldInstruction(insertion), instructionTokens: null, identifier: insertion.kind, resolvedNumber: `«${label}»` };
    }
    default:
      return {
        instruction: insertion.kind, instructionTokens: null,
        identifier: insertion.kind, resolvedNumber: `«${recordRules[insertion.kind]}»`,
      };
  }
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
    const next = /^\\(?:(m)|([#@*bf])\s+(?:"((?:[^"\\]|\\["\\])*)"|([^\s"\\]+)))(?=\s|$)/i.exec(rest);
    if (!next) throw invalid();
    const value = next[3]?.replace(/\\(["\\])/g, '$1') ?? next[4];
    const flag = (next[1] ?? next[2]).toLowerCase();
    if (flag === 'm') {
      const field = wordMergeField(name);
      if (!field) throw new Error('The template contains an unknown Word mapped field “' + name + '”.');
      parsed.mapped = field;
    } else if (flag === 'b') parsed.before = value;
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
    if (!inResult && ('condition' in program || program.kind === 'SET') && wordElement(run, 'fldSimple')) continue;
    if (!wordElement(run, 'r') || [...run.children].some((child) => child.namespaceURI !== wordNamespace ||
      (!['rPr', 't', 'tab', 'br', 'instrText', 'fldChar'].includes(child.localName) &&
        !(inResult && program.kind === 'MERGEBARCODE' && child.localName === 'drawing')))) {
      throw new Error('A mail merge field spans unsupported document structure.');
    }
    if (run === separator) inResult = true;
    else if (inResult && [...run.children].some((child) => wordElement(child, 't'))) resultRun ??= run;
  }
  return { program, first, last, properties: runProperties(resultRun ?? first) };
}

function usesMerge(instruction: RawInstruction, bookmarks: ReadonlySet<string>): boolean {
  const keyword = fieldKeyword(instruction);
  return mergeKeywords.has(keyword) || Object.hasOwn(recordRules, keyword) || !!referencedBookmark(instruction, bookmarks) ||
    instruction.some((fragment) => typeof fragment !== 'string' && usesMerge(fragment, bookmarks));
}

function checkNoOperands(raw: RawInstruction, keyword: Counter | 'NEXT'): void {
  if (raw.some((fragment) => typeof fragment !== 'string') ||
      raw.join('').trim().replace(/\s+\\\*\s+MERGEFORMAT$/i, '').toUpperCase() !== keyword) {
    throw new Error(`The template contains an unsupported ${keyword} instruction.`);
  }
}

function compileValue(raw: RawInstruction, bookmarks: ReadonlySet<string>): ValueProgram | undefined {
  const keyword = fieldKeyword(raw);
  if (keyword === 'MERGEREC' || keyword === 'MERGESEQ') {
    checkNoOperands(raw, keyword);
    return { kind: keyword };
  }
  if (keyword === 'IF' && usesMerge(raw, bookmarks)) {
    return { kind: 'conditional', condition: parseConditional(raw, (nested) => compileValue(nested, bookmarks)) };
  }
  if (keyword === 'FILLIN') return parsePrompt(raw, 'FILLIN');
  const bookmark = referencedBookmark(raw, bookmarks);
  if (bookmark) return parseReference(raw, bookmark);
  if (keyword === 'ADDRESSBLOCK' || keyword === 'GREETINGLINE') return parseCorrespondence(raw, keyword);
  if (keyword !== 'MERGEFIELD') {
    if (usesMerge(raw, bookmarks)) throw new Error('A mail merge field is inside an unsupported Word instruction.');
    return undefined;
  }
  if (raw.some((fragment) => typeof fragment !== 'string')) throw new Error('A MERGEFIELD contains an unsupported nested instruction.');
  const instruction = parseMergeInstruction(raw.join(''));
  return instruction && { kind: 'merge', instruction };
}

function compileInstruction(raw: RawInstruction, bookmarks: ReadonlySet<string>): MergeProgram | undefined {
  const keyword = fieldKeyword(raw);
  if (keyword === 'MERGEBARCODE') return parseBarcode(raw);
  if (keyword === 'ASK') return parsePrompt(raw, 'ASK');
  if (keyword === 'SET') return parseAssignment(raw, (nested) => compileValue(nested, bookmarks));
  if (keyword === 'NEXT') {
    checkNoOperands(raw, keyword);
    return { kind: keyword };
  }
  if (keyword === 'NEXTIF' || keyword === 'SKIPIF') {
    return { kind: keyword, condition: parseRecordComparison(raw, (nested) => compileValue(nested, bookmarks), keyword) };
  }
  return compileValue(raw, bookmarks);
}

function appendInstruction(instruction: RawInstruction, text: string): void {
  const before = instruction.at(-1);
  if (typeof before === 'string') instruction[instruction.length - 1] = before + text;
  else instruction.push(text);
}

function scanInstructions(xml: Document | Element, visit?: (field: Instruction) => void): Pick<StorySource, 'instructions' | 'cached' | 'unclosed'> {
  const instructions: Instruction[] = [];
  const cached: RawInstruction[] = [];
  const stack: OpenField[] = [];
  let simple: Element | undefined;
  function nestedInstruction(instruction: RawInstruction, parent?: OpenField): boolean {
    if (!parent) return false;
    if (!parent.separator) parent.instruction.push(instruction);
    else {
      parent.nestedResult = true;
      cached.push(instruction);
    }
    return true;
  }
  for (const node of xml.getElementsByTagNameNS(wordNamespace, '*')) {
    if (simple?.contains(node)) continue;
    simple = undefined;
    const current = stack.at(-1);
    if (node.localName === 'fldSimple') {
      simple = node;
      const raw = [node.getAttributeNS(wordNamespace, 'instr') ?? ''];
      const field = { raw, simple };
      if (!nestedInstruction(raw, current)) instructions.push(field);
      visit?.(field);
    }
    if (node.localName === 'instrText' && current && !current.separator) {
      appendInstruction(current.instruction, node.textContent ?? '');
      current.textNodes?.push(node);
    }
    if (node.localName !== 'fldChar') continue;
    switch (node.getAttributeNS(wordNamespace, 'fldCharType')) {
      case 'begin':
        stack.push({ start: node, instruction: [], textNodes: visit && [], nestedResult: false });
        break;
      case 'separate':
        if (current) current.separator = node;
        break;
      case 'end':
        if (current) {
          stack.pop();
          const field = { raw: current.instruction, begin: current, end: node };
          if (!nestedInstruction(field.raw, stack.at(-1))) instructions.push(field);
          visit?.(field);
        }
        break;
    }
  }
  return { instructions, cached, unclosed: stack };
}

function remapDirectoryFields(blocks: Element[], names: ReadonlyMap<string, string>): void {
  if (!names.size) return;
  for (const block of blocks) scanInstructions(block, (field) => {
    const [source] = field.raw;
    if (field.raw.length !== 1 || typeof source !== 'string') return;
    const next = source.replace(/^(\s*(?:REF|PAGEREF|NOTEREF)\s+)(?:"([^"\\]+)"|([^\s\\"]+))(?=\s|\\|$)/i,
      (original, prefix: string, quoted?: string, bare?: string) => {
        const renamed = names.get((quoted ?? bare ?? '').toUpperCase());
        return renamed ? prefix + (quoted ? quoteFieldText(renamed) : renamed) : original;
      });
    if (source === next) return;
    if ('simple' in field) field.simple.setAttributeNS(wordNamespace, 'w:instr', next);
    else {
      const [first, ...rest] = field.begin.textNodes ?? [];
      if (!first) return;
      first.setAttributeNS(xmlNamespace, 'xml:space', 'preserve');
      first.textContent = next;
      for (const node of rest) node.textContent = '';
    }
  });
}

function compileFields(story: StorySource, bookmarks: ReadonlySet<string>): FieldLocation[] {
  if (story.cached.some((raw) => usesMerge(raw, bookmarks))) {
    throw new Error('A mail merge field is nested inside another field’s cached result.');
  }
  if (story.unclosed.some(({ instruction }) => usesMerge(instruction, bookmarks))) {
    throw new Error('The template contains an unclosed merge field.');
  }
  return story.instructions.flatMap((field) => {
    const program = compileInstruction(field.raw, bookmarks);
    if (!program) return [];
    if ('simple' in field) {
      const node = field.simple;
      const run = [...node.children].find((child) => wordElement(child, 'r'));
      if ([...node.children].some((child) => !wordElement(child, 'r')) || node.getElementsByTagNameNS(wordNamespace, 'fldChar').length) {
        throw new Error('A mail merge field spans unsupported document structure.');
      }
      const location = elementPath(node);
      return [{ program, first: location, last: location, properties: run && runProperties(run) }];
    }
    const { first, last, ...result } = complexResult(field.begin, field.end, program);
    return [{ ...result, first: elementPath(first), last: elementPath(last) }];
  });
}

function parseXml(source: string): Document {
  const xml = new DOMParser().parseFromString(source, 'application/xml');
  if (xml.getElementsByTagNameNS('*', 'parsererror').length) throw new Error('A Word document part contains malformed XML.');
  return xml;
}

function textRun(xml: Document, value: string, properties?: Element): Element {
  const run = xml.createElementNS(wordNamespace, 'w:r');
  if (properties) run.append(properties.cloneNode(true));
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
  return run;
}

function writeField(field: Pick<Field, 'first' | 'last'>, runs: Element[]): void {
  field.first.before(...runs);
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
  if (program.kind === 'merge') return program.instruction.mapped ? [] : [program.instruction.name];
  if (program.kind === 'MERGEBARCODE') return [program.column];
  if (program.kind === 'SET') return expressionFields(program.value).flatMap(columnsFor);
  return 'condition' in program ? comparisonFields(program.condition).flatMap(columnsFor) : [];
}

type RecordValues = { number: number; sequence: number; values: Map<string, RecipientValue>; mapping: MergeMapping };
type BookmarkValues = ReadonlyMap<string, () => Promise<string>>;
type FieldValue = () => string | BarcodeValue | Promise<string>;
type Ask = (field: PromptField, record: RecordValues) => Promise<string>;

function isRecordRule(program: MergeProgram): program is RecordRule {
  return program.kind === 'NEXT' || program.kind === 'NEXTIF' || program.kind === 'SKIPIF';
}

async function detachRecipientSource(zip: JSZip, path: string, xml: Document): Promise<MergeMapping> {
  const connections = [...xml.getElementsByTagNameNS(wordNamespace, 'mailMerge')];
  if (!connections.length) return {};
  const mapping = readMergeMapping(connections[0]);
  const relationshipIds = (parent: Document | Element) => [...parent.getElementsByTagNameNS(wordNamespace, '*')]
    .map((element) => element.getAttributeNS(officeRelationshipNamespace, 'id')).filter(Boolean);
  const disconnected = new Set(connections.flatMap(relationshipIds));
  connections.forEach((element) => element.remove());
  writeXml(zip, path, xml);
  const rels = relationshipPath(path);
  if (disconnected.size && zip.file(rels)) {
    for (const id of relationshipIds(xml)) disconnected.delete(id);
    const relationships = await readRelationships(zip, path);
    for (const edge of [...relationships.getElementsByTagNameNS(relationshipNamespace, 'Relationship')]) {
      if (disconnected.has(edge.getAttribute('Id'))) edge.remove();
    }
    writeXml(zip, rels, relationships);
  }
  return mapping;
}

function resolveField(program: ValueProgram, record: RecordValues, bookmarks: BookmarkValues, ask: Ask): string | Promise<string> {
  if (program.kind === 'conditional') return resolveConditional(program.condition);
  async function resolveConditional(condition: ConditionalInstruction<ValueProgram>): Promise<string> {
    const evaluate = (field: ValueProgram) => resolveField(field, record, bookmarks, ask);
    const matches = await resolveComparison(condition, evaluate);
    return resolveExpression(matches ? condition.yes : condition.no, evaluate);
  }
  if (program.kind === 'FILLIN') return ask(program, record);
  if (program.kind === 'REF') {
    const read = bookmarks.get(program.bookmark);
    if (!read) throw new Error(`Place the Ask or Set Bookmark field for “${program.bookmark}” before its reference.`);
    return read().then((value) => program.letterCase === 'upper' ? value.toUpperCase() : program.letterCase === 'lower' ? value.toLowerCase() : value);
  }
  if (program.kind === 'ADDRESSBLOCK' || program.kind === 'GREETINGLINE') {
    return renderCorrespondence(program, (field) => recipientText(record.values.get(record.mapping[field] ?? '') ?? ''));
  }
  if (program.kind !== 'merge') return String(program.kind === 'MERGEREC' ? record.number : record.sequence);
  const { name, mapped, before, after, letterCase } = program.instruction;
  const column = mapped ? record.mapping[mapped] : name;
  const formatted = applyPicture(program.instruction, record.values.get(column ?? '') ?? '');
  const value = letterCase === 'Upper' ? formatted.toUpperCase() : letterCase === 'Lower' ? formatted.toLowerCase() : formatted;
  return value ? before + value + after : '';
}

function bindField(program: ValueProgram | Binding | BarcodeField, record: RecordValues, bookmarks: BookmarkValues, ask: Ask) {
  if (program.kind === 'MERGEBARCODE') {
    return { bookmarks, value: () => ({ field: program, data: recipientText(record.values.get(program.column) ?? ''), recipient: record.number }) };
  }
  if (program.kind !== 'ASK' && program.kind !== 'SET') {
    return { bookmarks, value: () => resolveField(program, record, bookmarks, ask) };
  }
  let answer: Promise<string> | undefined;
  const read = () => answer ??= program.kind === 'ASK' ? ask(program, record)
    : resolveExpression(program.value, (field) => resolveField(field, record, bookmarks, ask));
  // Captured maps preserve the active definition when a later field reassigns the name.
  return { bookmarks: new Map(bookmarks).set(program.bookmark, read), value: async () => { await read(); return ''; } };
}

export function previewCondition(name: string, condition: MergeCondition, value: string): string {
  return evaluateConditional(parseConditional([' IF ', [name], conditionalSource(condition)], () => value), (result) => result);
}

async function mergeStory(story: Story, plan: MergeDocumentPlan, ask: Ask, drawBarcode: ReturnType<typeof barcodeImages>['draw']): Promise<Document> {
  const xml = story.xml.cloneNode(true) as Document;
  // Resolve all boundaries before changing any siblings in the cloned XML.
  const fields = story.fields.map(({ program, first, last, properties }) => ({
    program, properties, first: atPath(xml.documentElement, first), last: atPath(xml.documentElement, last),
  }));
  let bookmarks = plan.firstBookmarks;
  for (const [index, field] of fields.entries()) {
    let value = plan.body[index];
    if (!story.main && !isRecordRule(field.program)) {
      const bound = bindField(field.program, plan.first, bookmarks, ask);
      bookmarks = bound.bookmarks;
      value = bound.value;
    }
    const result = value ? await value() : '';
    writeField(field, typeof result === 'string' ? [textRun(xml, result, field.properties)] : await drawBarcode(story.path, xml, result));
  }
  return xml;
}

type MergeDocumentPlan = { first: RecordValues; firstBookmarks: BookmarkValues; body: (FieldValue | undefined)[]; sequence: number };

async function planDocument(
  recipients: Recipients, mapping: MergeMapping, start: number, sequence: number, main: Story | undefined, hasOtherStories: boolean, ask: Ask,
): Promise<{ next: number; document?: MergeDocumentPlan }> {
  const recordAt = (index: number, order: number): RecordValues | undefined => {
    const row = recipients.rows[index];
    return row && { number: index + 1, sequence: order, mapping,
      values: new Map(recipients.columns.map((name, column) => [name, row[column]])) };
  };
  const first = recordAt(start, sequence);
  if (!first) return { next: start + 1 };
  const body: (FieldValue | undefined)[] = [];
  let bookmarks: BookmarkValues = new Map();
  let firstBookmarks = bookmarks;
  const fields = main?.fields ?? [];
  let index = start;
  let record: RecordValues | undefined = first;
  let used = hasOtherStories;
  let nextSequence = sequence + Number(used);
  // Plan bindings before formatting any values. A matching SKIPIF cancels
  // even values that preceded it in the template.
  for (const { program } of fields) {
    if (!record) {
      body.push(undefined);
      continue;
    }
    if (!isRecordRule(program)) {
      const bound = bindField(program, record, bookmarks, ask);
      bookmarks = bound.bookmarks;
      if (index === start) firstBookmarks = bookmarks;
      body.push(bound.value);
      if (!used) {
        used = true;
        nextSequence += 1;
      }
      continue;
    }
    body.push(undefined);
    const current = record;
    const matches = program.kind === 'NEXT' || await resolveComparison(program.condition, (field) => resolveField(field, current, bookmarks, ask));
    if (program.kind === 'SKIPIF') {
      if (matches) return { next: index + 1 };
    } else if (matches) {
      index += 1;
      record = recordAt(index, nextSequence);
      used = false;
    } else {
      // The next document starts at the following record. Remaining merge
      // fields on this copy have no record, such as unused cells on a sheet.
      record = undefined;
    }
  }
  const next = Math.min(index + 1, recipients.rows.length);
  if (nextSequence === sequence && fields.some(({ program }) => !isRecordRule(program))) return { next };
  return { next, document: { first, firstBookmarks, body, sequence: nextSequence } };
}

type WordMergeResult = { file: Blob; name: string; kind: 'docx' | 'dotx' | 'zip' };
type EmailMergeResult = { kind: 'email'; messages: EmailMessage[] };

export function mergeDocuments(template: Blob, title: string, recipients: Recipients, destination: EmailDestination,
  columnMatches?: MergeMapping, requestAnswer?: RequestMergeAnswer): Promise<EmailMergeResult>;
export function mergeDocuments(template: Blob, title: string, recipients: Recipients, destination?: MergeDestination,
  columnMatches?: MergeMapping, requestAnswer?: RequestMergeAnswer): Promise<WordMergeResult>;
export async function mergeDocuments(
  template: Blob, title: string, recipients: Recipients, destination?: MergeDestination | EmailDestination,
  columnMatches?: MergeMapping, requestAnswer?: RequestMergeAnswer,
): Promise<WordMergeResult | EmailMergeResult> {
  const email = typeof destination === 'object' && destination.kind === 'email' ? destination : undefined;
  const zip = await JSZip.loadAsync(await template.arrayBuffer());
  keepPackagedMediaUncompressed(zip);
  const manifest = await readManifest(zip);
  const parts = overrides(manifest);
  const sources: StorySource[] = [];
  let wordMapping: MergeMapping = {};
  let removedRecipients = false;
  for (const part of parts) {
    const type = part.getAttribute('ContentType') ?? '';
    const path = part.getAttribute('PartName')?.replace(/^\//, '');
    if (recipientPartTypes.has(type)) {
      // The recipient selection part belongs only to the template's Word data source.
      if (path && zip.file(path)) zip.remove(path);
      part.remove();
      removedRecipients = true;
      continue;
    }
    if (!wordPartType.test(type) && type !== wordSettingsType) continue;
    const source = path && zip.file(path);
    if (!source) throw new Error('A Word document part could not be read.');
    const xml = parseXml(await source.async('string'));
    if (type === wordSettingsType) {
      wordMapping = await detachRecipientSource(zip, path, xml);
      continue;
    }
    const main = type.endsWith('.document.main+xml');
    sources.push({ path, xml, main, ...scanInstructions(xml) });
  }
  const bookmarks = new Set<string>();
  for (const { instructions } of sources) {
    for (const { raw } of instructions) {
      const bookmark = declaredBookmark(raw);
      if (bookmark) bookmarks.add(bookmark);
    }
  }
  const stories = sources.flatMap((story): Story[] => {
    const { xml, path, main } = story;
    const fields = compileFields(story, bookmarks);
    if (!main && fields.some(({ program }) => isRecordRule(program))) {
      throw new Error('Place mail merge record rules in the main document body.');
    }
    return fields.length ? [{ path, xml, fields, main }] : [];
  });
  if (removedRecipients) writeXml(zip, manifestPath, manifest);
  if (!stories.length && !email) throw new Error('Insert at least one merge field in the template.');
  const missing = new Set(stories.flatMap(({ fields }) => fields.flatMap(({ program }) => columnsFor(program)))
    .filter((name) => !recipients.columns.includes(name)));
  if (missing.size) {
    const columns = recipients.source === 'csv' ? 'CSV columns' : 'Worksheet columns';
    throw new Error(columns + ' missing for ' + [...missing].slice(0, 8).join(', ') + '.');
  }

  const main = stories.find((story) => story.main);
  const hasOtherStories = stories.some((story) => !story.main);
  const mapping = matchMergeColumns(recipients.columns, { ...wordMapping, ...columnMatches });
  const rules = new Set(main?.fields.map(({ program }) => program.kind));
  if (rules.has('NEXT') && rules.has('SKIPIF')) throw new Error('Use Next record and Skip record if in separate merge templates.');
  if (typeof destination === 'object' && !email && !main?.fields.some(({ program }) => !isRecordRule(program))) {
    throw new Error('Insert a directory merge field in the main document body.');
  }
  if (typeof destination === 'object' && destination.kind === 'directory-template') {
    await setDirectoryTemplate(zip, manifest, recipients, { ...wordMapping, ...columnMatches });
    setWordFormat(zip, manifest, 'dotx');
    return { kind: 'dotx', name: archiveName(documentName(title).slice(0, 120) + ' - directory', '.dotx'),
      file: await writeWordPackage(zip, 'dotx') };
  }

  const lastAnswers = new Map<PromptField, string>();
  const ask: Ask = async (field, record) => {
    const last = lastAnswers.get(field);
    if (field.once && last !== undefined) return last;
    if (!requestAnswer) throw new Error('This template needs an answer to a mail merge prompt.');
    const named = (['FirstName', 'LastName'] as const).map((key) => recipientText(record.values.get(record.mapping[key] ?? '') ?? '').trim())
      .filter(Boolean).join(' ');
    const answer = await requestAnswer({ prompt: field.prompt, once: field.once, defaultText: field.defaultText ?? last ?? '',
      recipientNumber: record.number, recipientLabel: named });
    if (invalidXmlText.test(answer)) throw new Error('The answer contains characters that Word cannot store.');
    lastAnswers.set(field, answer);
    return answer;
  };

  async function build(plan: MergeDocumentPlan) {
    // Each recipient's Word package owns its document XML, barcode images and relationships.
    const output = new JSZip();
    Object.assign(output.files, zip.files);
    const outputTypes = manifest.cloneNode(true) as Document;
    const barcodes = barcodeImages(output, outputTypes, drawingIdAllocator(sources.map(({ xml }) => xml)));
    // Evaluate body prompts before any headers or footers that refer to the answers.
    const body = main ? await mergeStory(main, plan, ask, barcodes.draw) : sources.find((story) => story.main)?.xml;
    if (email && !email.attachDocument) return { body };
    if (main && body) writeXml(output, main.path, body);
    for (const story of stories) {
      if (story !== main) writeXml(output, story.path, await mergeStory(story, plan, ask, barcodes.draw));
    }
    barcodes.finish();
    writeXml(output, manifestPath, outputTypes);
    const bytes = await output.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    return { bytes, body };
  }
  const nameForRow = (index: number) => archiveName(documentName(title).slice(0, 120) + ' - ' + (index + 1), '.docx');
  if (typeof destination === 'object' && destination.kind === 'directory') {
    const { first, last } = destination;
    if (!Number.isInteger(first) || !Number.isInteger(last) || first < 1 || first > last || last > recipients.rows.length) {
      throw new Error('Choose a directory range within the filtered and sorted recipients.');
    }
    const story = main!;
    const sourceParts = sources.map(({ xml }) => xml);
    const nextDrawingId = drawingIdAllocator(sourceParts);
    const barcodes = barcodeImages(zip, manifest, nextDrawingId);
    const combined = directoryBody(story.xml, sourceParts, nextDrawingId, remapDirectoryFields);
    const selection = { ...recipients, rows: recipients.rows.slice(0, last) };
    let firstPlan: MergeDocumentPlan | undefined;
    let sequence = 1;
    for (let index = first - 1; index < last;) {
      const plan = await planDocument(selection, mapping, index, sequence, story, hasOtherStories, ask);
      index = plan.next;
      if (!plan.document) continue;
      firstPlan ??= plan.document;
      sequence = plan.document.sequence;
      combined.append(await mergeStory(story, plan.document, ask, barcodes.draw));
    }
    if (!firstPlan) throw new Error('The template’s record rules produce no entries for this directory range.');
    writeXml(zip, story.path, combined.xml);
    for (const other of stories) if (other !== story) writeXml(zip, other.path, await mergeStory(other, firstPlan, ask, barcodes.draw));
    barcodes.finish();
    writeXml(zip, manifestPath, manifest);
    return { kind: 'docx', name: archiveName(documentName(title).slice(0, 120) + ' - directory', '.docx'),
      file: await writeWordPackage(zip, 'docx') };
  }
  if (typeof destination === 'number') {
    if (!recipients.rows[destination]) throw new Error('Choose a recipient from the preview.');
    const { document } = await planDocument(recipients, mapping, destination, 1, main, hasOtherStories, ask);
    if (!document) throw new Error('The template’s record rules produce no document for the selected recipient.');
    return { kind: 'docx', name: nameForRow(destination), file: new Blob([(await build(document)).bytes!], { type: DOCX }) };
  }
  const batchLimit = 'A batch can contain up to 500 documents. Filter the list or split the recipient source.';
  if (recipients.rows.length > 500 && !main?.fields.some(({ program }) => isRecordRule(program))) throw new Error(batchLimit);
  if (email && (rules.has('NEXT') || rules.has('NEXTIF'))) {
    throw new Error('Email merge keeps each message within one recipient record. Remove Next record rules from this template.');
  }
  const headers = email && emailHeaders(email, recipients.columns);
  const archive = email ? undefined : new JSZip();
  const messages: EmailMessage[] = [];
  let total = 0;
  let count = 0;
  let sequence = 1;
  for (let index = 0; index < recipients.rows.length;) {
    const start = index;
    const plan = await planDocument(recipients, mapping, start, sequence, main, hasOtherStories, ask);
    index = plan.next;
    if (!plan.document) continue;
    if (++count > 500) throw new Error(batchLimit);
    sequence = plan.document.sequence;
    const header = headers && headers(recipients.rows[start], start);
    const { bytes, body } = await build(plan.document);
    if (email && header) {
      if (!body) throw new Error('The Word template has no email message body.');
      const message = emailMessage(body, header, email, bytes ? { name: nameForRow(start), bytes } : undefined);
      messages.push(message);
      total += 3 * (message.text.length + (message.html?.length ?? 0));
    } else {
      archive!.file(nameForRow(start), bytes!);
    }
    total += bytes?.byteLength ?? 0;
    if (total > maxBatchSize) throw new Error('This batch exceeds 200 MB. Filter the list or split the recipient source.');
  }
  if (!count) throw new Error('The template’s record rules produce no documents for these recipients.');
  if (email) return { kind: 'email', messages };
  const file = await archive!.generateAsync({ type: 'blob', mimeType: 'application/zip' });
  return { kind: 'zip', name: archiveName(documentName(title).slice(0, 120) + ' - merged', '.zip'), file };
}
