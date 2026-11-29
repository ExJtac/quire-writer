/// <reference lib="webworker" />
import JSZip from 'jszip';
import { read, set_cptable, SSF, utils, type CellObject, type Range, type WorkBook, type WorkSheet } from 'xlsx';
import * as codepages from 'xlsx/dist/cpexcel';
import { maxRecipientColumns, maxRecipientRows, recipientText, validateRecipients, type RecipientValue } from './recipient-data';
import type { WorkbookRange, WorkbookRequest, WorkbookResponse } from './recipient-workbook';

declare const self: DedicatedWorkerGlobalScope;

const maxExpandedBytes = 64 * 1024 * 1024;
const maxRecipientCharacters = 8 * 1024 * 1024;
let workbook: { data: ArrayBuffer; metadata: WorkBook } | undefined;
let selected: { index: number; sheet: WorkSheet; date1904: boolean } | undefined;

// JSZip documents internalStream, but its published declarations omit the browser stream interface.
type EntryStream = {
  on(event: 'data', listener: (chunk: Uint8Array) => void): EntryStream;
  on(event: 'error', listener: (error: Error) => void): EntryStream;
  on(event: 'end', listener: () => void): EntryStream;
  pause(): void;
  resume(): void;
};

async function checkExpandedSize(data: ArrayBuffer): Promise<void> {
  const zip = await JSZip.loadAsync(data);
  if (!zip.file('[Content_Types].xml')) throw new Error('This file is not an Excel workbook.');
  let remaining = maxExpandedBytes;
  for (const entry of zip.file(/./)) {
    await new Promise<void>((resolve, reject) => {
      const stream = (entry as JSZip.JSZipObject & { internalStream(type: 'uint8array'): EntryStream }).internalStream('uint8array');
      stream.on('data', (chunk) => {
        remaining -= chunk.byteLength;
        if (remaining >= 0) return;
        stream.pause();
        reject(new Error('Use a workbook whose expanded contents are 64 MB or less.'));
      }).on('error', reject).on('end', resolve).resume();
    });
  }
}

function parseBook(data: ArrayBuffer, sheet?: number): WorkBook {
  try {
    return read(data, { sheets: sheet ?? [], cellNF: true, cellFormula: true, cellHTML: false, sheetStubs: true });
  } catch {
    throw new Error('Choose a readable Excel workbook. Re-save encrypted or damaged files in Excel or LibreOffice.');
  }
}

async function openWorkbook(file: File): Promise<WorkbookResponse> {
  selected = undefined;
  workbook = undefined;
  const data = await file.arrayBuffer();
  const prefix = new Uint8Array(data).subarray(0, 8);
  if (/\.xls$/i.test(file.name)) {
    const compound = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((byte, index) => prefix[index] === byte);
    const biff = prefix[0] === 9 && [0, 2, 4, 8].includes(prefix[1]);
    if (!compound && !biff) throw new Error('Choose an Excel .xls workbook.');
    set_cptable(codepages);
  } else {
    if (prefix[0] !== 0x50 || prefix[1] !== 0x4b) throw new Error('Choose an Excel .xlsx, .xlsm, .xlsb, or .xls workbook.');
    await checkExpandedSize(data);
  }
  const metadata = parseBook(data);
  const sheets = metadata.SheetNames.map((name, index) => ({ name, hidden: Boolean(metadata.Workbook?.Sheets?.[index]?.Hidden) }));
  if (!sheets?.length) throw new Error('The workbook has no worksheets.');
  workbook = { data, metadata };
  return { kind: 'opened', layout: { sheets, ranges: namedRanges(metadata) } };
}

function cellRange(input: string): Range | undefined {
  const value = input.trim().toUpperCase();
  if (!value) return;
  const cell = '\\$?[A-Z]{1,3}\\$?[1-9][0-9]{0,6}';
  if (new RegExp('^' + cell + '(?::' + cell + ')?$').test(value)) {
    const range = utils.decode_range(value.replaceAll('$', ''));
    if (range.s.c <= range.e.c && range.s.r <= range.e.r && range.e.c < 16_384 && range.e.r < 1_048_576) return range;
  }
}

function namedRanges(book: WorkBook): WorkbookRange[] {
  const ranges: WorkbookRange[] = [];
  for (const { Name, Ref } of book.Workbook?.Names ?? []) {
    if (/^_xl(?:nm|fn)\./i.test(Name)) continue;
    const reference = /^('(?:[^']|'')+'|[^!]+)!([^!]+)$/.exec(Ref);
    if (!reference) continue;
    const [, sheetName, cells] = reference;
    const sheet = book.SheetNames.indexOf(sheetName.startsWith("'") ? sheetName.slice(1, -1).replaceAll("''", "'") : sheetName);
    if (sheet >= 0 && cellRange(cells)) ranges.push({ name: Name, sheet, cells });
  }
  return ranges;
}

function worksheetValue(cell: CellObject, address: string, date1904: boolean): RecipientValue | undefined {
  if (cell.t === 'e') throw new Error('Cell ' + address + ' contains an Excel error. Correct it or choose a different range.');
  if (cell.t === 'z' || cell.v === undefined) {
    if (cell.f || cell.F) throw new Error('Cell ' + address + ' needs a saved formula result. Recalculate and save the workbook.');
    return undefined;
  }
  const text = cell.w ?? (typeof cell.v === 'boolean' ? (cell.v ? 'TRUE' : 'FALSE') : String(cell.v));
  if (typeof cell.v !== 'number' || !Number.isFinite(cell.v)) return text;
  if (cell.z && SSF.is_date(cell.z)) {
    const date: { y: number; m: number; d: number } | null = SSF.parse_date_code(cell.v, { date1904 });
    if (!date || date.d < 1) return text;
    const value = [String(date.y).padStart(4, '0'), String(date.m).padStart(2, '0'), String(date.d).padStart(2, '0')].join('-');
    return { kind: 'date', text, value };
  }
  return { kind: 'number', text, value: cell.v };
}

function loadSheet(index: number): NonNullable<typeof selected> {
  const name = workbook?.metadata.SheetNames[index];
  if (!workbook || name === undefined) throw new Error('Choose a worksheet from the workbook.');
  if (selected?.index === index) return selected;
  const book = Object.hasOwn(workbook.metadata.Sheets, name) ? workbook.metadata : parseBook(workbook.data, index);
  const sheet = book.Sheets && Object.hasOwn(book.Sheets, name) ? book.Sheets[name] : undefined;
  if (!sheet || sheet['!type'] && sheet['!type'] !== 'sheet') throw new Error('Choose a worksheet that contains recipient cells.');
  const date1904 = Boolean(book.Workbook?.WBProps?.date1904);
  return selected = { index, sheet, date1904 };
}

function readSheet(index: number, input: string): WorkbookResponse {
  const range = cellRange(input);
  if (input.trim() && !range) throw new Error('Enter a valid worksheet range such as A1:F200.');
  const { sheet, date1904 } = loadSheet(index);
  const rows = new Map<number, Map<number, RecipientValue>>();
  const columns = new Set<number>();
  let characters = 0;
  for (const address of Object.keys(sheet)) {
    if (address.startsWith('!')) continue;
    const { r, c } = utils.decode_cell(address);
    if (range && (r < range.s.r || r > range.e.r || c < range.s.c || c > range.e.c)) continue;
    const value = worksheetValue(sheet[address], address, date1904);
    if (value === undefined || value === '') continue;
    characters += recipientText(value).length;
    if (characters > maxRecipientCharacters) throw new Error('The selected cells contain too much text. Choose a smaller range.');
    let row = rows.get(r);
    if (!row) rows.set(r, row = new Map());
    row.set(c, value);
    columns.add(c);
    if (rows.size > maxRecipientRows + 1 || columns.size > maxRecipientColumns) {
      throw new Error('Choose a range with up to 256 columns and 10,000 recipients.');
    }
  }
  const rowOrder = [...rows.keys()].sort((left, right) => left - right);
  if (range && rowOrder[0] !== range.s.r) throw new Error('The first row of the selected range needs column names.');
  const columnOrder = [...columns].sort((left, right) => left - right);
  const records = rowOrder.map((row) => columnOrder.map((column) => rows.get(row)?.get(column) ?? ''));
  return { kind: 'read', recipients: validateRecipients(records, 'workbook') };
}

self.addEventListener('message', async (event: MessageEvent<WorkbookRequest>) => {
  try {
    const request = event.data;
    const response = request.kind === 'open' ? await openWorkbook(request.file) : readSheet(request.sheet, request.range);
    self.postMessage(response);
  } catch (error) {
    self.postMessage({ kind: 'error', message: error instanceof Error ? error.message : 'The worksheet could not be read.' } satisfies WorkbookResponse);
  }
});
