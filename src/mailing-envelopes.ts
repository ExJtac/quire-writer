import { archiveName, saveWordTemplate, wordDocumentFromBody } from './docx';
import { prepareMailingContent, wordLiteralRun, type MailingContents } from './mailing-content';
import { wordMergeMappings, type MergeMapping } from './merge-mapping';
import { invalidXmlText, type Recipients } from './recipient-data';

export const envelopeStocks = {
  number10: { name: 'US #10', width: 241.3, height: 104.775, code: 20, deliveryLeft: 106, deliveryTop: 38 },
  monarch: { name: 'US Monarch', width: 190.5, height: 98.425, code: 37, deliveryLeft: 77, deliveryTop: 36 },
  dl: { name: 'DL', width: 220, height: 110, code: 27, deliveryLeft: 90, deliveryTop: 44 },
  c5: { name: 'C5', width: 229, height: 162, code: 28, deliveryLeft: 92, deliveryTop: 84 },
  c6: { name: 'C6', width: 162, height: 114, code: 31, deliveryLeft: 65, deliveryTop: 51 },
} as const;
export const envelopeFonts = ['Arial', 'Calibri', 'Georgia', 'Times New Roman', 'Courier New'] as const;
export type EnvelopeStock = keyof typeof envelopeStocks;
export type EnvelopeFont = typeof envelopeFonts[number];
export type AddressBox = { left: number; top: number; width: number; height: number; font: EnvelopeFont; size: number };
export type EnvelopeLayout = { width: number; height: number; sender: AddressBox; delivery: AddressBox };
export type EnvelopeContents = { sender: string; delivery: { kind: 'manual'; text: string } | MailingContents };
export type EnvelopeSource = { data?: Recipients; row: number; mapping: MergeMapping };
export type EnvelopeOutput = 'selected' | 'batch' | 'template';
type MeasuredBox = AddressBox & { right: number; bottom: number; lineHeight: number };
type MeasuredEnvelope = { width: number; height: number; sender?: MeasuredBox; delivery: MeasuredBox; paperCode?: number };

const twips = (mm: number) => Math.round(mm * 1440 / 25.4);
const endLine = 1;
export const maxEnvelopeBatch = 500;
const maxEnvelopeXml = 16 * 1024 * 1024;
const spacing = (line: number) => `<w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="exact"/>`;
const emptyParagraph = `<w:p><w:pPr>${spacing(endLine)}</w:pPr></w:p>`;

export function envelopeLayout(stock: EnvelopeStock): EnvelopeLayout {
  const { width, height, deliveryLeft, deliveryTop } = envelopeStocks[stock];
  return {
    width, height,
    sender: { left: 12.7, top: 12.7, width: Math.min(92, width - 29), height: Math.min(32, deliveryTop - 14.7), font: 'Arial', size: 9 },
    delivery: { left: deliveryLeft, top: deliveryTop, width: width - deliveryLeft - 16, height: height - deliveryTop - 16, font: 'Arial', size: 11 },
  };
}

function measure(layout: EnvelopeLayout, useSender: boolean): MeasuredEnvelope {
  if (![layout.width, layout.height].every((value) => Number.isFinite(value) && value >= 25.4 && value <= 558.8)) {
    throw new Error('Enter an envelope width and height from 25.4 to 558.8 mm.');
  }
  const width = twips(layout.width);
  const height = twips(layout.height);
  const box = (input: AddressBox, name: string): MeasuredBox => {
    if (![input.left, input.top, input.width, input.height].every((value) => Number.isFinite(value) && value >= 0 && value <= 558.8)) {
      throw new Error('Enter valid measurements for the ' + name + ' address.');
    }
    if (!envelopeFonts.includes(input.font) || !Number.isInteger(input.size * 2) || input.size < 6 || input.size > 24) {
      throw new Error('Choose a supported font and a size from 6 to 24 pt in half-point steps.');
    }
    const left = twips(input.left);
    const top = twips(input.top);
    const w = twips(input.width);
    const h = twips(input.height);
    const right = left + w;
    const bottom = top + h;
    const lineHeight = Math.round(input.size * 24);
    if (w < 20 || h < lineHeight || right > width || bottom + 2 * endLine > height) {
      throw new Error('The ' + name + ' address box needs room for a line of text and must fit on the envelope.');
    }
    return { left, top, width: w, height: h, right, bottom, lineHeight, size: input.size, font: input.font };
  };
  const sender = useSender ? box(layout.sender, 'return') : undefined;
  const delivery = box(layout.delivery, 'delivery');
  if (sender && sender.left < delivery.right && sender.right > delivery.left &&
      sender.top < delivery.bottom && sender.bottom > delivery.top) {
    throw new Error('Move or resize the address boxes so they do not overlap.');
  }
  const stock = Object.values(envelopeStocks).find((item) => twips(item.width) === width && twips(item.height) === height);
  return { width, height, sender, delivery, paperCode: stock?.code };
}

function wrapAddress(text: string, box: MeasuredBox, label: string, canvas: CanvasRenderingContext2D): string {
  if (invalidXmlText.test(text)) throw new Error(label + ' contains characters that Word cannot store.');
  canvas.font = `${box.size}pt "${box.font}", sans-serif`;
  // Reserve horizontal space for font substitution by another Word reader.
  const available = box.width / 15 * 0.96;
  const lines: string[] = [];
  for (const original of text.trim().split(/\r\n|\n|\r/)) {
    let line = '';
    for (const word of original.trim().split(/\s+/u)) {
      if (canvas.measureText(word).width > available) {
        throw new Error(label + ' contains text wider than its box. Increase the width or add a line break.');
      }
      const next = line ? line + ' ' + word : word;
      if (canvas.measureText(next).width > available) {
        lines.push(line);
        line = word;
      } else line = next;
    }
    lines.push(line);
    if (lines.length * box.lineHeight > box.height) {
      throw new Error(label + ' needs more height or a smaller font.');
    }
  }
  return lines.join('\n');
}

function addressCanvas(): CanvasRenderingContext2D {
  const canvas = document.createElement('canvas').getContext('2d');
  if (!canvas) throw new Error('Address measurements are unavailable in this browser.');
  return canvas;
}

export function previewEnvelope(layout: EnvelopeLayout, contents: EnvelopeContents, source: EnvelopeSource) {
  const size = measure(layout, Boolean(contents.sender.trim()));
  const canvas = addressCanvas();
  const sender = size.sender ? wrapAddress(contents.sender, size.sender, 'Return address', canvas) : '';
  const record = source.data?.rows[source.row];
  let address = '';
  if (contents.delivery.kind === 'manual') address = contents.delivery.text;
  else if (contents.delivery.kind === 'custom' || record) {
    const prepared = prepareMailingContent(contents.delivery, source.data?.columns ?? [], source.mapping, 'envelope');
    if (record) address = prepared.value(record);
  }
  // A sample that exceeds its box must not prevent saving a reusable field template.
  let delivery = address;
  let issue: string | undefined;
  try {
    delivery = wrapAddress(address, size.delivery, 'Delivery address', canvas);
  } catch (error) {
    issue = error instanceof Error ? error.message : String(error);
  }
  return { size, sender, delivery, issue };
}

function properties(box: MeasuredBox): string {
  return `<w:rPr><w:rFonts w:ascii="${box.font}" w:hAnsi="${box.font}" w:eastAsia="${box.font}" w:cs="${box.font}"/>` +
    `<w:color w:val="000000"/><w:sz w:val="${box.size * 2}"/><w:szCs w:val="${box.size * 2}"/></w:rPr>`;
}

type TableBox = { box: MeasuredBox; words: string };
function envelopeTable(boxes: TableBox[]): string {
  const x = [...new Set(boxes.flatMap(({ box }) => [box.left, box.right]))].sort((a, b) => a - b);
  const y = [...new Set(boxes.flatMap(({ box }) => [box.top, box.bottom]))].sort((a, b) => a - b);
  const grid = x.slice(1).map((right, index) => `<w:gridCol w:w="${right - x[index]}"/>`).join('');
  const tableWidth = x.at(-1)! - x[0];
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  const borders = sides.map((side) => `<w:${side} w:val="nil"/>`).join('');
  const margins = sides.slice(0, 4).map((side) => `<w:${side} w:w="0" w:type="dxa"/>`).join('');
  const rows = y.slice(0, -1).map((top, row) => {
    const cells = [];
    for (let index = 0; index < x.length - 1;) {
      const placed = boxes.find(({ box }) => box.left === x[index] && box.top <= top && box.bottom > top);
      const end = placed ? x.indexOf(placed.box.right) : index + 1;
      const first = placed?.box.top === top;
      const width = x[end] - x[index];
      const span = end - index > 1 ? `<w:gridSpan w:val="${end - index}"/>` : '';
      const vertical = placed && (top !== placed.box.top || y[row + 1] < placed.box.bottom)
        ? first ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>' : '';
      const paragraph = placed && first
        ? `<w:p><w:pPr>${spacing(placed.box.lineHeight)}${properties(placed.box)}</w:pPr>${placed.words}</w:p>`
        : emptyParagraph;
      cells.push(`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span}${vertical}</w:tcPr>${paragraph}</w:tc>`);
      index = end;
    }
    return `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="${y[row + 1] - top}" w:hRule="exact"/></w:trPr>${cells.join('')}</w:tr>`;
  }).join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="${tableWidth}" w:type="dxa"/><w:jc w:val="left"/><w:tblInd w:w="0" w:type="dxa"/>` +
    `<w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar>${margins}</w:tblCellMar></w:tblPr>` +
    `<w:tblGrid>${grid}</w:tblGrid>${rows}</w:tbl>`;
}

export async function mailingEnvelopes(
  layout: EnvelopeLayout, contents: EnvelopeContents, source: EnvelopeSource, output: EnvelopeOutput,
): Promise<{ file: Blob; name: string; kind: 'docx' | 'dotx' }> {
  const size = measure(layout, Boolean(contents.sender.trim()));
  const canvas = addressCanvas();
  const sender = size.sender && { box: size.sender, words: wordLiteralRun(
    wrapAddress(contents.sender, size.sender, 'Return address', canvas), properties(size.sender)) };
  const deliveryProperties = properties(size.delivery);
  const personalized = contents.delivery.kind !== 'manual';
  const columns = source.data?.columns ?? [];
  const prepared = contents.delivery.kind !== 'manual' ? prepareMailingContent(contents.delivery, columns, source.mapping, 'envelope') : undefined;
  const literal = (address: string, label: string) => {
    if (!address.trim()) throw new Error(label + ' is blank. Enter an address or check the recipient fields.');
    return wordLiteralRun(wrapAddress(address, size.delivery, label, canvas), deliveryProperties);
  };
  let pages: string[];
  if (output === 'template' && prepared) {
    pages = [prepared.words(deliveryProperties)];
  } else if (contents.delivery.kind === 'manual') {
    if (output === 'batch') throw new Error('Choose a recipient source to prepare an envelope batch.');
    pages = [literal(contents.delivery.text, 'Delivery address')];
  } else {
    const rows = source.data?.rows ?? [];
    if (output === 'batch' && rows.length > maxEnvelopeBatch) {
      throw new Error('A batch can contain up to 500 envelopes. Filter the recipients or split the source.');
    }
    if (!rows.length || output === 'selected' && !rows[source.row]) throw new Error('Choose recipients to prepare envelopes.');
    const indices = output === 'batch' ? rows.map((_, index) => index) : [source.row];
    pages = indices.map((index) => literal(prepared!.value(rows[index]), 'Delivery address for recipient ' + (index + 1)));
  }

  const allBoxes = sender ? [sender.box, size.delivery] : [size.delivery];
  const left = Math.min(...allBoxes.map((box) => box.left));
  const top = Math.min(...allBoxes.map((box) => box.top));
  const right = size.width - Math.max(...allBoxes.map((box) => box.right));
  const bottom = size.height - Math.max(...allBoxes.map((box) => box.bottom)) - 2 * endLine;
  const landscape = size.width > size.height ? ' w:orient="landscape"' : '';
  const code = size.paperCode === undefined ? '' : ` w:code="${size.paperCode}"`;
  const section = `<w:sectPr><w:pgSz w:w="${size.width}" w:h="${size.height}"${landscape}${code}/>` +
    `<w:pgMar w:top="${top}" w:right="${right}" w:bottom="${bottom}" w:left="${left}" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
  const separator = `<w:p><w:pPr><w:pageBreakBefore/>${spacing(endLine)}</w:pPr></w:p>`;
  const body = pages.map((words) => envelopeTable(sender ? [sender, { box: size.delivery, words }] : [{ box: size.delivery, words }]))
    .join(separator) + emptyParagraph + section;
  if (new TextEncoder().encode(body).byteLength > maxEnvelopeXml) throw new Error('The envelope document exceeds 16 MB of page content.');

  const settings = output === 'template' && personalized
    ? '<w:mailMerge><w:mainDocumentType w:val="envelopes"/>' +
      `<w:dataType w:val="${source.data?.source === 'workbook' ? 'spreadsheet' : 'textFile'}"/>` +
      (contents.delivery.kind === 'address' ? wordMergeMappings(columns, source.mapping) : '') + '</w:mailMerge>' : undefined;
  const file = await wordDocumentFromBody(body, undefined, settings);
  const title = output === 'batch' ? 'Mailing envelopes' : 'Mailing envelope';
  if (output === 'template') return { file: await saveWordTemplate(file), kind: 'dotx', name: archiveName(title, '.dotx') };
  return { file, kind: 'docx', name: archiveName(title, '.docx') };
}
