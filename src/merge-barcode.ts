import type JSZip from 'jszip';
import { wordNamespace as word } from './docx';
import { quoteFieldText, tokenizeInstruction, type RawInstruction } from './merge-condition';
import { parsePart, readRelationships, appendRelationships, ensureDefaultContentType, relationshipPath, setContentType, writeXml } from './package-xml';
import { invalidXmlText, validMergeColumn } from './recipient-data';

export const barcodeTypes = {
  QR: 'QR code', CODE128: 'Code 128', CODE39: 'Code 39', UPCA: 'UPC-A', UPCE: 'UPC-E',
  EAN13: 'EAN-13', EAN8: 'EAN-8', JAN13: 'JAN-13', JAN8: 'JAN-8', ITF14: 'ITF-14',
  CASE: 'CASE (ITF-14)', NW7: 'NW-7 (Codabar)', JPPOST: 'Japan Post',
} as const;
export type BarcodeType = keyof typeof barcodeTypes;
export const barcodeCheckDigitLengths: Partial<Record<BarcodeType, number>> = {
  UPCA: 12, UPCE: 8, EAN13: 13, EAN8: 8, JAN13: 13, JAN8: 8, ITF14: 14, CASE: 14,
};
type BarcodeOptions = {
  height?: number;
  scale?: number;
  rotation?: number;
  correction?: 'L' | 'M' | 'Q' | 'H';
  foreground?: string;
  background?: string;
  showText?: boolean;
  startStop?: boolean;
  fixCheckDigit?: boolean;
};
export type BarcodeField = { kind: 'MERGEBARCODE'; column: string; code: BarcodeType; options: BarcodeOptions; switches: string };
export type BarcodeValue = { field: BarcodeField; data: string; recipient: number };
export type BarcodeInsertion = { kind: 'MERGEBARCODE'; column: string; code: BarcodeType; showText: boolean };

export function barcodeInstruction(field: BarcodeInsertion): string {
  if (!validMergeColumn(field.column) || !Object.hasOwn(barcodeTypes, field.code)) throw new Error('Choose a barcode type and recipient column.');
  return 'MERGEBARCODE ' + quoteFieldText(field.column) + ' ' + field.code +
    (field.code === 'NW7' ? ' \\d' : '') + (field.showText ? ' \\t' : '');
}

export function parseBarcode(raw: RawInstruction): BarcodeField {
  const invalid = () => new Error('The template contains an unsupported MERGEBARCODE option.');
  const tokens = tokenizeInstruction(raw, () => undefined, invalid);
  const [keyword, column, kind, ...args] = tokens;
  const name = column?.parts.join('') ?? '';
  const type = kind?.parts.join('').toUpperCase() ?? '';
  if (keyword?.quoted || !validMergeColumn(name)) throw invalid();
  if (!Object.hasOwn(barcodeTypes, type)) throw new Error('The template contains an unknown MERGEBARCODE type.');
  const code = type as BarcodeType;
  const options: BarcodeOptions = {};
  const switches: string[] = [];
  const seen = new Set<string>();
  const boundedInteger = (value: string, min: number, max: number) => {
    const number = Number(value);
    if (!/^\d+$/.test(value) || !Number.isSafeInteger(number) || number < min || number > max) throw invalid();
    return number;
  };
  const color = (value: string) => {
    if (!/^(?:0X[0-9A-F]{1,6}|\d{1,8})$/.test(value) || Number(value) > 0xFFFFFF) throw invalid();
    return Number(value).toString(16).padStart(6, '0');
  };
  for (let index = 0; index < args.length; index += 1) {
    const token = args[index];
    const option = token.parts.join('').toLowerCase();
    if (token.quoted || seen.has(option)) throw invalid();
    seen.add(option);
    if (option === '\\t' || option === '\\d' || option === '\\x') {
      if (option === '\\t') options.showText = true;
      else if (option === '\\d' && (code === 'CODE39' || code === 'NW7')) options.startStop = true;
      else if (option === '\\x' && barcodeCheckDigitLengths[code]) options.fixCheckDigit = true;
      else throw invalid();
      switches.push(option);
      continue;
    }
    let value = args[++index]?.parts.join('').toUpperCase() ?? '';
    switch (option) {
      case '\\h': options.height = boundedInteger(value, 1, 31680); break;
      case '\\s': options.scale = boundedInteger(value, 10, 1000); break;
      case '\\r': options.rotation = boundedInteger(value, 0, 3); break;
      case '\\q': {
        if (code !== 'QR') throw invalid();
        if (/^[0-3]$/.test(value)) value = ['L', 'M', 'Q', 'H'][Number(value)];
        if (value !== 'L' && value !== 'M' && value !== 'Q' && value !== 'H') throw invalid();
        options.correction = value;
        break;
      }
      case '\\f': options.foreground = color(value); break;
      case '\\b': options.background = color(value); break;
      case '\\*': if (value !== 'MERGEFORMAT') throw invalid(); break;
      default: throw invalid();
    }
    switches.push(option + ' ' + value);
  }
  return { kind: 'MERGEBARCODE', column: name, code, options, switches: switches.length ? ' ' + switches.join(' ') : '' };
}

const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const drawingMain = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const picture = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const maxImageBytes = 32 * 1024 * 1024;

export function barcodeImages(zip: JSZip, manifest: Document, nextDrawingId: () => string) {
  const images = new Map<string, { path: string; width: number; height: number }>();
  const stories = new Map<string, { parts: Document; append: ReturnType<typeof appendRelationships>; links: Map<string, string> }>();
  let bytes = 0;
  let defaultPng: boolean | undefined;

  async function draw(owner: string, xml: Document, { field, data, recipient }: BarcodeValue): Promise<Element[]> {
    if (!data) return [];
    if (invalidXmlText.test(data) || /[\r\n\t]/.test(data) || (field.code !== 'QR' && !/^[\x20-\x7e]+$/.test(data))) {
      throw new Error(`Recipient ${recipient} has characters that ${barcodeTypes[field.code]} cannot store in “${field.column}”.`);
    }
    const id = nextDrawingId();
    const instruction = ' DISPLAYBARCODE ' + quoteFieldText(data) + ' ' + field.code + field.switches + ' ';
    let image = images.get(instruction);
    if (!image) {
      const { renderBarcode } = await import('./barcode-raster');
      const { bitmap, width, height } = await renderBarcode({ field, data, recipient });
      bytes += bitmap.size;
      if (bytes > maxImageBytes) throw new Error('The merged barcodes exceed 32 MB. Choose a smaller recipient range.');
      let path = `word/media/quire-barcode-${id}.png`;
      for (let suffix = 2; zip.file(path); suffix += 1) path = `word/media/quire-barcode-${id}-${suffix}.png`;
      zip.file(path, await bitmap.arrayBuffer());
      defaultPng ??= ensureDefaultContentType(manifest, 'png', 'image/png');
      if (!defaultPng) setContentType(manifest, path, 'image/png');
      image = { path, width, height };
      images.set(instruction, image);
    }
    let story = stories.get(owner);
    if (!story) {
      const parts = await readRelationships(zip, owner);
      story = { parts, append: appendRelationships(parts), links: new Map() };
      stories.set(owner, story);
    }
    let link = story.links.get(image.path);
    if (!link) {
      const segments = owner.split('/').slice(0, -1);
      if (segments[0] === 'word') segments.shift();
      const target = '../'.repeat(segments.length) + (owner.startsWith('word/') ? image.path.slice(5) : image.path);
      link = story.append(relationships + '/image', target);
      story.links.set(image.path, link);
    }
    const { width, height } = image;
    const name = barcodeTypes[field.code];
    const cached = parsePart(`<w:r xmlns:w="${word}" xmlns:wp="${drawing}" xmlns:a="${drawingMain}" xmlns:pic="${picture}" xmlns:r="${relationships}">
      <w:drawing><wp:inline><wp:extent cx="${width}" cy="${height}"/><wp:docPr id="${id}" name="${name} ${id}" descr="${name}"/>
      <wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic>
      <a:graphicData uri="${picture}"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>
      <pic:blipFill><a:blip r:embed="${link}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
      <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${width}" cy="${height}"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`, word, 'r');
    const run = (tag: 'fldChar' | 'instrText', value: string) => {
      const wrapper = xml.createElementNS(word, 'w:r');
      const child = xml.createElementNS(word, 'w:' + tag);
      if (tag === 'fldChar') child.setAttributeNS(word, 'w:fldCharType', value);
      else {
        child.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        child.textContent = value;
      }
      wrapper.append(child);
      return wrapper;
    };
    return [run('fldChar', 'begin'), run('instrText', instruction), run('fldChar', 'separate'),
      xml.adoptNode(cached.documentElement), run('fldChar', 'end')];
  }
  return {
    draw,
    finish() {
      for (const [owner, { parts }] of stories) writeXml(zip, relationshipPath(owner), parts);
    },
  };
}
