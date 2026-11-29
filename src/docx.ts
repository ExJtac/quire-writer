import JSZip from 'jszip';
import { DOCX } from 'superdoc';
import { takePackageAttachments } from './attachment-package';
import type { AttachmentPayload } from './attachments';
import {
  contentNamespace, documentPath, manifestPath, overrides, parsePart, readManifest, readRelationships, relationshipNamespace,
  setContentType, targetPath, writeXml,
} from './package-xml';
import { normalizeStrictWord, strictOfficeDocument } from './strict-word';

export { DOCX };
export { contentNamespace, relationshipNamespace } from './package-xml';

export const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const wordMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
export const wordSettingsType = wordMime + 'settings+xml';
const macroMime = 'application/vnd.ms-word.';
export const wordFormats = {
  docx: { mime: DOCX, mainType: wordMime + 'document.main+xml' },
  dotx: { mime: wordMime + 'template', mainType: wordMime + 'template.main+xml' },
  docm: { mime: macroMime + 'document.macroEnabled.12', mainType: macroMime + 'document.macroEnabled.main+xml' },
  dotm: { mime: macroMime + 'template.macroEnabled.12', mainType: macroMime + 'template.macroEnabledTemplate.main+xml' },
} as const;
export type WordFormat = keyof typeof wordFormats;
export type MacroFormat = 'docm' | 'dotm';
export type LegacyWordFormat = 'doc' | 'dot';
export const vbaProjectRelationship = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const officeDocumentRelationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const mainType = wordFormats.docx.mainType;
const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export function documentName(value: string): string {
  return value.trim().replace(/\.docx$/i, '').trim() || 'Untitled document';
}

export function importedDocumentName(filename: string): string {
  return documentName(filename.replace(/\.(?:doc|dot)[xm]?$/i, '')).slice(0, 140);
}

export type OpenedWord = { file: Blob; payloads: AttachmentPayload[] };

export async function loadWordFile(file: File, format: string | undefined,
  importLegacy?: (bytes: ArrayBuffer, format: LegacyWordFormat) => Promise<ArrayBuffer>,
): Promise<OpenedWord> {
  if (format === 'docx' || format === 'dotx') return loadPlainWord(file, format);
  if (format !== 'doc' && format !== 'dot') throw new Error('Choose a supported Word document or template.');
  if (!importLegacy) throw new Error(`Open .${format} files in Quire Writer desktop with LibreOffice installed.`);
  if (file.size > 128 * 1024 * 1024) throw new Error(`Choose a Word 97–2003 .${format} file of 128 MB or less.`);
  const target = format === 'doc' ? 'docx' : 'dotx';
  const bytes = await importLegacy(await file.arrayBuffer(), format);
  return loadPlainWord(new Blob([bytes], { type: wordFormats[target].mime }), target);
}

export function downloadName(value: string): string {
  return archiveName(value, '.docx');
}

export function archiveName(value: string, extension: `.${WordFormat | LegacyWordFormat | 'zip'}`): string {
  const name = documentName(value).replace(/[<>:"/\\|?*\u0000-\u001F]/g, '_').replace(/[. ]+$/, '');
  return (name || 'Untitled document').slice(0, 140) + extension;
}

export async function validateWordBody(zip: JSZip, manifest: Document, format: WordFormat, allowStrict = false): Promise<boolean> {
  const mainParts = overrides(manifest).filter((part) => part.getAttribute('PartName') === '/' + documentPath);
  if (mainParts.length !== 1 || mainParts[0].getAttribute('ContentType') !== wordFormats[format].mainType) {
    throw new Error(`The package does not contain a supported ${format.toUpperCase()} main document.`);
  }
  const root = await readRelationships(zip, '');
  const links = [...root.getElementsByTagNameNS(relationshipNamespace, 'Relationship')]
    .filter((part) => part.getAttribute('Type') === officeDocumentRelationship ||
      (allowStrict && part.getAttribute('Type') === strictOfficeDocument));
  if (links.length !== 1 || targetPath(links[0], '') !== documentPath) {
    throw new Error('The Word package does not point to its main document.');
  }
  const strict = links[0].getAttribute('Type') === strictOfficeDocument;
  if (strict) await normalizeStrictWord(zip, manifest, root);
  const body = parsePart(await zip.file(documentPath)?.async('string') ?? '', wordNamespace, 'document');
  if (body.getElementsByTagNameNS(wordNamespace, 'body').length !== 1) {
    throw new Error('The main document contains invalid WordprocessingML.');
  }
  return strict;
}

async function assertPlainWordPackage(zip: JSZip, manifest: Document): Promise<void> {
  const hasVbaTypes = [...manifest.documentElement.children].some((entry) =>
    /^(?:application\/vnd\.ms-office\.vbaProject\w*|application\/vnd\.ms-word\.vbaData\+xml)$/i.test(entry.getAttribute('ContentType') ?? ''));
  const relationships = await readRelationships(zip, documentPath);
  const hasProject = [...relationships.getElementsByTagNameNS(relationshipNamespace, 'Relationship')]
    .some((part) => part.getAttribute('Type') === vbaProjectRelationship);
  if (hasVbaTypes || hasProject) throw new Error('The macro-free Word package contains VBA parts.');
}

export function setWordFormat(zip: JSZip, manifest: Document, format: WordFormat): void {
  setContentType(manifest, documentPath, wordFormats[format].mainType);
  writeXml(zip, manifestPath, manifest);
}

export function writeWordPackage(zip: JSZip, format: WordFormat): Promise<Blob> {
  return zip.generateAsync({ type: 'blob', mimeType: wordFormats[format].mime, compression: 'DEFLATE' });
}

async function loadPlainWord(file: Blob, format: 'docx' | 'dotx'): Promise<OpenedWord> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer()).catch(() => {
    throw new Error(`The file is not a readable ${format.toUpperCase()} package.`);
  });
  // Validate and remove Quire's attachment parts before mounting the editor.
  // They belong to the draft and must not go through SuperDoc autosave.
  const manifest = await readManifest(zip);
  const strict = await validateWordBody(zip, manifest, format, true);
  await assertPlainWordPackage(zip, manifest);
  if (format === 'dotx') setWordFormat(zip, manifest, 'docx');
  const payloads = await takePackageAttachments(zip);
  const editable = strict || format === 'dotx' || payloads.length
    ? await writeWordPackage(zip, 'docx')
    : file.slice(0, file.size, DOCX);
  return { file: editable, payloads };
}

export async function saveWordTemplate(file: Blob): Promise<Blob> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const manifest = await readManifest(zip);
  await validateWordBody(zip, manifest, 'docx');
  await assertPlainWordPackage(zip, manifest);
  setWordFormat(zip, manifest, 'dotx');
  return writeWordPackage(zip, 'dotx');
}

type ParagraphStyle = 'Title' | 'Subtitle' | 'Heading1' | 'Normal' | 'TemplateMeta' | 'TemplateNote';
export type DocumentBlock = readonly [ParagraphStyle, string] | { rows: readonly (readonly string[])[]; widths: readonly number[] };
export type DocumentPalette = { title: string; accent: string; tint: string; headingFont?: 'Georgia' | 'Calibri'; titleSize?: number };
const defaultPalette = { title: '242039', accent: '655695', tint: 'F0ECF9' };

export function escapeXml(text: string): string {
  return text.replace(/[&<>"']/g, (char) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;',
  })[char]!);
}

function paragraph(style: ParagraphStyle, text: string): string {
  return `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function documentBlock(block: DocumentBlock, palette: DocumentPalette): string {
  if (!('rows' in block)) return paragraph(...block);
  const widths = block.widths.map((percent) => Math.round(9880 * percent / 100));
  const grid = widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('');
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(
    (side) => `<w:${side} w:val="single" w:sz="5" w:color="D9D9D9"/>`,
  ).join('');
  const tableTint = palette.headingFont === 'Georgia' ? 'EFEEEE' : 'E8F2F8';
  const rows = block.rows.map((row, index) => `<w:tr>${index === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${row.map((value, column) =>
    `<w:tc><w:tcPr><w:tcW w:w="${widths[column]}" w:type="dxa"/>` +
    `${index === 0 ? `<w:shd w:val="clear" w:fill="${tableTint}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>` +
    `<w:p><w:pPr><w:spacing w:before="95" w:after="95"/></w:pPr><w:r>${index === 0 ? '<w:rPr><w:b/><w:color w:val="000000"/></w:rPr>' : ''}` +
    `<w:t xml:space="preserve">${escapeXml(value)}</w:t></w:r></w:p></w:tc>`,
  ).join('')}</w:tr>`).join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${borders}</w:tblBorders>` +
    '<w:tblCellMar><w:left w:w="125" w:type="dxa"/><w:right w:w="125" w:type="dxa"/></w:tblCellMar>' +
    `</w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rows}</w:tbl>`;
}

export async function wordDocumentFromBody(body: string, palette: DocumentPalette = defaultPalette, settings?: string): Promise<Blob> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `${xml}<Types xmlns="${contentNamespace}">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="${mainType}"/>
    <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
    ${settings ? `<Override PartName="/word/settings.xml" ContentType="${wordSettingsType}"/>` : ''}
  </Types>`);
  zip.file('_rels/.rels', `${xml}<Relationships xmlns="${relationshipNamespace}">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  </Relationships>`);
  zip.file('word/_rels/document.xml.rels', `${xml}<Relationships xmlns="${relationshipNamespace}">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
    ${settings ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' : ''}
  </Relationships>`);
  zip.file(documentPath, `${xml}<w:document xmlns:w="${wordNamespace}"><w:body>${body}</w:body></w:document>`);
  if (settings) zip.file('word/settings.xml', `${xml}<w:settings xmlns:w="${wordNamespace}">${settings}</w:settings>`);
  const headingFont = palette.headingFont ? `<w:rFonts w:ascii="${palette.headingFont}" w:hAnsi="${palette.headingFont}"/>` : '';
  const starter = palette === defaultPalette;
  zip.file('word/styles.xml', `${xml}<w:styles xmlns:w="${wordNamespace}">
    <w:docDefaults>
      <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="23"/><w:color w:val="2B2930"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="310" w:lineRule="auto"/></w:pPr></w:pPrDefault>
    </w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
    <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/>
      <w:pPr><w:keepNext/><w:spacing w:after="85"/></w:pPr><w:rPr>${headingFont}<w:b/><w:sz w:val="${palette.titleSize ?? 82}"/><w:color w:val="${starter ? palette.title : '000000'}"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:qFormat/>
      <w:pPr><w:keepNext/><w:spacing w:after="410"/></w:pPr><w:rPr><w:sz w:val="29"/><w:color w:val="${starter ? palette.accent : '000000'}"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
      <w:pPr><w:keepNext/><w:spacing w:before="246" w:after="85"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr>${headingFont}<w:b/><w:sz w:val="32"/><w:color w:val="${starter ? '332954' : '000000'}"/></w:rPr></w:style>
    ${starter ? '' : `<w:style w:type="paragraph" w:styleId="TemplateMeta"><w:name w:val="Template metadata"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
      <w:pPr><w:keepNext/><w:spacing w:after="160"/></w:pPr><w:rPr><w:b/><w:sz w:val="20"/><w:color w:val="${palette.accent}"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="TemplateNote"><w:name w:val="Template note"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
      <w:pPr><w:spacing w:before="130" w:after="130"/></w:pPr>
      <w:rPr><w:i/><w:sz w:val="22"/><w:color w:val="${palette.title}"/></w:rPr></w:style>`}
  </w:styles>`);
  return writeWordPackage(zip, 'docx');
}

export function styledDocument(blocks: readonly DocumentBlock[], palette: DocumentPalette = defaultPalette): Promise<Blob> {
  const body = blocks.map((block) => documentBlock(block, palette)).join('');
  const section = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1210" w:right="1180" w:bottom="1280" w:left="1180" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  return wordDocumentFromBody(body + section, palette);
}

export function starterDocument(welcome: boolean): Promise<Blob> {
  return styledDocument(welcome ? [
    ['Title', 'Welcome to Quire.'],
    ['Subtitle', 'An open-source word processor for your own files.'],
    ['Heading1', 'Make it yours'],
    ['Normal', 'Start typing here, choose File → New document for a blank page, or open File → Templates for a ready-to-edit layout.'],
    ['Heading1', 'Work with Word files'],
    ['Normal', 'Open a .docx file from your device, edit it here, then download a copy. Quire saves your working draft on this device as you write.'],
    ['Heading1', 'Review a draft'],
    ['Normal', 'Choose Suggesting to track edits or Viewing to read a document without making changes. Headings appear in the document outline as you write.'],
  ] : [['Normal', '']]);
}
