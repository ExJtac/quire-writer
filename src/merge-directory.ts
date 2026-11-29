import { wordNamespace as word, wordSettingsType } from './docx';
import { wordMergeMappings, type MergeMapping } from './merge-mapping';
import { addRelationship, documentPath, parsePart, readRelationships, relationshipNamespace, relationshipPath, setContentType,
  targetPath, writeXml } from './package-xml';
import type { Recipients } from './recipient-data';
import type JSZip from 'jszip';

export type DirectoryDestination = { kind: 'directory'; first: number; last: number } | { kind: 'directory-template' };
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const version14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const settingsRelationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
const maxDirectoryBytes = 32 * 1024 * 1024;

function isWord(element: Element, name: string): boolean {
  return element.namespaceURI === word && element.localName === name;
}

function documentBody(xml: Document): Element {
  const body = [...xml.documentElement.children].find((element) => isWord(element, 'body'));
  if (!body) throw new Error('The directory template has no Word document body.');
  return body;
}

function tableRows(table: Element): Element[] {
  return [...table.children].filter((element) => isWord(element, 'tr'));
}

function tableHeader(row: Element): boolean {
  const properties = [...row.children].find((element) => isWord(element, 'trPr'));
  const heading = [...properties?.children ?? []].find((element) => isWord(element, 'tblHeader'));
  return Boolean(heading && !['0', 'false', 'off'].includes(heading.getAttributeNS(word, 'val') ?? ''));
}

function canJoinTable(blocks: Element[]): Element | undefined {
  const [table, ...after] = blocks;
  if (!table || !isWord(table, 'tbl') || !after.every((element) => isWord(element, 'p') && !element.children.length)) return;
  const props = [...table.children].find((element) => isWord(element, 'tblPr'));
  if ([...props?.children ?? []].some((element) => isWord(element, 'tblpPr'))) return;
  const rows = tableRows(table);
  if (!rows.length || rows.length + 2 !== table.children.length) return;
  // Don't join rows that depend on a vertical merge established in a one-time heading.
  if (rows.some(tableHeader) && table.getElementsByTagNameNS(word, 'vMerge').length) return;
  return table;
}

function identityPool() {
  const used = new Set<string>();
  let next = 0;
  return {
    reserve(value: string) { used.add(value.toUpperCase()); },
    claim(format: (id: number) => string): string {
      let value: string;
      do { value = format(++next); } while (used.has(value.toUpperCase()));
      used.add(value.toUpperCase());
      return value;
    },
  };
}

export function drawingIdAllocator(sources: Document[]): () => string {
  const drawingIds = identityPool();
  for (const source of sources) {
    for (const node of source.getElementsByTagNameNS(drawing, 'docPr')) drawingIds.reserve(node.getAttribute('id') ?? '');
  }
  return () => drawingIds.claim(String);
}

function directoryIdentities(sources: Document[], nextDrawingId: () => string) {
  const bookmarkIds = identityPool();
  const bookmarkNames = identityPool();
  const controlIds = identityPool();
  const paragraphIds = identityPool();
  const wordId = (node: Element) => node.getAttributeNS(word, 'id') ?? '';
  const name = (node: Element) => node.getAttributeNS(word, 'name') ?? '';
  const number = String;
  const hex = (value: number) => value.toString(16).padStart(8, '0').toUpperCase();
  function controlId(node: Element): boolean { return Boolean(node.parentElement && isWord(node.parentElement, 'sdtPr')); }
  for (const source of sources) {
    for (const node of source.getElementsByTagNameNS(word, 'bookmarkStart')) {
      bookmarkIds.reserve(wordId(node));
      bookmarkNames.reserve(name(node));
    }
    for (const node of source.getElementsByTagNameNS(word, 'id')) {
      if (controlId(node)) controlIds.reserve(node.getAttributeNS(word, 'val') ?? '');
    }
    for (const node of source.getElementsByTagNameNS(word, 'p')) {
      paragraphIds.reserve(node.getAttributeNS(version14, 'paraId') ?? '');
      paragraphIds.reserve(node.getAttributeNS(version14, 'textId') ?? '');
    }
  }
  return (blocks: Element[]) => {
    const nodes = blocks.flatMap((block) => [block, ...block.querySelectorAll('*')]);
    const remappedIds = new Map<string, string>();
    const remappedNames = new Map<string, string>();
    const ends = new Set(nodes.filter((node) => isWord(node, 'bookmarkEnd')).map(wordId));
    for (const node of nodes) {
      if (node.namespaceURI === drawing && node.localName === 'docPr') node.setAttribute('id', nextDrawingId());
      if (isWord(node, 'id') && controlId(node)) node.setAttributeNS(word, 'w:val', controlIds.claim(number));
      if (isWord(node, 'p')) {
        for (const key of ['paraId', 'textId']) {
          if (node.hasAttributeNS(version14, key)) node.setAttributeNS(version14, 'w14:' + key, paragraphIds.claim(hex));
        }
      }
      if (isWord(node, 'bookmarkStart')) {
        const original = wordId(node);
        if (!ends.has(original)) throw new Error('A bookmark spans the directory’s repeating and one-time content.');
        const id = bookmarkIds.claim(number);
        const assigned = bookmarkNames.claim((value) => 'QuireBookmark' + value);
        remappedIds.set(original, id);
        remappedNames.set(name(node).toUpperCase(), assigned);
        node.setAttributeNS(word, 'w:id', id);
        node.setAttributeNS(word, 'w:name', assigned);
      }
    }
    for (const node of nodes) {
      if (isWord(node, 'bookmarkEnd')) {
        const id = remappedIds.get(wordId(node));
        if (!id) throw new Error('A bookmark spans the directory’s repeating and one-time content.');
        node.setAttributeNS(word, 'w:id', id);
      }
      if (isWord(node, 'hyperlink')) {
        const anchor = remappedNames.get((node.getAttributeNS(word, 'anchor') ?? '').toUpperCase());
        if (anchor) node.setAttributeNS(word, 'w:anchor', anchor);
      }
    }
    return remappedNames;
  };
}

export function directoryBody(
  source: Document, parts: Document[], nextDrawingId: () => string, remapFields: (blocks: Element[], names: ReadonlyMap<string, string>) => void,
) {
  const result = source.cloneNode(true) as Document;
  const output = documentBody(result);
  const section = [...output.children].find((element) => isWord(element, 'sectPr')) ?? null;
  for (const child of [...output.children]) if (child !== section) child.remove();
  const renewIds = directoryIdentities(parts, nextDrawingId);
  const serializer = new XMLSerializer();
  const encoder = new TextEncoder();
  let bucket: Element | undefined;
  let count = 0;
  let bytes = 0;
  const sourceBody = documentBody(source);
  const separateStories = ['commentRangeStart', 'commentRangeEnd', 'commentReference', 'footnoteReference', 'endnoteReference'];
  const hasSeparateStories = separateStories.some((name) => sourceBody.getElementsByTagNameNS(word, name).length);
  const sectionBreaks = sourceBody.getElementsByTagNameNS(word, 'sectPr').length - Number(Boolean(section));
  return {
    xml: result,
    append(entry: Document) {
      if (count && (hasSeparateStories || sectionBreaks)) {
        throw new Error('Use a single-section directory template with the notes and comments removed from its repeating body.');
      }
      const blocks = [...documentBody(entry).children].filter((element) => !isWord(element, 'sectPr'));
      const table = canJoinTable(blocks);
      if (bucket && !table) throw new Error('The directory’s repeating table could not be joined.');
      let content = blocks;
      if (bucket && table) {
        const rows = tableRows(table);
        const firstRecord = rows.findIndex((row) => !tableHeader(row));
        content = firstRecord === -1 ? [] : rows.slice(firstRecord);
      }
      if (count) remapFields(content, renewIds(content));
      for (const element of content) {
        bytes += encoder.encode(serializer.serializeToString(element)).byteLength;
        if (bytes > maxDirectoryBytes) throw new Error('The directory body exceeds 32 MB. Choose a smaller recipient range.');
        if (bucket) bucket.append(result.adoptNode(element));
        else output.insertBefore(result.adoptNode(element), section);
      }
      if (!count) bucket = table;
      count += 1;
    },
  };
}

// The entries before mailMerge in CT_Settings. Other settings retain their order.
const beforeMerge = new Set(('writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries ' +
  'displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts ' +
  'saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader bordersDoNotSurroundFooter ' +
  'gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles ' +
  'stylePaneFormatFilter stylePaneSortMethod documentType').split(' '));

export async function setDirectoryTemplate(
  zip: JSZip, manifest: Document, recipients: Recipients, matches: MergeMapping,
): Promise<void> {
  const relations = await readRelationships(zip, documentPath);
  const link = [...relations.getElementsByTagNameNS(relationshipNamespace, 'Relationship')]
    .find((item) => item.getAttribute('Type') === settingsRelationship);
  let path: string;
  let settings: Document;
  if (link) {
    path = targetPath(link, documentPath);
    settings = parsePart(await zip.file(path)?.async('string') ?? '', word, 'settings');
  } else {
    path = 'word/quire-directory-settings.xml';
    if (zip.file(path)) throw new Error('The Word package already has a conflicting directory settings part.');
    settings = parsePart(`<w:settings xmlns:w="${word}"/>`, word, 'settings');
    setContentType(manifest, path, wordSettingsType);
    addRelationship(relations, settingsRelationship, 'quire-directory-settings.xml');
    writeXml(zip, relationshipPath(documentPath), relations);
  }
  const sourceType = recipients.source === 'csv' ? 'textFile' : 'spreadsheet';
  const merge = parsePart(`<w:mailMerge xmlns:w="${word}"><w:mainDocumentType w:val="catalog"/>` +
    `<w:dataType w:val="${sourceType}"/>${wordMergeMappings(recipients.columns, matches)}</w:mailMerge>`, word, 'mailMerge');
  const before = [...settings.documentElement.children].find((element) => element.namespaceURI !== word || !beforeMerge.has(element.localName));
  settings.documentElement.insertBefore(settings.adoptNode(merge.documentElement), before ?? null);
  writeXml(zip, path, settings);
}
