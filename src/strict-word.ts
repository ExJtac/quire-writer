import type JSZip from 'jszip';
import { relationshipNamespace, overrides, readRelationships, writeXml } from './package-xml';

const strict = 'http://purl.oclc.org/ooxml/';
const schemas = 'http://schemas.openxmlformats.org/';
const word = schemas + 'wordprocessingml/2006/main';
const office = schemas + 'officeDocument/2006/';
const xmlns = 'http://www.w3.org/2000/xmlns/';
const strictRelationshipType = strict + 'officeDocument/relationships/';
export const strictOfficeDocument = strictRelationshipType + 'officeDocument';

const namespaceMappings: ReadonlyArray<readonly [string, readonly [string, string]]> = [
  ['wordprocessingml/main', [word, 'w']],
  ['officeDocument/relationships', [office + 'relationships', 'r']],
  ['officeDocument/math', [office + 'math', 'm']],
  ['officeDocument/sharedTypes', [office + 'sharedTypes', 's']],
  ['officeDocument/customXml', [office + 'customXml', 'ds']],
  ['officeDocument/extendedProperties', [office + 'extended-properties', 'ep']],
  ['officeDocument/customProperties', [office + 'custom-properties', 'cp']],
  ['officeDocument/docPropsVTypes', [office + 'docPropsVTypes', 'vt']],
  ...Object.entries({ main: 'a', chart: 'c', chartDrawing: 'cdr', diagram: 'dgm', picture: 'pic',
    wordprocessingDrawing: 'wp', lockedCanvas: 'lc', spreadsheetDrawing: 'xdr' }).map(([name, prefix]) =>
    ['drawingml/' + name, [schemas + 'drawingml/2006/' + name, prefix]] as const),
];
const mappings = new Map(namespaceMappings.map(([suffix, mapping]) => [strict + suffix, mapping]));

const twips = { pt: 20, pc: 240, pi: 240, in: 1440, mm: 1440 / 25.4, cm: 1440 / 2.54 } as const;
const pageMeasures = new Set(['pgSz', 'pgMar', 'cols', 'col', 'docGrid', 'defaultTabStop', 'tab', 'ind', 'spacing', 'gridCol']);
const tableWidths = new Set(['tblW', 'tcW', 'tblInd', 'tblCellSpacing']);
const tableMargins = new Set(['tblCellMar', 'tcMar']);

function wordMeasure(element: Element, attribute: Attr): string {
  const value = attribute.value;
  if (attribute.namespaceURI !== strict + 'wordprocessingml/main') return value;
  const name = element.localName;
  const type = element.getAttributeNS(attribute.namespaceURI, 'type');
  const margin = element.parentElement && tableMargins.has(element.parentElement.localName);
  const width = attribute.localName === 'w' && (margin || tableWidths.has(name));
  if (width && type === 'pct' && /^-?\d+(?:\.\d+)?%$/.test(value)) {
    return String(Math.round(parseFloat(value) * 50));
  }
  const measure = /^(-?(?:\d+(?:\.\d+)?|\.\d+))(pt|pc|pi|in|mm|cm)$/.exec(value);
  if (!measure) return value;
  const halfPoints = ['sz', 'szCs', 'position'].includes(name) && attribute.localName === 'val';
  const inTwips = width || pageMeasures.has(name) ||
    (name === 'trHeight' && attribute.localName === 'val');
  if (!inTwips && !halfPoints) return value;
  const amount = Number(measure[1]) * twips[measure[2] as keyof typeof twips];
  if (!Number.isSafeInteger(Math.round(amount))) throw new Error('A Strict Word measurement exceeds the supported range.');
  return String(Math.round(amount / (halfPoints ? 10 : 1)));
}

function normalizePart(source: string, path: string): Document {
  const parsed = new DOMParser().parseFromString(source, 'application/xml');
  if (parsed.getElementsByTagNameNS('*', 'parsererror').length || parsed.doctype) {
    throw new Error('The Strict Word package contains an invalid XML part: ' + path);
  }
  const result = document.implementation.createDocument(null, null);
  function copy(node: Node, parent: Node) {
    if (!(node instanceof Element)) {
      parent.appendChild(result.importNode(node, false));
      return;
    }
    const mapping = mappings.get(node.namespaceURI ?? '');
    const element = result.createElementNS(mapping?.[0] ?? node.namespaceURI, mapping ? mapping[1] + ':' + node.localName : node.nodeName);
    for (const attr of node.attributes) {
      const mapped = mappings.get(attr.namespaceURI ?? '');
      const value = attr.namespaceURI === xmlns ? mappings.get(attr.value)?.[0] ?? attr.value
        : mapping?.[0] === word ? wordMeasure(node, attr) : attr.value;
      element.setAttributeNS(mapped?.[0] ?? attr.namespaceURI, mapped ? mapped[1] + ':' + attr.localName : attr.name, value);
    }
    parent.appendChild(element);
    for (const child of node.childNodes) copy(child, element);
  }
  for (const node of parsed.childNodes) copy(node, result);
  return result;
}

function convertRelationships(relationships: Document): boolean {
  let changed = false;
  for (const edge of relationships.getElementsByTagNameNS(relationshipNamespace, 'Relationship')) {
    const type = edge.getAttribute('Type');
    if (!type?.startsWith(strictRelationshipType)) continue;
    edge.setAttribute('Type', office + 'relationships/' + type.slice(strictRelationshipType.length));
    changed = true;
  }
  return changed;
}

export async function normalizeStrictWord(zip: JSZip, manifest: Document, root: Document): Promise<void> {
  convertRelationships(root);
  writeXml(zip, '_rels/.rels', root);
  for (const part of zip.file(/(?:^|\/)_rels\/[^/]+\.rels$/)) {
    if (part.name === '_rels/.rels') continue;
    const owner = part.name.replace(/_rels\/([^/]+)\.rels$/, '$1');
    const relationships = await readRelationships(zip, owner);
    if (convertRelationships(relationships)) writeXml(zip, part.name, relationships);
  }
  for (const entry of overrides(manifest)) {
    const path = entry.getAttribute('PartName')?.slice(1);
    const type = entry.getAttribute('ContentType') ?? '';
    if (!path || !/^application\/vnd\.(?:openxmlformats-officedocument|ms-word)\..+\+xml$/.test(type)) continue;
    const source = await zip.file(path)?.async('string');
    if (source?.includes(strict)) writeXml(zip, path, normalizePart(source, path));
  }
}
