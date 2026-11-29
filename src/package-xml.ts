import type JSZip from 'jszip';

export const contentNamespace = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const relationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const manifestPath = '[Content_Types].xml';
export const documentPath = 'word/document.xml';

export function parsePart(source: string, namespace: string, name: string): Document {
  const xml = new DOMParser().parseFromString(source, 'application/xml');
  if (xml.documentElement.namespaceURI !== namespace || xml.documentElement.localName !== name) {
    throw new Error('The Word package has an invalid ' + name + ' part.');
  }
  return xml;
}

export function relationshipPath(part: string): string {
  const separator = part.lastIndexOf('/');
  return part.slice(0, separator + 1) + '_rels/' + part.slice(separator + 1) + '.rels';
}

export function targetPath(relationship: Element, owner: string): string {
  const target = relationship.getAttribute('Target');
  if (!target || relationship.getAttribute('TargetMode') === 'External') throw new Error('Expected an internal Word package relationship.');
  const part = new URL(target, 'https://quire.invalid/' + owner);
  if (part.origin !== 'https://quire.invalid' || part.search || part.hash) throw new Error('Invalid Word package relationship.');
  return decodeURIComponent(part.pathname.slice(1));
}

export function overrides(manifest: Document): Element[] {
  return [...manifest.getElementsByTagNameNS(contentNamespace, 'Override')];
}

export function setContentType(manifest: Document, path: string, type: string): void {
  const existing = overrides(manifest).find((element) => element.getAttribute('PartName') === '/' + path);
  const part = existing ?? manifest.createElementNS(contentNamespace, 'Override');
  part.setAttribute('PartName', '/' + path);
  part.setAttribute('ContentType', type);
  if (!existing) manifest.documentElement.append(part);
}

export function ensureDefaultContentType(manifest: Document, extension: string, type: string): boolean {
  const defaults = manifest.getElementsByTagNameNS(contentNamespace, 'Default');
  const existing = [...defaults].find((element) => element.getAttribute('Extension')?.toLowerCase() === extension);
  if (existing) return existing.getAttribute('ContentType') === type;
  const entry = manifest.createElementNS(contentNamespace, 'Default');
  entry.setAttribute('Extension', extension);
  entry.setAttribute('ContentType', type);
  manifest.documentElement.insertBefore(entry, manifest.getElementsByTagNameNS(contentNamespace, 'Override')[0] ?? null);
  return true;
}

export function writeXml(zip: JSZip, path: string, xml: Document): void {
  zip.file(path, new XMLSerializer().serializeToString(xml));
}

export async function readManifest(zip: JSZip): Promise<Document> {
  return parsePart(await zip.file(manifestPath)?.async('string') ?? '', contentNamespace, 'Types');
}

export async function readRelationships(zip: JSZip, owner: string): Promise<Document> {
  return parsePart(
    await zip.file(relationshipPath(owner))?.async('string') ?? '<Relationships xmlns="' + relationshipNamespace + '"/>',
    relationshipNamespace, 'Relationships',
  );
}

export function appendRelationships(parts: Document) {
  const used = new Set([...parts.documentElement.children].map((part) => part.getAttribute('Id')));
  let index = 1;
  return (type: string, target: string): string => {
    while (used.has('rId' + index)) index += 1;
    const id = 'rId' + index++;
    const edge = parts.createElementNS(relationshipNamespace, 'Relationship');
    edge.setAttribute('Id', id);
    edge.setAttribute('Type', type);
    edge.setAttribute('Target', target);
    parts.documentElement.append(edge);
    return id;
  };
}

export function addRelationship(parts: Document, type: string, target: string): void {
  appendRelationships(parts)(type, target);
}
