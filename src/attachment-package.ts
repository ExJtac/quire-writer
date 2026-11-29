import JSZip from 'jszip';
import {
  attachmentDigest, attachmentMime, attachmentName, checkAttachmentLimits, maxAttachments,
  type Attachment, type AttachmentPayload,
} from './attachments';
import { validAttachmentDigest, validAttachmentId } from './attachment-contract';
import {
  addRelationship, documentPath, manifestPath, overrides, parsePart, readManifest, readRelationships,
  relationshipNamespace, relationshipPath, setContentType, targetPath, writeXml,
} from './package-xml';

const namespace = 'urn:quire:word-attachments:1';
const indexPath = 'customXml/quire-attachments.xml';
const payloadDirectory = 'customXml/quire-media/';
const indexRelationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml';
const payloadRelationship = 'https://quire.invalid/relationships/attachment';
const maxIndexSize = 64 * 1024;
const payloadEntry = /^customXml\/quire-media\/[0-9a-f-]{36}\.bin$/;

function pathOf({ id }: Attachment): string {
  return payloadDirectory + id + '.bin';
}

export function keepPackagedMediaUncompressed(zip: JSZip): void {
  for (const entry of zip.file(payloadEntry)) entry.options.compression = 'STORE';
}

// JSZip documents internalStream on ZipObject, but does not declare it in its TypeScript definitions.
function readPart(entry: JSZip.JSZipObject, limit: number): Promise<ArrayBuffer> {
  const source = entry as JSZip.JSZipObject & {
    internalStream: (type: 'uint8array') => JSZip.JSZipStreamHelper<Uint8Array>;
  };
  const bytes = new Uint8Array(limit);
  return new Promise((resolve, reject) => {
    let offset = 0;
    const stream = source.internalStream('uint8array');
    stream.on('data', (chunk) => {
      if (offset + chunk.byteLength > bytes.byteLength) {
        stream.pause();
        reject(new Error('An attachment is larger than the size declared in the Word package.'));
      } else {
        bytes.set(chunk, offset);
        offset += chunk.byteLength;
      }
    });
    stream.on('error', reject);
    stream.on('end', () => resolve(offset === bytes.byteLength ? bytes.buffer : bytes.buffer.slice(0, offset)));
    stream.resume();
  });
}

function attachmentIndex(xml: Document): Attachment[] {
  const elements = [...xml.documentElement.children];
  if (!elements.length || elements.length > maxAttachments) throw new Error('Invalid attachment count in the Word package.');
  const ids = new Set<string>();
  const attachments = elements.map((element): Attachment => {
    const id = element.getAttribute('id') ?? '';
    const digest = element.getAttribute('sha256') ?? '';
    const size = element.getAttribute('size') ?? '';
    if (element.namespaceURI !== namespace || element.localName !== 'file' ||
        !validAttachmentId(id) || ids.has(id) || !validAttachmentDigest(digest) || !/^(0|[1-9][0-9]*)$/.test(size)) {
      throw new Error('Invalid attachment metadata in the Word package.');
    }
    ids.add(id);
    return {
      id, digest, size: Number(size),
      name: attachmentName(element.getAttribute('name') ?? ''),
      mime: attachmentMime(element.getAttribute('mime') ?? ''),
    };
  });
  checkAttachmentLimits(attachments);
  return attachments;
}

export async function takePackageAttachments(zip: JSZip): Promise<AttachmentPayload[]> {
  const indexEntry = zip.file(indexPath);
  if (!indexEntry) return [];
  const xml = parsePart(new TextDecoder('utf-8', { fatal: true }).decode(await readPart(indexEntry, maxIndexSize)), namespace, 'attachments');
  const attachments = attachmentIndex(xml);
  const mainRelationships = await readRelationships(zip, documentPath);
  const mainLinks = [...mainRelationships.getElementsByTagNameNS(relationshipNamespace, 'Relationship')].filter((link) =>
    link.getAttribute('Type') === indexRelationship && link.getAttribute('TargetMode') !== 'External' &&
    targetPath(link, documentPath) === indexPath);
  if (mainLinks.length !== 1) throw new Error('The Word package is missing its attachment index relationship.');
  const indexRelationships = await readRelationships(zip, indexPath);
  const linked = [...indexRelationships.getElementsByTagNameNS(relationshipNamespace, 'Relationship')];
  const targets = new Set(linked.map((link) => {
    if (link.getAttribute('Type') !== payloadRelationship) throw new Error('Invalid attachment relationship.');
    return targetPath(link, indexPath);
  }));
  if (targets.size !== linked.length || targets.size !== attachments.length) throw new Error('Invalid attachment relationships.');

  const payloads: AttachmentPayload[] = [];
  const paths = new Set([indexPath]);
  for (const attachment of attachments) {
    const path = pathOf(attachment);
    const entry = targets.has(path) ? zip.file(path) : null;
    if (!entry) throw new Error('The Word package is missing “' + attachment.name + '”.');
    const bytes = await readPart(entry, attachment.size);
    if (bytes.byteLength !== attachment.size || await attachmentDigest(bytes) !== attachment.digest) {
      throw new Error('The Word package contains a damaged attachment “' + attachment.name + '”.');
    }
    payloads.push({ attachment, bytes });
    paths.add(path);
  }

  const manifest = await readManifest(zip);
  for (const part of overrides(manifest)) {
    if (paths.has(part.getAttribute('PartName')?.slice(1) ?? '')) part.remove();
  }
  for (const path of paths) zip.remove(path);
  zip.remove(relationshipPath(indexPath));
  mainLinks[0].remove();
  writeXml(zip, manifestPath, manifest);
  writeXml(zip, relationshipPath(documentPath), mainRelationships);
  return payloads;
}

export async function packageAttachments(
  file: Blob, attachments: readonly Attachment[], readBytes: (attachment: Attachment) => Promise<ArrayBuffer>,
): Promise<Blob> {
  if (!attachments.length) return file;
  checkAttachmentLimits(attachments);
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  if (zip.file(indexPath) || attachments.some((attachment) => zip.file(pathOf(attachment)))) {
    throw new Error('The Word package already contains Quire attachment parts.');
  }

  const xml = document.implementation.createDocument(namespace, 'q:attachments');
  const manifest = await readManifest(zip);
  const mainRelationships = await readRelationships(zip, documentPath);
  const indexRelationships = await readRelationships(zip, indexPath);
  for (const attachment of attachments) {
    const path = pathOf(attachment);
    const bytes = await readBytes(attachment);
    if (bytes.byteLength !== attachment.size) throw new Error('Stored attachment “' + attachment.name + '” is damaged.');
    const element = xml.createElementNS(namespace, 'q:file');
    element.setAttribute('id', attachment.id);
    element.setAttribute('name', attachment.name);
    element.setAttribute('mime', attachment.mime);
    element.setAttribute('size', String(attachment.size));
    element.setAttribute('sha256', attachment.digest);
    xml.documentElement.append(element);
    zip.file(path, bytes, { compression: 'STORE' });
    setContentType(manifest, path, 'application/octet-stream');
    addRelationship(indexRelationships, payloadRelationship, path.slice('customXml/'.length));
  }
  setContentType(manifest, indexPath, 'application/xml');
  addRelationship(mainRelationships, indexRelationship, '../' + indexPath);
  writeXml(zip, indexPath, xml);
  writeXml(zip, relationshipPath(indexPath), indexRelationships);
  writeXml(zip, manifestPath, manifest);
  writeXml(zip, relationshipPath(documentPath), mainRelationships);
  return zip.generateAsync({ type: 'blob', mimeType: file.type, compression: 'DEFLATE' });
}
