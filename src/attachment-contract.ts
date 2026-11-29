const mebibyte = 1024 * 1024;

export const maxAttachmentSize = 64 * mebibyte;
export const maxAttachmentTotal = 128 * mebibyte;
export const maxAttachments = 32;
export const maxAttachmentMetadata = 64 * 1024;
export const attachmentRoute = '/__quire/attachments/v1/';
export const attachmentsChanged = 'quire:attachments:changed';

export type Attachment = {
  id: string;
  name: string;
  mime: string;
  size: number;
  digest: string;
};

export type AttachmentManifest = { revision: number; files: Attachment[] };

export function validAttachmentId(value: unknown): value is string {
  return typeof value === 'string' && /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(value);
}

export function validAttachmentDigest(value: unknown): value is string {
  return typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);
}

export function attachmentMime(value: string): string {
  return /^[a-z0-9][a-z0-9.+-]{0,63}\/[a-z0-9][a-z0-9.+-]{0,63}$/i.test(value)
    ? value.toLowerCase() : 'application/octet-stream';
}

export function attachmentName(value: string): string {
  const name = value.trim().replace(/[<>:"/\\|?*\u0000-\u001f\u007f\uD800-\uDFFF\uFFFE\uFFFF]/gu, '_');
  const reserved = /^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])\s*(?:\.|$)/i.test(name);
  const portable = reserved ? '_' + name : name;
  const clean = portable.slice(0, 180).replace(/[.\s\uD800-\uDBFF]+$/u, '');
  return clean || 'Attachment';
}

export function checkAttachmentLimits(files: readonly { size: number }[]): void {
  if (files.length > maxAttachments) throw new Error('A document can hold up to 32 attachments.');
  if (files.some(({ size }) => !Number.isSafeInteger(size) || size < 0 || size > maxAttachmentSize)) {
    throw new Error('Choose files of 64 MB or less.');
  }
  if (files.reduce((total, { size }) => total + size, 0) > maxAttachmentTotal) {
    throw new Error('Attachments can total up to 128 MB per document.');
  }
}

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('Invalid shared attachment metadata.');
  return value as Record<string, unknown>;
}

export function parseAttachmentList(value: unknown): Attachment[] {
  if (!Array.isArray(value) || value.length > maxAttachments) throw new Error('Invalid shared attachment list.');
  const ids = new Set<string>();
  const files = value.map((item): Attachment => {
    const { id, name, mime, size, digest } = record(item);
    if (!validAttachmentId(id) || ids.has(id) || !validAttachmentDigest(digest) || typeof size !== 'number' ||
        typeof name !== 'string' || name !== attachmentName(name) || typeof mime !== 'string' || mime !== attachmentMime(mime)) {
      throw new Error('Invalid shared attachment metadata.');
    }
    ids.add(id);
    return { id, name, mime, size, digest };
  });
  checkAttachmentLimits(files);
  return files;
}

export function parseAttachmentManifest(value: unknown): AttachmentManifest {
  const { revision, files } = record(value);
  if (typeof revision !== 'number' || !Number.isSafeInteger(revision) || revision < 0) {
    throw new Error('Invalid shared attachment revision.');
  }
  return { revision, files: parseAttachmentList(files) };
}
