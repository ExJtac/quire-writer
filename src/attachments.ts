import { attachmentName, attachmentMime, checkAttachmentLimits, type Attachment } from './attachment-contract';

export { attachmentName, attachmentMime, checkAttachmentLimits, maxAttachments } from './attachment-contract';
export type { Attachment } from './attachment-contract';

export type AttachmentPayload = { attachment: Attachment; bytes: ArrayBuffer };

const mediaExtensions = new Map([
  ['mp4', 'video/mp4'], ['m4v', 'video/mp4'], ['webm', 'video/webm'], ['mov', 'video/quicktime'],
  ['ogv', 'video/ogg'], ['mp3', 'audio/mpeg'], ['m4a', 'audio/mp4'], ['wav', 'audio/wav'],
  ['ogg', 'audio/ogg'], ['opus', 'audio/ogg'], ['flac', 'audio/flac'], ['aac', 'audio/aac'],
  ['png', 'image/png'], ['jpg', 'image/jpeg'], ['jpeg', 'image/jpeg'], ['gif', 'image/gif'],
  ['webp', 'image/webp'], ['avif', 'image/avif'],
]);
const previewTypes = new Set(mediaExtensions.values());

export function attachmentPreview(attachment: Attachment): { tag: 'audio' | 'video' | 'img'; mime: string } | undefined {
  const mime = previewTypes.has(attachment.mime) ? attachment.mime
    : mediaExtensions.get(attachment.name.split('.').at(-1)?.toLowerCase() ?? '');
  if (!mime) return undefined;
  if (mime.startsWith('video/')) return { tag: 'video', mime };
  if (mime.startsWith('audio/')) return { tag: 'audio', mime };
  return { tag: 'img', mime };
}

export function fileSize(bytes: number): string {
  const mebibyte = 1024 * 1024;
  if (bytes < 1024) return bytes.toLocaleString() + ' B';
  if (bytes < mebibyte) return (bytes / 1024).toLocaleString(undefined, { maximumFractionDigits: 1 }) + ' KB';
  return (bytes / mebibyte).toLocaleString(undefined, { maximumFractionDigits: 1 }) + ' MB';
}

export async function attachmentDigest(bytes: ArrayBuffer): Promise<string> {
  return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)),
    (byte) => byte.toString(16).padStart(2, '0')).join('');
}

export async function readAttachmentFiles(files: File[], existing: readonly Attachment[]): Promise<AttachmentPayload[]> {
  checkAttachmentLimits([...existing, ...files]);
  const payloads: AttachmentPayload[] = [];
  for (const file of files) {
    const bytes = await file.arrayBuffer();
    const attachment = {
      id: crypto.randomUUID(), name: attachmentName(file.name),
      mime: attachmentMime(file.type), size: bytes.byteLength, digest: await attachmentDigest(bytes),
    };
    payloads.push({ attachment, bytes });
  }
  return payloads;
}
