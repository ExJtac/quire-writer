import { attachmentPreview, type Attachment } from './attachments';
import { webmSourceType } from './webm-preview';

export function bindAttachmentPreview(preview: Element, previewStatus: Element) {
  let previewUrl: string | undefined;
  let previewRevision = 0;

  function clear(): void {
    previewRevision += 1;
    const media = preview.querySelector<HTMLMediaElement>('audio, video');
    if (media) {
      media.pause();
      media.removeAttribute('src');
      media.load();
    }
    preview.replaceChildren();
    previewStatus.textContent = '';
    if (previewUrl) URL.revokeObjectURL(previewUrl);
    previewUrl = undefined;
  }

  function streamWebmPreview(media: HTMLVideoElement, bytes: ArrayBuffer, mime: string, revision: number, fallback: () => void): void {
    const source = new MediaSource();
    source.addEventListener('sourceopen', () => {
      if (revision !== previewRevision) return;
      try {
        const buffer = source.addSourceBuffer(mime);
        buffer.addEventListener('error', fallback, { once: true });
        buffer.addEventListener('updateend', () => {
          if (revision === previewRevision && source.readyState === 'open') source.endOfStream();
        }, { once: true });
        buffer.appendBuffer(bytes);
      } catch {
        fallback();
      }
    }, { once: true });
    media.addEventListener('error', fallback, { once: true });
    const streamUrl = URL.createObjectURL(source);
    if (previewUrl) URL.revokeObjectURL(previewUrl);
    previewUrl = streamUrl;
    media.src = streamUrl;
  }

  async function show(attachment: Attachment, read: (attachment: Attachment) => Promise<ArrayBuffer>): Promise<void> {
    clear();
    const format = attachmentPreview(attachment);
    if (!format) {
      previewStatus.textContent = 'Download this file to open it.';
      return;
    }
    const revision = previewRevision;
    previewStatus.textContent = 'Loading attachment preview…';
    try {
      const bytes = await read(attachment);
      if (revision !== previewRevision) return;
      previewStatus.textContent = '';
      const media = document.createElement(format.tag);
      media.setAttribute('aria-label', attachment.name);
      if (media instanceof HTMLImageElement) {
        media.alt = attachment.name;
      } else {
        media.controls = true;
        media.preload = 'metadata';
        if (media instanceof HTMLVideoElement) media.playsInline = true;
      }
      const unavailable = () => {
        if (revision === previewRevision) previewStatus.textContent = 'Preview unavailable. Download the original file to open it.';
      };
      media.addEventListener('error', () => {
        if (revision !== previewRevision) return;
        // Older WebKit can decode WebM through MediaSource after rejecting its Blob URL.
        if (format.mime === 'video/webm' && media instanceof HTMLVideoElement && navigator.vendor === 'Apple Computer, Inc.' &&
            typeof MediaSource !== 'undefined') {
          const mime = [webmSourceType(bytes), format.mime].find((type) => type && MediaSource.isTypeSupported(type));
          if (mime) {
            try {
              streamWebmPreview(media, bytes, mime, revision, unavailable);
              return;
            } catch {
              unavailable();
              return;
            }
          }
        }
        unavailable();
      }, { once: true });
      preview.append(media);
      previewUrl = URL.createObjectURL(new Blob([bytes], { type: format.mime }));
      media.src = previewUrl;
    } catch (error) {
      if (revision === previewRevision) previewStatus.textContent = error instanceof Error ? error.message : String(error);
    }
  }

  return { clear, show };
}
