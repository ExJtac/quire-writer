import { attachmentPreview, type Attachment } from './attachments';
import { validAttachmentId } from './attachment-contract';
import { bindAttachmentPreview } from './attachment-preview';

const mediaLinkPrefix = 'https://quire.invalid/attachment/';

export function documentMediaLink(attachment: Attachment): string {
  return mediaLinkPrefix + attachment.id;
}

export function documentMediaId(href: string): string | undefined {
  if (!href.startsWith(mediaLinkPrefix)) return;
  const id = href.slice(mediaLinkPrefix.length);
  if (validAttachmentId(id)) return id;
}

export const documentMediaMarkup = `
  <section id="document-media" popover aria-label="Document media">
    <div class="document-media-heading">
      <strong id="document-media-title">Document media</strong>
      <button id="document-media-close" type="button">Close player</button>
    </div>
    <div id="document-media-player"></div>
    <p id="document-media-status" class="dialog-hint" role="status"></p>
  </section>`;

export function bindDocumentMedia(popover: HTMLElement) {
  const title = popover.querySelector('#document-media-title')!;
  const status = popover.querySelector('#document-media-status')!;
  const closeButton = popover.querySelector<HTMLButtonElement>('#document-media-close')!;
  const player = bindAttachmentPreview(popover.querySelector('#document-media-player')!, status);
  let anchor: HTMLAnchorElement | undefined;
  let activation = 0;

  function close(): void {
    if (popover.matches(':popover-open')) popover.hidePopover();
  }

  function place(): void {
    if (!anchor) return;
    if (!anchor.isConnected) { close(); return; }
    const bounds = anchor.getBoundingClientRect();
    if (bounds.bottom < 0 || bounds.top > window.innerHeight || bounds.right < 0 || bounds.left > window.innerWidth) {
      close();
      return;
    }
    const margin = 12;
    const gap = 8;
    const below = bounds.bottom + gap;
    const above = bounds.top - gap - popover.offsetHeight;
    const top = below + popover.offsetHeight <= window.innerHeight - margin ? below : above;
    popover.style.left = Math.max(margin, Math.min(bounds.left, window.innerWidth - popover.offsetWidth - margin)) + 'px';
    popover.style.top = Math.max(margin, Math.min(top, window.innerHeight - popover.offsetHeight - margin)) + 'px';
  }

  closeButton.addEventListener('click', close);
  popover.addEventListener('beforetoggle', (event) => {
    if (event.newState !== 'closed') return;
    activation += 1;
    anchor = undefined;
    player.clear();
    window.removeEventListener('resize', place);
    window.removeEventListener('scroll', place, true);
  });

  return {
    close,
    async open(link: HTMLAnchorElement, find: () => Promise<Attachment | undefined>,
      read: (attachment: Attachment) => Promise<ArrayBuffer>): Promise<void> {
      close();
      const invocation = ++activation;
      anchor = link;
      title.textContent = 'Document media';
      status.textContent = 'Finding the attachment…';
      popover.showPopover();
      place();
      if (invocation !== activation) return;
      closeButton.focus({ preventScroll: true });
      window.addEventListener('resize', place);
      window.addEventListener('scroll', place, true);
      try {
        const attachment = await find();
        if (invocation !== activation) return;
        const format = attachment && attachmentPreview(attachment);
        if (!attachment || !format || format.tag === 'img') {
          status.textContent = 'The media attachment is unavailable in this document.';
          place();
          return;
        }
        title.textContent = attachment.name;
        await player.show(attachment, read);
      } catch (error) {
        if (invocation === activation) status.textContent = error instanceof Error ? error.message : String(error);
      }
      if (invocation === activation) place();
    },
  };
}
