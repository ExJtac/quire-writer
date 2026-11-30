import type { HocuspocusProvider } from '@hocuspocus/provider';
import { attachmentDigest, type AttachmentPayload } from './attachments';
import { attachmentsChanged, attachmentRoute, maxAttachmentMetadata, parseAttachmentManifest,
  type Attachment, type AttachmentManifest } from './attachment-contract';
import { roomHttpEndpoint } from './collaboration-invitations';

async function boundedBody(response: Response, limit: number): Promise<Uint8Array<ArrayBuffer>> {
  const output = new Uint8Array(limit);
  const reader = response.body?.getReader();
  let offset = 0;
  try {
    while (reader) {
      const { done, value } = await reader.read();
      if (done) break;
      if (offset + value.byteLength > output.byteLength) throw new Error('The shared attachment response exceeded its declared size.');
      output.set(value, offset);
      offset += value.byteLength;
    }
  } finally {
    await reader?.cancel().catch(() => {});
    reader?.releaseLock();
  }
  return output.subarray(0, offset);
}

export class SharedAttachments {
  private readonly endpoint: URL;
  private readonly stopped = new AbortController();
  private readonly listeners = new Set<() => void>();
  private inFlight?: Promise<void>;
  private refreshRequested = false;
  private manifest?: AttachmentManifest;
  private unsupported = false;
  private problem?: string;

  constructor(address: URL, room: string, private readonly token: string, private readonly provider: HocuspocusProvider,
    private readonly readOnly: boolean) {
    this.endpoint = roomHttpEndpoint(address, attachmentRoute, room);
    this.provider.on('stateless', this.onMessage);
    this.provider.on('synced', this.onSynced);
    this.provider.on('status', this.onConnectionChange);
  }

  get files(): readonly Attachment[] {
    return this.manifest?.files ?? [];
  }

  get available(): boolean {
    return this.manifest !== undefined && !this.unsupported;
  }

  get editable(): boolean {
    return !this.readOnly && this.available && this.provider.isConnected && this.provider.synced;
  }

  get notice(): string {
    if (this.unsupported) return 'This collaboration server does not support shared attachments.';
    if (this.problem) return this.manifest ? 'Showing the last loaded attachments. ' + this.problem : this.problem;
    if (this.available && this.readOnly) return 'View-only access includes downloading shared attachments.';
    if (this.available && !this.editable) return 'Reconnecting to the shared document. Cached attachments are available.';
    return this.manifest ? 'Everyone with the invitation can open these attachments.' : 'Loading shared attachments…';
  }

  get canRetry(): boolean {
    return this.problem !== undefined;
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private notify(): void {
    for (const listener of this.listeners) listener();
  }

  private readonly onMessage = ({ payload }: { payload: string }): void => {
    if (payload === attachmentsChanged) void this.refresh();
  };

  private readonly onSynced = ({ state }: { state: boolean }): void => {
    this.notify();
    if (state) void this.refresh();
  };

  private readonly onConnectionChange = (): void => { this.notify(); };

  private async request<T>(method: string, consume: (response: Response) => Promise<T>, id?: string, body?: Blob): Promise<T> {
    const url = new URL(this.endpoint);
    if (id) url.pathname += '/' + id;
    const transfer = new AbortController();
    const stop = () => { transfer.abort(); };
    if (this.stopped.signal.aborted) stop();
    else this.stopped.signal.addEventListener('abort', stop, { once: true });
    const timeout = setTimeout(stop, id || body ? 300_000 : 10_000);
    try {
      const response = await fetch(url, {
        method, body, credentials: 'omit', redirect: 'error', cache: 'no-store',
        signal: transfer.signal,
        headers: body ? { Authorization: 'Bearer ' + this.token, 'Content-Type': 'application/octet-stream' }
          : { Authorization: 'Bearer ' + this.token },
      }).catch(() => { throw new Error('Could not reach the collaboration server for attachments.'); });
      return await consume(response);
    } finally {
      stop();
      clearTimeout(timeout);
      this.stopped.signal.removeEventListener('abort', stop);
    }
  }

  private async readResponse(response: Response): Promise<unknown> {
    if (!response.headers.get('content-type')?.includes('application/json')) {
      throw new Error('The collaboration server returned an invalid attachment response.');
    }
    const json: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(await boundedBody(response, maxAttachmentMetadata)));
    if (!response.ok) {
      const detail = json && typeof json === 'object' && 'error' in json ? json.error : undefined;
      throw new Error(typeof detail === 'string' ? detail : 'The collaboration server rejected the attachment request.');
    }
    return json;
  }

  private apply(manifest: AttachmentManifest): void {
    if (this.stopped.signal.aborted) return;
    const updated = !this.manifest || manifest.revision > this.manifest.revision;
    if (updated) this.manifest = manifest;
    const changed = updated || this.unsupported || this.problem !== undefined;
    this.unsupported = false;
    this.problem = undefined;
    if (changed) this.notify();
  }

  refresh(): Promise<void> {
    if (this.stopped.signal.aborted) return Promise.resolve();
    this.refreshRequested = true;
    return this.inFlight ??= this.loadUntilCurrent().finally(() => { this.inFlight = undefined; });
  }

  private async loadUntilCurrent(): Promise<void> {
    do {
      this.refreshRequested = false;
      try {
        await this.request('GET', async (response) => {
          // Older servers answer custom routes with their plain text health response.
          if (!this.manifest && (response.status === 404 || (response.ok && !response.headers.get('content-type')?.includes('application/json')))) {
            const changed = !this.unsupported || this.problem !== undefined;
            this.unsupported = true;
            this.problem = undefined;
            if (changed) this.notify();
          } else {
            this.apply(parseAttachmentManifest(await this.readResponse(response)));
          }
        });
      } catch (error) {
        if (this.stopped.signal.aborted) return;
        const message = error instanceof Error ? error.message : String(error);
        if (this.problem !== message) {
          this.problem = message;
          this.notify();
        }
      }
    } while (this.refreshRequested && !this.stopped.signal.aborted);
  }

  async snapshot(): Promise<readonly Attachment[]> {
    if (!this.manifest && !this.unsupported) await this.refresh();
    if (this.manifest || this.unsupported) return this.files;
    throw new Error(this.problem ?? 'Could not load the shared attachments.');
  }

  async upload(payloads: AttachmentPayload[]): Promise<void> {
    if (!payloads.length) return;
    await this.snapshot();
    if (!this.editable) throw new Error(this.notice);
    const metadata = new TextEncoder().encode(JSON.stringify(payloads.map(({ attachment }) => attachment)));
    const prefix = new Uint8Array(4);
    new DataView(prefix.buffer).setUint32(0, metadata.byteLength);
    const body = new Blob([prefix, metadata, ...payloads.map(({ bytes }) => bytes)]);
    await this.request('POST', this.applyResponse, undefined, body);
  }

  private readonly applyResponse = async (response: Response): Promise<void> => {
    this.apply(parseAttachmentManifest(await this.readResponse(response)));
  };

  async remove(id: string): Promise<void> {
    if (this.readOnly) throw new Error(this.notice);
    await this.request('DELETE', this.applyResponse, id);
  }

  async read(attachment: Attachment): Promise<ArrayBuffer> {
    const output = await this.request('GET', async (response) => {
      if (!response.ok) await this.readResponse(response);
      return boundedBody(response, attachment.size);
    }, attachment.id);
    if (output.byteLength !== attachment.size || await attachmentDigest(output.buffer) !== attachment.digest) {
      throw new Error('The downloaded attachment did not match its checksum.');
    }
    return output.buffer;
  }

  close(): void {
    this.provider.off('stateless', this.onMessage);
    this.provider.off('synced', this.onSynced);
    this.provider.off('status', this.onConnectionChange);
    this.listeners.clear();
    this.stopped.abort();
  }
}
