import type { Doc } from 'yjs';
import { roomHttpEndpoint, type SharedRole } from './collaboration-invitations';
import { maxReviewComments, parseReviewComment, reviewMap, reviewRoute, type ReviewComment, type ReviewInput } from './review-contract';

export class SharedReview {
  private readonly endpoint: URL;
  private readonly notes;
  private readonly stopped = new AbortController();

  constructor(address: URL, room: string, private readonly token: string, doc: Doc, private readonly role: SharedRole) {
    this.endpoint = roomHttpEndpoint(address, reviewRoute, room);
    this.notes = doc.getMap<unknown>(reviewMap);
  }

  get canPost() { return this.role !== 'viewer'; }
  get canResolve() { return this.role === 'editor'; }

  get comments(): ReviewComment[] {
    const comments: ReviewComment[] = [];
    for (const [id, value] of this.notes.entries()) {
      const comment = parseReviewComment(value);
      if (comment?.id === id) comments.push(comment);
      if (comments.length >= maxReviewComments) break;
    }
    return comments.sort((a, b) => a.created - b.created || a.id.localeCompare(b.id));
  }

  subscribe(listener: () => void): () => void {
    this.notes.observe(listener);
    return () => this.notes.unobserve(listener);
  }

  post(comment: ReviewInput): Promise<void> {
    return this.save('POST', comment);
  }

  resolve(id: string, resolved: boolean): Promise<void> {
    return this.save('PATCH', { id, resolved });
  }

  private async save(method: 'POST' | 'PATCH', value: ReviewInput | { id: string; resolved: boolean }): Promise<void> {
    if (method === 'POST' ? !this.canPost : !this.canResolve) throw new Error('This invitation cannot make that review change.');
    const transfer = new AbortController();
    const abort = () => transfer.abort();
    if (this.stopped.signal.aborted) abort();
    else this.stopped.signal.addEventListener('abort', abort, { once: true });
    const timeout = setTimeout(abort, 10_000);
    try {
      const response = await fetch(this.endpoint, {
        method, body: JSON.stringify(value), signal: transfer.signal, redirect: 'error', credentials: 'omit', cache: 'no-store',
        headers: { 'Authorization': 'Bearer ' + this.token, 'Content-Type': 'application/json' },
      }).catch(() => { throw new Error('Could not reach the collaboration server for comments.'); });
      void response.body?.cancel().catch(() => {});
      if (response.ok) return;
      if (response.status === 401 || response.status === 403) throw new Error('This invitation cannot make that review change.');
      if (response.status === 404 || response.status === 405) throw new Error('The comment or this review feature is unavailable on the server.');
      if (response.status === 409) throw new Error('The room may be disconnected or at its 250-comment limit.');
      throw new Error('The collaboration server could not confirm that it saved the comment.');
    } finally {
      clearTimeout(timeout);
      this.stopped.signal.removeEventListener('abort', abort);
    }
  }

  close(): void { this.stopped.abort(); }
}
