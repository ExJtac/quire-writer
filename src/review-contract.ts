export const reviewRoute = '/_quire/review/';
export const reviewMap = 'quire-review-comments';
export const maxReviewComments = 250;
export const maxReviewText = 2000;
export const maxReviewQuote = 300;
export const maxReviewName = 80;
export const maxReviewRequest = 16 * 1024;

export type ReviewInput = { id: string; text: string; author: string; quote: string };
export type ReviewComment = ReviewInput & { role: 'editor' | 'commenter'; created: number; resolved: boolean };

function object(value: unknown): Record<string, unknown> | undefined {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

function reviewId(value: unknown): value is string {
  return typeof value === 'string' && /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/.test(value);
}

export function parseReviewInput(value: unknown): ReviewInput | undefined {
  const item = object(value);
  if (!item) return;
  const { id, text, author, quote } = item;
  if (!reviewId(id) || typeof text !== 'string' || !text.trim() || text.length > maxReviewText ||
      typeof author !== 'string' || !author.trim() || author.length > maxReviewName || /[\u0000-\u001f]/.test(author) ||
      typeof quote !== 'string' || quote.length > maxReviewQuote || /\0/.test(text + quote)) return;
  return { id, text: text.trim(), author: author.trim(), quote: quote.trim() };
}

export function parseReviewResolution(value: unknown): { id: string; resolved: boolean } | undefined {
  const item = object(value);
  if (item && reviewId(item.id) && typeof item.resolved === 'boolean') return { id: item.id, resolved: item.resolved };
}

export function parseReviewComment(value: unknown): ReviewComment | undefined {
  const input = parseReviewInput(value);
  const item = object(value);
  if (!input || !item) return;
  const { role, created, resolved } = item;
  if ((role !== 'editor' && role !== 'commenter') || typeof created !== 'number' || !Number.isSafeInteger(created) ||
      created <= 0 || created > 8.64e15 || typeof resolved !== 'boolean') return;
  return { ...input, role, created, resolved };
}
