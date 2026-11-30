import { invitationBearer } from '../src/collaboration-invitations.ts';
import { maxReviewComments, maxReviewRequest, parseReviewComment, parseReviewInput, parseReviewResolution,
  reviewMap, reviewRoute } from '../src/review-contract.ts';

function reply(response, status, error) {
  response.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  response.end(JSON.stringify(error ? { error } : { saved: true }));
}

async function readJson(request) {
  const parts = [];
  let size = 0;
  // Stop retaining the body at the limit while leaving the socket available for the response.
  for await (const chunk of request.iterator({ destroyOnReturn: false })) {
    size += chunk.length;
    if (size > maxReviewRequest) {
      request.resume();
      return;
    }
    parts.push(chunk);
  }
  try { return JSON.parse(Buffer.concat(parts, size).toString('utf8')); } catch { return undefined; }
}

export async function requestReview({ request, response, instance }, authorize, saveRoom) {
  let path;
  try { path = new URL(request.url ?? '/', 'http://localhost').pathname; } catch { return false; }
  const marker = path.lastIndexOf(reviewRoute);
  if (marker < 0) return false;
  const room = path.slice(marker + reviewRoute.length);
  response.setHeader('Access-Control-Allow-Origin', '*');
  response.setHeader('Cache-Control', 'no-store');
  response.setHeader('X-Content-Type-Options', 'nosniff');
  if (request.method === 'OPTIONS') {
    response.writeHead(204, { 'Access-Control-Allow-Methods': 'POST, PATCH', 'Access-Control-Allow-Headers': 'Authorization, Content-Type' });
    response.end();
    return true;
  }
  const fail = (status, error) => { reply(response, status, error); return true; };
  const adding = request.method === 'POST';
  if (!adding && request.method !== 'PATCH') return fail(405, 'Use POST to comment or PATCH to resolve a comment.');
  let role;
  try { role = authorize(room, invitationBearer(request.headers.authorization)); } catch {
    return fail(401, 'Invalid invitation.');
  }
  if (role === 'viewer' || (!adding && role !== 'editor')) {
    return fail(403, adding ? 'A commenter or editor invitation is required.' : 'An editor invitation is required to resolve a comment.');
  }
  if (Number(request.headers['content-length']) > maxReviewRequest) return fail(413, 'The review comment is too large.');
  try {
    const input = await readJson(request);
    const document = instance.documents.get(room);
    if (!document || typeof document.getMap('quire-room').get('name') !== 'string') {
      return fail(409, 'Reconnect to the shared document before saving a comment.');
    }
    const comments = document.getMap(reviewMap);
    if (adding) {
      const comment = parseReviewInput(input);
      if (!comment) return fail(400, 'Enter a valid review comment.');
      const stored = parseReviewComment(comments.get(comment.id));
      if (stored) {
        if (stored.role !== role || stored.author !== comment.author || stored.text !== comment.text || stored.quote !== comment.quote) {
          return fail(409, 'That comment identifier was already used.');
        }
      } else {
        if (comments.size >= maxReviewComments) return fail(409, 'This document already has 250 review comments.');
        comments.set(comment.id, { ...comment, role, created: Date.now(), resolved: false });
      }
    } else {
      const change = parseReviewResolution(input);
      if (!change) return fail(400, 'Choose a comment to resolve or reopen.');
      const comment = parseReviewComment(comments.get(change.id));
      if (!comment) return fail(404, 'This review comment is unavailable.');
      if (comment.resolved !== change.resolved) comments.set(change.id, { ...comment, resolved: change.resolved });
    }
    await saveRoom(room, document);
    reply(response, 200);
    return true;
  } catch {
    return fail(503, 'The collaboration server could not confirm that it saved the comment.');
  }
}
