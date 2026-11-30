import { createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { Hocuspocus } from '@hocuspocus/server';
import { applyUpdate, encodeStateAsUpdate } from 'yjs';
import { replaceFile } from './collaboration-storage.mjs';
import { createAttachmentHandler } from './share-attachments.mjs';
import { invitationBearer, invitationKey, viewerInvitationRoute, viewerTokenPrefix } from '../src/collaboration-invitations.ts';

const storage = resolve(process.env.QUIRE_COLLAB_STORAGE ?? '.quire-rooms');
const address = process.env.QUIRE_COLLAB_HOST ?? '127.0.0.1';
const port = Number(process.env.QUIRE_COLLAB_PORT ?? '12345');
if (!Number.isInteger(port) || port < 0 || port > 65535) throw new Error('Invalid collaboration port.');
await mkdir(storage, { recursive: true, mode: 0o700 });

const writes = new Map();
const validKey = (value) => typeof value === 'string' && invitationKey.test(value);
const viewerKeyPath = join(storage, '.viewer-key');
async function loadViewerKey() {
  try {
    const existing = await readFile(viewerKeyPath);
    if (existing.length !== 32) throw new Error('The shared document viewer key is damaged.');
    return existing;
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
  const key = randomBytes(32);
  try {
    await writeFile(viewerKeyPath, key, { flag: 'wx', mode: 0o600, flush: true });
    return key;
  } catch (error) {
    if (error.code !== 'EEXIST') throw error;
    return loadViewerKey();
  }
}

const viewerKey = await loadViewerKey();
const viewerMac = (room) => createHmac('sha256', viewerKey).update(viewerInvitationRoute + room).digest();
function roomPath(room) {
  if (!validKey(room)) throw new Error('Invalid room identifier.');
  return join(storage, room + '.yjs');
}

function authorize(documentName, token) {
  if (!validKey(documentName) || typeof token !== 'string') throw new Error('Invalid invitation.');
  if (token.startsWith(viewerTokenPrefix)) {
    const proof = token.slice(viewerTokenPrefix.length);
    if (validKey(proof) && timingSafeEqual(viewerMac(documentName), Buffer.from(proof, 'hex'))) return 'viewer';
    throw new Error('Invalid invitation.');
  }
  if (!validKey(token)) throw new Error('Invalid invitation.');
  const expected = createHash('sha256').update(token).digest();
  if (!timingSafeEqual(expected, Buffer.from(documentName, 'hex'))) throw new Error('Invalid invitation.');
  return 'editor';
}

function requestViewInvitation({ request, response, instance }) {
  let path;
  try { path = new URL(request.url ?? '/', 'http://localhost').pathname; } catch { return false; }
  const marker = path.lastIndexOf(viewerInvitationRoute);
  if (marker < 0) return false;
  const room = path.slice(marker + viewerInvitationRoute.length);
  response.setHeader('Access-Control-Allow-Origin', '*');
  response.setHeader('Cache-Control', 'no-store');
  response.setHeader('X-Content-Type-Options', 'nosniff');
  if (request.method === 'OPTIONS') {
    response.writeHead(204, { 'Access-Control-Allow-Methods': 'POST', 'Access-Control-Allow-Headers': 'Authorization' });
    response.end();
    return true;
  }
  const reply = (status, data) => {
    response.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
    response.end(JSON.stringify(data));
  };
  if (request.method !== 'POST') { reply(405, { error: 'Use POST for a view-only invitation.' }); return true; }
  let role;
  try { role = authorize(room, invitationBearer(request.headers.authorization)); } catch {
    reply(401, { error: 'Invalid invitation.' });
    return true;
  }
  if (role !== 'editor') { reply(403, { error: 'An editor invitation is required.' }); return true; }
  if (typeof instance.documents.get(room)?.getMap('quire-room').get('name') !== 'string') {
    reply(409, { error: 'Reconnect to the shared document before creating an invitation.' });
    return true;
  }
  reply(200, { token: viewerMac(room).toString('hex') });
  return true;
}

const server = new Hocuspocus({
  name: 'Quire Writer',
  address,
  port,
  quiet: true,
  debounce: 100,
  maxDebounce: 500,
  async onAuthenticate({ documentName, token, connection }) {
    if (authorize(documentName, token) === 'viewer') connection.readOnly = true;
  },
  async onRequest(payload) {
    // Hocuspocus expects an empty rejection after a hook sends the response.
    if (requestViewInvitation(payload) || await roomAttachments.request(payload)) throw undefined;
  },
  async onLoadDocument({ documentName, document }) {
    try {
      applyUpdate(document, await readFile(roomPath(documentName)));
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
    }
  },
  async onStoreDocument({ documentName, document }) {
    if (typeof document.getMap('quire-room').get('name') !== 'string') return;
    const snapshot = encodeStateAsUpdate(document);
    const task = (writes.get(documentName) ?? Promise.resolve()).catch(() => {})
      .then(() => replaceFile(roomPath(documentName), snapshot));
    writes.set(documentName, task);
    try {
      await task;
    } finally {
      if (writes.get(documentName) === task) writes.delete(documentName);
    }
  },
});

const roomAttachments = createAttachmentHandler(storage, authorize);
await server.listen(port);
const host = server.address.address.includes(':') ? '[' + server.address.address + ']' : server.address.address;
console.log('Quire collaboration listening on ws://' + host + ':' + server.address.port);
let closing;
function shutdown() {
  closing ??= Promise.all([roomAttachments.close(), server.destroy()]).then(() => Promise.all(writes.values())).catch((error) => {
    console.error(error);
    process.exitCode = 1;
  });
}
process.once('SIGINT', shutdown);
process.once('SIGTERM', shutdown);
