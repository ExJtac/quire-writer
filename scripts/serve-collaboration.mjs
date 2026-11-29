import { createHash, timingSafeEqual } from 'node:crypto';
import { mkdir, readFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { Hocuspocus } from '@hocuspocus/server';
import { applyUpdate, encodeStateAsUpdate } from 'yjs';
import { replaceFile } from './collaboration-storage.mjs';
import { createAttachmentHandler } from './share-attachments.mjs';

const storage = resolve(process.env.QUIRE_COLLAB_STORAGE ?? '.quire-rooms');
const address = process.env.QUIRE_COLLAB_HOST ?? '127.0.0.1';
const port = Number(process.env.QUIRE_COLLAB_PORT ?? '12345');
if (!Number.isInteger(port) || port < 0 || port > 65535) throw new Error('Invalid collaboration port.');
await mkdir(storage, { recursive: true, mode: 0o700 });

const writes = new Map();
const validKey = (value) => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);
function roomPath(room) {
  if (!validKey(room)) throw new Error('Invalid room identifier.');
  return join(storage, room + '.yjs');
}

function authorize(documentName, token) {
  if (!validKey(documentName) || !validKey(token)) {
    throw new Error('Invalid invitation.');
  }
  const expected = createHash('sha256').update(token).digest();
  if (!timingSafeEqual(expected, Buffer.from(documentName, 'hex'))) throw new Error('Invalid invitation.');
}

const server = new Hocuspocus({
  name: 'Quire Writer',
  address,
  port,
  quiet: true,
  debounce: 100,
  maxDebounce: 500,
  async onAuthenticate({ documentName, token }) {
    authorize(documentName, token);
  },
  async onRequest(payload) {
    // Hocuspocus expects an empty rejection after a hook sends the response.
    if (await roomAttachments.request(payload)) throw undefined;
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
