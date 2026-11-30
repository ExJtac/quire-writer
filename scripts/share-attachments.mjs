import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, open, readFile, rename, rm, stat } from 'node:fs/promises';
import { join } from 'node:path';
import { pipeline } from 'node:stream/promises';
import { attachmentsChanged, attachmentRoute, checkAttachmentLimits, maxAttachmentMetadata, maxAttachmentTotal,
  parseAttachmentList, parseAttachmentManifest, validAttachmentDigest, validAttachmentId } from '../src/attachment-contract.ts';
import { replaceFile } from './collaboration-storage.mjs';
import { invitationBearer } from '../src/collaboration-invitations.ts';

const emptyManifest = { revision: 0, files: [] };
const transferLimit = 4;
const sizePrefixLength = 4;

class AttachmentRequestError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

function invalidUpload(message) {
  return new AttachmentRequestError(400, message);
}

function fileLocation(directory, digest) {
  return join(directory, digest + '.bin');
}

async function manifestAt(directory) {
  try {
    return parseAttachmentManifest(JSON.parse(await readFile(join(directory, 'manifest.json'), 'utf8')));
  } catch (error) {
    if (error.code === 'ENOENT') return emptyManifest;
    throw error;
  }
}

function saveManifest(directory, manifest) {
  return replaceFile(join(directory, 'manifest.json'), JSON.stringify(manifest));
}

function attachmentReader(request) {
  const iterator = request[Symbol.asyncIterator]();
  let unread = Buffer.alloc(0);
  return {
    async chunk(length) {
      if (!unread.length) {
        const next = await iterator.next();
        if (next.done) return undefined;
        unread = next.value;
      }
      const chunk = unread.subarray(0, length);
      unread = unread.subarray(chunk.length);
      return chunk;
    },
    async exactly(length) {
      const buffer = Buffer.alloc(length);
      let offset = 0;
      while (offset < length) {
        const chunk = await this.chunk(length - offset);
        if (!chunk) throw invalidUpload('The attachment upload ended early.');
        offset += chunk.copy(buffer, offset);
      }
      return buffer;
    },
  };
}

async function uploadList(reader) {
  const prefix = await reader.exactly(sizePrefixLength);
  const metadataLength = prefix.readUInt32BE();
  if (!metadataLength || metadataLength > maxAttachmentMetadata) {
    throw invalidUpload('The attachment upload has invalid metadata.');
  }
  const metadata = await reader.exactly(metadataLength);
  try {
    const files = parseAttachmentList(JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(metadata)));
    if (!files.length) throw new Error('Choose at least one attachment.');
    return files;
  } catch (error) {
    throw invalidUpload(error.message);
  }
}

async function receiveAttachment(reader, directory, { id, digest, size }) {
  const file = await open(join(directory, id), 'wx', 0o600);
  const hash = createHash('sha256');
  try {
    for (let remaining = size; remaining > 0;) {
      const bytes = await reader.chunk(remaining);
      if (!bytes) throw invalidUpload('The attachment upload ended early.');
      await file.writeFile(bytes);
      hash.update(bytes);
      remaining -= bytes.length;
    }
    if (hash.digest('hex') !== digest) throw invalidUpload('An attachment did not match its checksum.');
    await file.sync();
  } finally {
    await file.close();
  }
}

function reply(response, status, data) {
  response.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  response.end(JSON.stringify(data));
}

async function openAttachment(directory, id) {
  const { files } = await manifestAt(directory);
  const attachment = files.find((file) => file.id === id);
  if (!attachment) throw new AttachmentRequestError(404, 'This attachment is no longer in the shared document.');
  try {
    return { attachment, file: await open(fileLocation(directory, attachment.digest)) };
  } catch (error) {
    if (error.code === 'ENOENT') throw new AttachmentRequestError(404, 'This attachment is no longer available.');
    throw error;
  }
}

async function sendAttachment(response, { attachment, file }) {
  try {
    if ((await file.stat()).size !== attachment.size) throw new Error('Corrupted attachment file.');
    response.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': attachment.size });
    await pipeline(file.createReadStream(), response);
  } finally {
    await file.close();
  }
}

export function createAttachmentHandler(storage, authorize) {
  // A manifest read can prevent Windows from replacing the open file. Keep
  // file lookups and mutations ordered while network transfers run outside.
  const roomState = new Map();
  const requests = new Map();
  let closing = false;
  let transfers = 0;

  async function withRoomState(room, action) {
    const previous = roomState.get(room);
    const task = (previous ?? Promise.resolve()).catch(() => {}).then(action);
    roomState.set(room, task);
    try {
      return await task;
    } finally {
      if (roomState.get(room) === task) roomState.delete(room);
    }
  }

  function update(room, action, instance) {
    return withRoomState(room, async () => {
      const result = await action();
      if (result.modified) {
        try {
          instance.documents.get(room)?.broadcastStateless(attachmentsChanged);
        } catch (error) {
          console.error('Shared attachments changed, but the notification failed.', error);
        }
      }
      return result.manifest;
    });
  }

  async function commitUpload(directory, staging, files) {
    const current = await manifestAt(directory);
    const existing = new Map(current.files.map((file) => [file.id, file]));
    const added = [];
    for (const file of files) {
      const prior = existing.get(file.id);
      if (!prior) added.push(file);
      else if (prior.digest !== file.digest || prior.size !== file.size || prior.name !== file.name || prior.mime !== file.mime) {
        throw new AttachmentRequestError(409, 'An attachment already uses this identifier.');
      }
    }
    if (!added.length) return { manifest: current, modified: false };
    const next = { revision: current.revision + 1, files: [...current.files, ...added] };
    try {
      checkAttachmentLimits(next.files);
    } catch (error) {
      throw new AttachmentRequestError(409, error.message);
    }
    const stored = [];
    await mkdir(directory, { recursive: true, mode: 0o700 });
    try {
      for (const file of added) {
        const destination = fileLocation(directory, file.digest);
        if (await stat(destination).catch((error) => { if (error.code !== 'ENOENT') throw error; })) continue;
        await rename(join(staging, file.id), destination);
        stored.push(destination);
      }
      await saveManifest(directory, next);
      return { manifest: next, modified: true };
    } catch (error) {
      await Promise.allSettled(stored.map((path) => rm(path, { force: true })));
      throw error;
    }
  }

  async function receiveUpload(request, room, directory, instance) {
    if (request.headers['content-type'] !== 'application/octet-stream') throw invalidUpload('Invalid attachment upload type.');
    if (Number(request.headers['content-length']) > maxAttachmentTotal + maxAttachmentMetadata + sizePrefixLength) {
      throw new AttachmentRequestError(413, 'Attachments can total up to 128 MB per document.');
    }
    if (transfers >= transferLimit) throw new AttachmentRequestError(503, 'The server is busy with attachment uploads. Try again shortly.');
    transfers += 1;
    let staging;
    try {
      const reader = attachmentReader(request);
      const files = await uploadList(reader);
      staging = await mkdtemp(join(storage, '.attachment-upload-'));
      for (const attachment of files) await receiveAttachment(reader, staging, attachment);
      if (await reader.chunk(1)) throw invalidUpload('The attachment upload contained unexpected data.');
      return await update(room, () => commitUpload(directory, staging, files), instance);
    } finally {
      transfers -= 1;
      if (staging) await rm(staging, { recursive: true, force: true }).catch(console.error);
    }
  }

  async function removeAttachment(directory, id) {
    const current = await manifestAt(directory);
    const removed = current.files.find((file) => file.id === id);
    if (!removed) return { manifest: current, modified: false };
    const files = current.files.filter((file) => file.id !== id);
    const next = { revision: current.revision + 1, files };
    await saveManifest(directory, next);
    if (!files.some((file) => file.digest === removed.digest)) {
      await rm(fileLocation(directory, removed.digest), { force: true }).catch(console.error);
    }
    return { manifest: next, modified: true };
  }

  async function handle({ request, response, instance }, route) {
    const [room, id, ...extra] = route.split('/');
    response.setHeader('Access-Control-Allow-Origin', '*');
    response.setHeader('Cache-Control', 'no-store');
    response.setHeader('X-Content-Type-Options', 'nosniff');
    if (request.method === 'OPTIONS') {
      response.writeHead(204, { 'Access-Control-Allow-Methods': 'GET, POST, DELETE, OPTIONS',
        'Access-Control-Allow-Headers': 'Authorization, Content-Type' });
      response.end();
      return;
    }
    try {
      let role;
      try { role = authorize(room, invitationBearer(request.headers.authorization)); } catch {
        throw new AttachmentRequestError(401, 'The server rejected the attachment invitation.');
      }
      if (!validAttachmentDigest(room) || extra.length || (id !== undefined && !validAttachmentId(id))) {
        throw new AttachmentRequestError(404, 'Shared attachment route not found.');
      }
      const directory = join(storage, 'attachments', room);
      if (role !== 'editor' && (request.method === 'POST' || request.method === 'DELETE')) {
        throw new AttachmentRequestError(403, 'This invitation allows viewing and downloading shared attachments.');
      }
      if (request.method === 'GET') {
        if (id) await sendAttachment(response, await withRoomState(room, () => openAttachment(directory, id)));
        else reply(response, 200, await withRoomState(room, () => manifestAt(directory)));
      } else if (request.method === 'POST' && !id) {
        const document = instance.documents.get(room);
        if (typeof document?.getMap('quire-room').get('name') !== 'string') {
          throw new AttachmentRequestError(409, 'Reconnect to the shared document before uploading.');
        }
        reply(response, 200, await receiveUpload(request, room, directory, instance));
      } else if (request.method === 'DELETE' && id) {
        reply(response, 200, await update(room, () => removeAttachment(directory, id), instance));
      } else throw new AttachmentRequestError(405, 'This shared attachment action is unavailable.');
    } catch (error) {
      if (!request.complete && !response.headersSent) response.setHeader('Connection', 'close');
      if (!response.headersSent && !response.destroyed) {
        if (error instanceof AttachmentRequestError) reply(response, error.status, { error: error.message });
        else {
          console.error('Shared attachment request failed.', error);
          reply(response, 500, { error: 'The collaboration server could not complete the attachment request.' });
        }
      } else if (!response.destroyed) response.destroy();
    }
  }

  return {
    async request(payload) {
      let pathname;
      try { pathname = new URL(payload.request.url ?? '/', 'http://localhost').pathname; } catch { return false; }
      const marker = pathname.lastIndexOf(attachmentRoute);
      if (marker < 0) return false;
      if (closing) {
        payload.response.writeHead(503, { Connection: 'close' });
        payload.response.end();
        return true;
      }
      const task = handle(payload, pathname.slice(marker + attachmentRoute.length));
      requests.set(payload.request, task);
      try {
        await task;
      } finally {
        requests.delete(payload.request);
      }
      return true;
    },
    async close() {
      closing = true;
      for (const request of requests.keys()) request.destroy();
      await Promise.allSettled(requests.values());
    },
  };
}
