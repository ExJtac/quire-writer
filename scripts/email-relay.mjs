import { createHash, timingSafeEqual } from 'node:crypto';
import { mkdir, open, readFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';
import nodemailer from 'nodemailer';
import { replaceFile } from './collaboration-storage.mjs';
import { emailAttachmentLimit, emailAttachmentType, emailId, emailRequestLimit, emailTextLimit, emailToken,
  isEmailAddress, isEmailSubject } from '../src/merge-email-contract.ts';

const token = process.env.QUIRE_MAIL_TOKEN ?? '';
const from = process.env.QUIRE_SMTP_FROM ?? '';
const host = process.env.QUIRE_SMTP_HOST ?? '';
const port = Number(process.env.QUIRE_SMTP_PORT ?? '587');
const listenPort = Number(process.env.QUIRE_MAIL_PORT ?? '12346');
const { QUIRE_SMTP_USER: smtpUser, QUIRE_SMTP_PASSWORD: smtpPassword } = process.env;
if (!emailToken.test(token)) throw new Error('Set QUIRE_MAIL_TOKEN to 32 random bytes encoded as hexadecimal.');
if (!isEmailAddress(from) || !host || !Number.isInteger(port) || port < 1 || port > 65535 ||
    !Number.isInteger(listenPort) || listenPort < 0 || listenPort > 65535 || Boolean(smtpUser) !== Boolean(smtpPassword)) {
  throw new Error('Set the SMTP host, sender address, valid ports, and both SMTP credentials if the server requires authentication.');
}
const origins = new Set((process.env.QUIRE_MAIL_ORIGINS ??
  'http://127.0.0.1:5173,http://localhost:5173,http://127.0.0.1:4180,http://localhost:4180,quire://app')
  .split(',').map((part) => part.trim()).filter(Boolean));
const directory = resolve(process.env.QUIRE_MAIL_RECEIPTS ?? join(homedir(), '.quire-writer', 'mail-receipts'));
await mkdir(directory, { recursive: true, mode: 0o700 });
const localSmtp = ['127.0.0.1', '::1', 'localhost'].includes(host);
const transport = nodemailer.createTransport({
  host, port, secure: port === 465,
  requireTLS: !localSmtp && port !== 465,
  auth: smtpUser ? { user: smtpUser, pass: smtpPassword } : undefined,
  connectionTimeout: 15_000, greetingTimeout: 15_000, socketTimeout: 45_000,
  disableFileAccess: true, disableUrlAccess: true,
});

class RequestError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

function invalidMessage() {
  return new RequestError(400, 'Use one email address, a single-line subject, a message body, and an optional DOCX attachment.');
}

async function messageFrom(request) {
  if (request.headers['content-type']?.split(';')[0] !== 'application/json') throw invalidMessage();
  const large = () => new RequestError(413, 'The email exceeds the relay’s message size limit.');
  if (Number(request.headers['content-length']) > emailRequestLimit) throw large();
  let size = 0;
  const chunks = [];
  for await (const chunk of request.iterator({ destroyOnReturn: false })) {
    size += chunk.length;
    if (size > emailRequestLimit) throw large();
    chunks.push(chunk);
  }
  let body;
  try { body = JSON.parse(Buffer.concat(chunks).toString('utf8')); } catch { throw invalidMessage(); }
  if (!body || typeof body !== 'object') throw invalidMessage();
  const { id, to, subject, text, html, attachment } = body;
  if (typeof id !== 'string' || !emailId.test(id) || typeof to !== 'string' || !isEmailAddress(to) ||
      typeof subject !== 'string' || !isEmailSubject(subject) || typeof text !== 'string' || text.length > emailTextLimit ||
      (html !== undefined && (typeof html !== 'string' || html.length > emailTextLimit)) ||
      (!text.trim() && attachment === undefined)) throw invalidMessage();
  let file;
  if (attachment !== undefined) {
    if (!attachment || typeof attachment.name !== 'string' || !/^[^<>:"/\\|?*\u0000-\u001f\u007f]{1,135}\.docx$/i.test(attachment.name) ||
        typeof attachment.base64 !== 'string' || attachment.base64.length > Math.ceil(emailAttachmentLimit / 3) * 4) throw invalidMessage();
    const bytes = Buffer.from(attachment.base64, 'base64');
    if (bytes.length > emailAttachmentLimit) throw large();
    if (bytes.length < 4 || bytes.readUInt32BE(0) !== 0x504b0304 || bytes.toString('base64') !== attachment.base64) throw invalidMessage();
    file = { filename: attachment.name, content: bytes, contentType: emailAttachmentType };
  }
  const digest = createHash('sha256').update(JSON.stringify({ to, subject, text, html, filename: file?.filename }));
  if (file) digest.update(file.content);
  return { id, digest: digest.digest('hex'), to, subject, text, html, file };
}

const active = new Map();

async function sendOnce({ id, digest, to, subject, text, html, file }) {
  const target = join(directory, id + '.json');
  let receipt;
  try {
    const entry = await open(target, 'wx', 0o600);
    try {
      await entry.writeFile(JSON.stringify({ digest, state: 'unknown' }));
      await entry.sync();
    } finally { await entry.close(); }
  } catch (error) {
    if (error.code !== 'EEXIST') throw error;
    try { receipt = JSON.parse(await readFile(target, 'utf8')); } catch { return 'unknown'; }
    if (receipt?.digest !== digest) throw new RequestError(409, 'This message identifier belongs to different content.');
    return ['accepted', 'rejected'].includes(receipt.state) ? receipt.state : 'unknown';
  }
  // An interrupted send may already have reached SMTP. Keep its receipt and never send that ID twice.
  let state;
  try {
    const result = await transport.sendMail({
      messageId: '<' + id + '@' + from.split('@')[1] + '>',
      from, to, subject, text, html, attachments: file ? [file] : [],
    });
    state = result.accepted.length === 1 ? 'accepted' : 'rejected';
  } catch (error) {
    state = Number.isInteger(error.responseCode) && error.responseCode >= 400 && error.responseCode <= 599 ? 'rejected' : 'unknown';
  }
  await replaceFile(target, JSON.stringify({ digest, state }));
  return state;
}

async function deliver(message) {
  const running = active.get(message.id);
  if (running) {
    if (running.digest !== message.digest) throw new RequestError(409, 'This message identifier belongs to different content.');
    return running.task;
  }
  if (active.size >= 4) throw new RequestError(503, 'The email relay is busy.');
  const task = sendOnce(message);
  active.set(message.id, { digest: message.digest, task });
  try { return await task; } finally { active.delete(message.id); }
}

function reply(response, status, payload) {
  response.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  response.end(JSON.stringify(payload));
}

const server = createServer(async (request, response) => {
  const origin = request.headers.origin;
  response.setHeader('Cache-Control', 'no-store');
  response.setHeader('Vary', 'Origin');
  if (request.url !== '/send') { reply(response, 404, { error: 'Email relay endpoint unavailable.' }); return; }
  if (origin) {
    if (!origins.has(origin)) { reply(response, 403, { error: 'This origin is not configured for the relay.' }); return; }
    response.setHeader('Access-Control-Allow-Origin', origin);
  }
  if (request.method === 'OPTIONS') {
    response.writeHead(204, { 'Access-Control-Allow-Methods': 'POST', 'Access-Control-Allow-Headers': 'Authorization, Content-Type',
      'Access-Control-Allow-Private-Network': 'true' });
    response.end();
    return;
  }
  if (request.method !== 'POST') { reply(response, 405, { error: 'Use POST to send an email.' }); return; }
  const bearer = /^Bearer ([0-9a-f]{64})$/.exec(request.headers.authorization ?? '')?.[1];
  if (!bearer || !timingSafeEqual(Buffer.from(bearer), Buffer.from(token))) {
    response.setHeader('Connection', 'close');
    reply(response, 401, { error: 'The relay access token is invalid.' });
    return;
  }
  try {
    const state = await deliver(await messageFrom(request));
    reply(response, 200, { state });
  } catch (error) {
    if (!request.complete) response.setHeader('Connection', 'close');
    const expected = error instanceof RequestError;
    reply(response, expected ? error.status : 500, { error: expected ? error.message : 'The email relay could not save a receipt.' });
  }
});
server.listen(listenPort, '127.0.0.1', () => console.log('Quire email relay listening on http://127.0.0.1:' + server.address().port + '/send'));
