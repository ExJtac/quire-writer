import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { expect } from '@playwright/test';
import JSZip from 'jszip';
import { preview } from 'vite';
import { macroDocumentMime, signedVbaFixture } from './fixtures/vba-project.ts';
import { startEmailFixture } from './fixtures/email-server.ts';
import { startServer, stopServer } from './fixtures/collaboration-server.ts';

const host = '127.0.0.1';
const elementKey = 'element-6066-11e4-a52e-4f735466cecf';
const controlsOnly = process.env.QUIRE_SAFARI_MEDIA_CONTROLS === '1';

function bindMediaControls(paths) {
  for (const path of paths) {
    const button = document.createElement('button');
    button.textContent = 'Play ' + path.slice(1);
    button.id = path.slice(1).replace('.', '-');
    document.body.append(button);
    button.addEventListener('click', () => {
      const report = (event, data) => fetch('/_safari_media_events', {
        method: 'POST', body: JSON.stringify({ control: path, event, ...data }),
      });
      void report('clicked', { activated: navigator.userActivation?.isActive });
      const video = document.createElement('video');
      video.muted = true;
      video.playsInline = true;
      video.width = 48;
      video.height = 32;
      document.body.append(video);
      video.src = '/_safari_media_control' + path;
      let rejection;
      video.play().catch((error) => { rejection = String(error); });
      setTimeout(() => {
        void report('result', { width: video.videoWidth, time: video.currentTime, state: video.readyState,
          code: video.error?.code, rejection });
        video.pause();
        video.remove();
      }, 2500);
    }, { once: true });
  }
}

async function availablePort() {
  const socket = createServer().listen(0, host);
  await once(socket, 'listening');
  const { port } = socket.address();
  await new Promise((resolve, reject) => socket.close((error) => error ? reject(error) : resolve()));
  return port;
}

const scenario = controlsOnly ? 'desktop Safari plays standalone HTTP media' :
  'desktop Safari tests templates, attachment playback, mail merge, and VBA source editing';
test(scenario, { timeout: 120_000 }, async (t) => {
  const mediaEvents = [];
  const controls = new Map();
  for (const [name, fixture, type] of [
    ['baseline.mp4', 'test-video-h264.mp4.base64', 'video/mp4'],
    ['finalized.webm', 'test-video-finalized.webm.base64', 'video/webm'],
    ['recording.webm', 'test-video.webm.base64', 'video/webm'],
  ]) {
    controls.set('/' + name, {
      type, bytes: Buffer.from(await readFile(new URL('./fixtures/' + fixture, import.meta.url), 'utf8'), 'base64'),
    });
  }
  const app = await preview({
    preview: { host, port: 0 },
    build: { outDir: process.env.QUIRE_SAFARI_DIST ?? 'dist' },
    plugins: [{
      name: 'record-safari-media-events',
      configurePreviewServer(server) {
        server.middlewares.use('/_safari_media_control', (request, response) => {
          if (request.url === '/') {
            response.writeHead(200, { 'Content-Type': 'text/html' }).end(
              `<!doctype html><title>Safari video control</title><body><script>
                (${bindMediaControls})(${JSON.stringify([...controls.keys()])});
              </script>`,
            );
            return;
          }
          const media = controls.get(request.url);
          if (!media) return response.writeHead(404).end();
          const range = /^bytes=(\d+)-(\d*)$/.exec(request.headers.range ?? '');
          const start = range ? Number(range[1]) : 0;
          const last = media.bytes.length - 1;
          const end = range?.[2] ? Math.min(last, Number(range[2])) : last;
          if (start > end) return response.writeHead(416, { 'Content-Range': `bytes */${media.bytes.length}` }).end();
          response.writeHead(range ? 206 : 200, {
            'Content-Type': media.type, 'Content-Length': end - start + 1, 'Accept-Ranges': 'bytes',
            ...(range && { 'Content-Range': `bytes ${start}-${end}/${media.bytes.length}` }),
          }).end(request.method === 'HEAD' ? undefined : media.bytes.subarray(start, end + 1));
        });
        server.middlewares.use('/_safari_media_events', (request, response) => {
          let body = '';
          request.on('data', (data) => { if (body.length < 1000) body += String(data).slice(0, 1000); });
          request.on('end', () => {
            if (mediaEvents.length < 30) {
              try { mediaEvents.push(JSON.parse(body)); } catch { mediaEvents.push({ invalid: body }); }
            }
            response.writeHead(204).end();
          });
        });
      },
    }],
  });
  t.after(() => app.close());
  const origin = `http://${host}:${app.httpServer.address().port}`;
  const driverPort = await availablePort();
  const driver = spawn('/usr/bin/safaridriver', ['--port', String(driverPort)], { stdio: 'inherit' });
  const driverExited = once(driver, 'close').catch((error) => error);
  let session;

  async function command(method, path, body, timeout = 30_000) {
    const response = await fetch(`http://${host}:${driverPort}${path}`, {
      method, headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body), signal: AbortSignal.timeout(timeout),
    }).catch((cause) => { throw new Error(`SafariDriver ${method} ${path} failed: ${cause.message}`, { cause }); });
    const { value } = await response.json();
    if (!response.ok) throw new Error(`${method} ${path}: ${value?.message ?? response.status}`);
    return value;
  }

  t.after(async () => {
    try {
      if (session) await command('DELETE', session, undefined, 5_000);
    } finally {
      driver.kill();
      await driverExited;
    }
  });

  await expect.poll(async () => {
    assert.equal(driver.exitCode, null, 'SafariDriver exited before accepting a session');
    return (await command('GET', '/status', undefined, 1_000).catch(() => null))?.ready;
  }, { timeout: 10_000, message: 'SafariDriver should accept a new session' }).toBe(true);
  const { sessionId, capabilities } = await command('POST', '/session', { capabilities: { alwaysMatch: { browserName: 'safari' } } });
  assert(sessionId, 'SafariDriver did not return a session ID');
  session = `/session/${sessionId}`;
  assert.equal(capabilities.browserName.toLowerCase(), 'safari');
  t.diagnostic(`Safari ${capabilities.browserVersion} on ${capabilities.platformName}`);

  const execute = (fn, ...args) => command('POST', `${session}/execute/sync`, { script: `return (${fn})(...arguments);`, args });
  const read = (selector, property = 'textContent') => execute((selector, property) => document.querySelector(selector)?.[property], selector, property);
  async function click(selector, using = 'css selector') {
    const element = await command('POST', `${session}/element`, { using, value: selector });
    await command('POST', `${session}/element/${element[elementKey]}/click`, {})
      .catch((cause) => { throw new Error(`Could not click ${selector}: ${cause.message}`, { cause }); });
  }
  async function supplyFile(selector, name, type, base64) {
    await execute((selector, name, type, base64) => {
      const input = document.querySelector(selector);
      const transfer = new DataTransfer();
      transfer.items.add(new File([Uint8Array.from(atob(base64), (character) => character.charCodeAt(0))], name, { type }));
      input.files = transfer.files;
      input.dispatchEvent(new Event('change', { bubbles: true }));
    }, selector, name, type, base64);
  }

  if (controlsOnly) {
    await command('POST', `${session}/url`, { url: `${origin}/_safari_media_control/` });
    try {
      for (const path of controls.keys()) {
        await click('#' + path.slice(1).replace('.', '-'));
        await expect.poll(() => mediaEvents.some(({ control, event }) => control === path && event === 'result'),
          { timeout: 12_000, message: `Safari should report playback for standalone ${path}` }).toBe(true);
      }
    } finally {
      t.diagnostic(`Safari independent HTTP controls ${JSON.stringify(mediaEvents)}`);
    }
    for (const result of mediaEvents.filter(({ event }) => event === 'result')) {
      assert(result.width === 48 && result.time > 0.05, `Safari could not play standalone ${result.control}`);
    }
    return;
  }

  await command('POST', `${session}/url`, { url: origin });
  try {
    await expect.poll(() => read('#save-label')).toBe('Saved on this device');
  } catch (error) {
    t.diagnostic(`Safari workspace startup: ${JSON.stringify(await execute(() => ({
      notice: document.querySelector('#notice')?.textContent,
      editorMounted: !!document.querySelector('.document-editor'),
      fonts: document.fonts.status,
      popover: typeof HTMLElement.prototype.showPopover,
    })))}`);
    throw error;
  }
  await click('#file-menu summary');
  await click('[data-action="templates"]');
  await click('[aria-labelledby="template-name-project-brief"]');
  await expect.poll(() => read('#doc-name', 'value')).toBe('Project brief');
  const page = '.document-editor:not(.staging) .superdoc-page';
  await expect.poll(() => read(page)).toContain('Milestones');

  await click("//*[contains(@class, 'superdoc-page')]//*[contains(@class, 'superdoc-text-run') and contains(., 'the outcome it will deliver')]", 'xpath');
  await click('.quick-menu summary');
  await click('[data-action="attachments"]');
  await execute(() => {
    const report = (data) => navigator.sendBeacon('/_safari_media_events', JSON.stringify(data));
    if (typeof MediaSource !== 'undefined') {
      const addSourceBuffer = MediaSource.prototype.addSourceBuffer;
      MediaSource.prototype.addSourceBuffer = function (type) {
        report({ event: 'sourcebuffer', type });
        return addSourceBuffer.call(this, type);
      };
    }
    for (const event of ['loadstart', 'loadedmetadata', 'playing', 'timeupdate', 'error']) {
      document.addEventListener(event, ({ target }) => {
        if (!(target instanceof HTMLVideoElement)) return;
        const surface = target.closest('#attachment-preview, #document-media-player')?.id;
        if (!surface) return;
        report({ event, surface, width: target.videoWidth, time: target.currentTime, code: target.error?.code, message: target.error?.message });
      }, true);
    }
    document.addEventListener('click', (event) => {
      const video = event.target.closest('#attachment-preview video, #document-media-player video');
      if (!video || !event.isTrusted) return;
      event.preventDefault();
      report({ event: 'play-click', activated: navigator.userActivation?.isActive });
      video.play().catch((error) => report({ event: 'play-rejected', message: String(error) }));
    }, true);
  });
  const video = controls.get('/recording.webm').bytes;
  try {
    await supplyFile('input[aria-label="Select attachments"]', 'Briefing.webm', 'video/webm', video.toString('base64'));
    await expect.poll(() => mediaEvents.some(({ event, width }) => event === 'loadedmetadata' && width === 48),
      { timeout: 12_000, message: 'Safari should read the attached WebM video dimensions' }).toBe(true);
    await click('#attachment-preview video');
    await expect.poll(() => mediaEvents.some(({ event, width, time }) => event === 'timeupdate' && width === 48 && time > 0.05),
      { timeout: 12_000, message: 'Safari should decode and play the original WebM attachment' }).toBe(true);
    await expect.poll(() => read('#attachment-status')).toBe('Attachment added.');
    await click('#attachment-insert-media');
    const link = `${page} a[href^="https://quire.invalid/attachment/"]`;
    await expect.poll(() => execute((selector) => Array.from(document.querySelectorAll(selector),
      (fragment) => fragment.textContent).join(''), link)).toBe('Play Briefing.webm');
    await click(link);
    await expect.poll(() => read('#document-media-player video', 'videoWidth'),
      { timeout: 12_000, message: 'Safari should load the linked video in the document' }).toBe(48);
    await click('#document-media-player video');
    await expect.poll(() => mediaEvents.some(({ event, surface, width, time }) =>
      event === 'timeupdate' && surface === 'document-media-player' && width === 48 && time > 0.05),
      { timeout: 12_000, message: 'Safari should play the WebM from its document link' }).toBe(true);
    await click('#document-media-close');
  } catch (error) {
    t.diagnostic(`Safari media events ${JSON.stringify(mediaEvents)}`);
    throw error;
  }

  await click(`${page} .superdoc-fragment`);
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await supplyFile('#merge-source', 'recipients.csv', 'text/csv', Buffer.from('First name,City,SKU,Postal\nAda,London,490123456789,1540031A2-3').toString('base64'));
  await expect.poll(() => read('#merge-preview')).toContain('Ada');
  await click('#merge-insert');
  await expect.poll(() => read(page)).toContain('«First name»');

  // Capture the bytes at the browser download handoff without opening Safari's Downloads UI.
  await execute(() => {
    document.addEventListener('click', (event) => {
      const link = event.target.closest('a[download]');
      if (!link?.href.startsWith('blob:')) return;
      event.preventDefault();
      const copy = { name: link.download };
      window.savedWordCopy = copy;
      fetch(link.href).then((response) => response.arrayBuffer()).then(
        (bytes) => { copy.bytes = [...new Uint8Array(bytes)]; },
        (error) => { copy.error = String(error); },
      );
    }, { capture: true });
  });
  async function downloadBytes(expectedName, timeout) {
    await expect.poll(() => execute(() => window.savedWordCopy?.name), { timeout }).toBe(expectedName);
    await expect.poll(() => execute(() => Boolean(window.savedWordCopy?.bytes || window.savedWordCopy?.error))).toBe(true);
    const { bytes, error } = await execute(() => window.savedWordCopy);
    assert(Array.isArray(bytes), `Could not read the Word export: ${error}`);
    return Uint8Array.from(bytes);
  }
  const wordDownload = async (name) => JSZip.loadAsync(await downloadBytes(name));
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await click('#merge-one');
  const document = await wordDownload('Project brief - 1.docx');
  const xml = await document.file('word/document.xml').async('string');
  assert.match(xml, /Milestones/);
  assert.match(xml, />Ada<\/w:t>/);
  assert.doesNotMatch(xml, /MERGEFIELD/);
  const [attachment] = document.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  assert.deepEqual(await attachment.async('nodebuffer'), video);

  await click('#merge-labels > summary');
  await expect.poll(() => read('#label-preview', 'value')).toContain('Ada');
  await click('#label-sheets');
  const labels = await wordDownload('Mailing labels.docx');
  const labelXml = await labels.file('word/document.xml').async('string');
  assert.match(labelXml, /<w:tblLayout w:type="fixed"\/>/);
  assert.match(labelXml, /Ada[\s\S]*London/);
  await click('#merge-envelopes > summary');
  await execute(() => {
    const stock = document.querySelector('#envelope-stock');
    stock.value = 'dl';
    stock.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await expect.poll(() => read('#envelope-preview-delivery')).toContain('Ada');
  await click('#envelope-selected');
  const envelope = await wordDownload('Mailing envelope.docx');
  const envelopeXml = await envelope.file('word/document.xml').async('string');
  assert.match(envelopeXml, /<w:pgSz w:w="12472" w:h="6236" w:orient="landscape" w:code="27"\/>/);
  assert.match(envelopeXml, /Ada[\s\S]*London/);
  await click('#merge-directory > summary');
  await click('#directory-save');
  const directory = await wordDownload('Project brief - directory.docx');
  const directoryXml = await directory.file('word/document.xml').async('string');
  assert.match(directoryXml, /Milestones/);
  assert.match(directoryXml, />Ada<\/w:t>/);
  assert.doesNotMatch(directoryXml, /MERGEFIELD/);
  const [directoryAttachment] = directory.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  assert.deepEqual(await directoryAttachment.async('nodebuffer'), video);
  await click('#merge-close');

  await click(`${page} .superdoc-fragment`);
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await click('#merge-barcode > summary');
  await click('#barcode-insert');
  await expect.poll(() => read(page)).toContain('«Barcode: First name»');
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  for (const [column, type] of [['SKU', 'EAN13'], ['Postal', 'JPPOST']]) {
    await execute((column, type) => {
      document.querySelector('#merge-barcode').open = true;
      document.querySelector('#barcode-column').value = column;
      document.querySelector('#barcode-type').value = type;
    }, column, type);
    await click('#barcode-insert');
    await expect.poll(() => read(page)).toContain(`«Barcode: ${column}»`);
    await click('.quick-menu summary');
    await click('[data-action="mail-merge"]');
  }
  await execute(() => { window.savedWordCopy = undefined; });
  await click('#merge-one');
  const barcodeDocument = await wordDownload('Project brief - 1.docx');
  const barcodeXml = await barcodeDocument.file('word/document.xml').async('string');
  assert.match(barcodeXml, /DISPLAYBARCODE "Ada" QR/);
  assert.match(barcodeXml, /DISPLAYBARCODE "490123456789" EAN13/);
  assert.match(barcodeXml, /DISPLAYBARCODE "1540031A2-3" JPPOST/);
  assert.equal(barcodeDocument.file(/^word\/media\/quire-barcode-[^/]+\.png$/).length, 3);
  await click('#merge-close');

  await click(`${page} .superdoc-fragment`);
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await click('#merge-prompts > summary');
  await execute(() => { document.querySelector('#merge-prompt-text').value = 'What is the meeting room?'; });
  await click('#merge-prompt-insert');
  await expect.poll(() => read(page)).toContain('«Fill in»');
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await execute(() => { window.savedWordCopy = undefined; });
  await click('#merge-one');
  await expect.poll(() => read('#merge-answer-question')).toBe('What is the meeting room?');
  await execute(() => { document.querySelector('#merge-answer-value').value = 'Conference room A'; });
  await click('#merge-answer-dialog button[value="continue"]');
  const prompted = await wordDownload('Project brief - 1.docx');
  const promptedXml = await prompted.file('word/document.xml').async('string');
  assert.match(promptedXml, /Conference room A/);
  assert.match(promptedXml, />Ada<\/w:t>/);
  assert.doesNotMatch(promptedXml, /FILLIN/);
  await click('#merge-close');

  const fixture = await signedVbaFixture(labels);
  await supplyFile('#file-input', 'Macro review.docm', macroDocumentMime, await labels.generateAsync({ type: 'base64' }));
  await expect.poll(() => read('#doc-name', 'value')).toBe('Macro review');
  await click('#file-menu summary');
  await click('[data-action="inspect-vba"]');
  await expect.poll(() => read('#vba-source')).toContain('Welcome, Zoë');
  await click('#vba-edit');
  await execute(() => {
    const editor = document.querySelector('#vba-source-edit');
    editor.value = editor.value.replace('Welcome, Zoë', 'Reviewed by Noël');
  });
  await click('#vba-apply');
  await expect.poll(() => read('#vba-status')).toBe('VBA source applied to this draft. Stored signatures were removed.');
  await click('#vba-add');
  await execute(() => {
    document.querySelector('#vba-new-name').value = 'SafariTools';
    document.querySelector('#vba-source-edit').value = 'Option Explicit\nSub Stamp()\n Do\n  ActiveDocument.Content.InsertAfter " Safari macro stamp."\n  Exit Do\n Loop\nEnd Sub';
  });
  await click('#vba-apply');
  await expect.poll(() => read('#vba-status')).toBe('VBA module added to this draft.');
  await expect.poll(() => read('#vba-source')).toContain('Attribute VB_Name = "SafariTools"');
  await click('#vba-compile');
  await click('#vba-run');
  await expect.poll(() => read('#vba-preview')).toContain('Safari macro stamp.');
  await click('#vba-commit');
  await expect.poll(() => read('#vba-status')).toBe('Macro changes applied to the document.');
  await click('#vba-done');
  await expect.poll(() => read('#save-label')).toBe('Saved on this device');
  await click('#file-menu summary');
  await click('[data-action="save-macro"]');
  const exported = await wordDownload('Macro review.docm');
  assert.doesNotMatch(await exported.file(fixture.relationships).async('string'), /vbaProjectSignature/);
  assert.match(await exported.file('word/document.xml').async('string'), /Safari macro stamp\./);
  await supplyFile('#file-input', 'Reopened macro.docm', macroDocumentMime, await exported.generateAsync({ type: 'base64' }));
  await expect.poll(() => read('#doc-name', 'value')).toBe('Reopened macro');
  await click('#file-menu summary');
  await click('[data-action="inspect-vba"]');
  await expect.poll(() => read('#vba-source')).toContain('Reviewed by Noël');
  await click('#vba-done');

  for (const part of directory.file(/^(?:word\/[^/]+\.xml|.*\.rels)$/)) {
    const source = await part.async('string');
    directory.file(part.name, source
      .replaceAll('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main')
      .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships'));
  }
  await supplyFile('#file-input', 'Strict directory.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    await directory.generateAsync({ type: 'base64' }));
  await expect.poll(() => read('#doc-name', 'value')).toBe('Strict directory');
  await expect.poll(() => read(page)).toContain('Milestones');
  await click('[aria-label="Save DOCX"]');
  const strictCopy = await wordDownload('Strict directory.docx');
  assert.match(await strictCopy.file('word/document.xml').async('string'), /xmlns:w="http:\/\/schemas.openxmlformats.org\/wordprocessingml\/2006\/main"/);

  const encrypted = await readFile(new URL('./fixtures/password-protected.docx.base64', import.meta.url), 'utf8');
  await supplyFile('#file-input', 'Protected sample.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    encrypted.replace(/\s/g, ''));
  await expect.poll(() => read('#word-password-name')).toBe('Protected sample.docx');
  await execute(() => { document.querySelector('#word-password-value').value = 'Quire fixture 2026!'; });
  await click('#word-password-unlock');
  await expect.poll(() => read('#doc-name', 'value'), { timeout: 40_000 }).toBe('Protected sample');
  await expect.poll(() => read(page)).toContain('Quire password test document');
  await click('#file-menu summary');
  await click('[data-action="save-protected"]');
  await execute(() => {
    document.querySelector('#word-protect-password').value = 'New Safari password';
    document.querySelector('#word-protect-confirm').value = 'New Safari password';
    window.savedWordCopy = undefined;
  });
  await click('#word-protect button[type="submit"]');
  const protectedCopy = Buffer.from(await downloadBytes('Protected sample.docx', 30_000));
  assert.deepEqual(protectedCopy.subarray(0, 8), Buffer.from('d0cf11e0a1b11ae1', 'hex'));
  await supplyFile('#file-input', 'Protected readback.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    protectedCopy.toString('base64'));
  await expect.poll(() => read('#word-password-name')).toBe('Protected readback.docx');
  await execute(() => { document.querySelector('#word-password-value').value = 'New Safari password'; });
  await click('#word-password-unlock');
  await expect.poll(() => read('#doc-name', 'value'), { timeout: 40_000 }).toBe('Protected readback');
  await expect.poll(() => read(page)).toContain('Quire password test document');

  const receipts = await mkdtemp(join(tmpdir(), 'quire-safari-email-'));
  t.after(() => rm(receipts, { recursive: true, force: true }));
  const relay = await startEmailFixture(receipts, origin);
  t.after(() => relay.close());
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await supplyFile('#merge-source', 'email.csv', 'text/csv', Buffer.from('Name,Email\nAda,ada@example.test').toString('base64'));
  await click('#merge-email > summary');
  await execute(() => { document.querySelector('#email-subject').value = 'Note for {{Name}}'; });
  await click('#email-prepare');
  await expect.poll(() => read('#email-body-preview')).toContain('Quire password test document');
  await execute((endpoint, token) => {
    document.querySelector('#email-relay').value = endpoint;
    document.querySelector('#email-token').value = token;
  }, relay.endpoint, relay.token);
  await click('#email-send');
  await expect.poll(() => read('#email-progress')).toContain('1 accepted');
  assert.deepEqual(relay.received.map(({ recipients }) => recipients), [['ada@example.test']]);
  assert.match(relay.received[0].raw, /Subject: Note for Ada/);
  await click('#merge-close');

  const rooms = await mkdtemp(join(tmpdir(), 'quire-safari-viewer-'));
  let server;
  t.after(async () => {
    await stopServer(server);
    await rm(rooms, { recursive: true, force: true });
  });
  server = await startServer(rooms);
  await click('#file-menu summary');
  await click('[data-action="coauthor"]');
  await execute((address) => { document.querySelector('#coauthor-server').value = address; }, server.address);
  await click('[data-action="coauthor-start"]');
  await expect.poll(() => read('#coauthor-invite', 'value')).toContain('#quire=');
  await click('[data-action="coauthor-make-comment"]');
  await expect.poll(() => read('#coauthor-comment-invite', 'value')).toContain('#quire-comment=');
  const commenter = await read('#coauthor-comment-invite', 'value');
  await click('[data-action="coauthor-make-view"]');
  await expect.poll(() => read('#coauthor-view-invite', 'value')).toContain('#quire-view=');
  const view = await read('#coauthor-view-invite', 'value');
  await click('[data-action="coauthor-leave"]');
  await expect.poll(() => read('#notice')).toContain('Left the shared session.');
  await click('#file-menu summary');
  await click('[data-action="coauthor"]');
  await execute((invitation) => { document.querySelector('#coauthor-join').value = invitation; }, view);
  await click('[data-action="coauthor-join"]');
  await expect.poll(() => read('#notice')).toBe('Joined the shared document with view-only access.');
  assert.equal(await execute(() => document.querySelector('[aria-label="Document mode"]').disabled), true);
  await expect.poll(() => read(page)).toContain('Quire password test document');
  await click('#file-menu summary');
  await click('[data-action="coauthor"]');
  await click('[data-action="coauthor-leave"]');
  await expect.poll(() => read('#notice')).toContain('Left the shared session.');
  await click('#file-menu summary');
  await click('[data-action="coauthor"]');
  await execute((invitation) => { document.querySelector('#coauthor-join').value = invitation; }, commenter);
  await click('[data-action="coauthor-join"]');
  await expect.poll(() => read('#notice')).toBe('Joined the shared document with commenting access.');
  assert.equal(await execute(() => document.querySelector('[aria-label="Document mode"]').disabled), true);
  await click('.quick-menu summary');
  await click('[data-action="shared-review"]');
  await execute(() => {
    document.querySelector('#review-author').value = 'Safari reviewer';
    document.querySelector('#review-text').value = 'Review confirmed in Safari.';
  });
  await click('#review-form button[type="submit"]');
  await expect.poll(() => read('#review-status')).toBe('Comment posted.');
  await expect.poll(() => read('#review-comments')).toContain('Review confirmed in Safari.');
  await click('#review-done');
});
