import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { readFile } from 'node:fs/promises';
import { createServer } from 'node:net';
import { test } from 'node:test';
import { expect } from '@playwright/test';
import JSZip from 'jszip';
import { preview } from 'vite';

const host = '127.0.0.1';
const elementKey = 'element-6066-11e4-a52e-4f735466cecf';

async function availablePort() {
  const socket = createServer().listen(0, host);
  await once(socket, 'listening');
  const { port } = socket.address();
  await new Promise((resolve, reject) => socket.close((error) => error ? reject(error) : resolve()));
  return port;
}

test('desktop Safari opens a template, plays an attachment, and exports a Word merge', { timeout: 120_000 }, async (t) => {
  const mediaEvents = [];
  const app = await preview({
    preview: { host, port: 0 },
    build: { outDir: process.env.QUIRE_SAFARI_DIST ?? 'dist' },
    plugins: [{
      name: 'record-safari-media-events',
      configurePreviewServer(server) {
        server.middlewares.use('/_safari_media_events', (request, response) => {
          request.on('data', (data) => {
            if (mediaEvents.length < 20) mediaEvents.push(String(data).slice(0, 400));
          });
          request.on('end', () => response.writeHead(204).end());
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
  async function click(selector) {
    const element = await command('POST', `${session}/element`, { using: 'css selector', value: selector });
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

  await command('POST', `${session}/url`, { url: origin });
  await expect.poll(() => read('#save-label')).toBe('Saved on this device');
  await click('#file-menu summary');
  await click('[data-action="templates"]');
  await click('[aria-labelledby="template-name-project-brief"]');
  await expect.poll(() => read('#doc-name', 'value')).toBe('Project brief');
  const page = '.document-editor:not(.staging) .superdoc-page';
  await expect.poll(() => read(page)).toContain('Milestones');

  await click('.quick-menu summary');
  await click('[data-action="attachments"]');
  await execute(() => {
    for (const event of ['loadstart', 'loadedmetadata', 'canplay', 'playing', 'error']) {
      document.addEventListener(event, ({ target }) => {
        if (target instanceof HTMLVideoElement && target.closest('#attachment-preview')) {
          navigator.sendBeacon('/_safari_media_events', JSON.stringify({ event, readyState: target.readyState,
            width: target.videoWidth, code: target.error?.code, message: target.error?.message }));
        }
      }, true);
    }
  });
  const video = Buffer.from(await readFile(new URL('./fixtures/test-video.webm.base64', import.meta.url), 'utf8'), 'base64');
  await supplyFile('input[aria-label="Select attachments"]', 'Briefing.webm', 'video/webm', video.toString('base64'));
  await expect.poll(() => read('#attachment-status')).toBe('Attachment added.');
  await expect.poll(() => execute(() => Boolean(document.querySelector('#attachment-preview video')))).toBe(true);
  await execute(() => {
    const player = document.querySelector('#attachment-preview video');
    // A WebDriver click gives play() the same user activation as the native controls.
    const play = document.createElement('button');
    play.type = 'button';
    play.id = 'safari-test-play';
    play.textContent = 'Play preview';
    play.addEventListener('click', () => {
      player.muted = true;
      player.play().catch((error) => { window.previewPlayError = String(error); });
    }, { once: true });
    player.before(play);
  });
  try {
    await expect.poll(() => read('video', 'videoWidth'), { timeout: 12_000 }).toBe(48);
    await click('#safari-test-play');
    await expect.poll(() => read('video', 'currentTime'), { timeout: 12_000 }).toBeGreaterThan(0.05);
  } catch (error) {
    t.diagnostic(`Safari media events ${mediaEvents.join(' ')}`);
    const media = await execute(() => {
      const player = document.querySelector('#attachment-preview video');
      return { readyState: player.readyState, networkState: player.networkState, width: player.videoWidth,
        supported: player.canPlayType('video/webm; codecs="vp8"'), code: player.error?.code, message: player.error?.message,
        playError: window.previewPlayError, status: document.querySelector('#attachment-preview-status').textContent };
    }).catch((diagnosticError) => ({ diagnosticError: diagnosticError.message }));
    t.diagnostic(`Safari media diagnostics ${JSON.stringify(media)}`);
    throw error;
  }
  await click('#attachment-done');

  await click(`${page} .superdoc-fragment`);
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await supplyFile('#merge-source', 'recipients.csv', 'text/csv', Buffer.from('First name,City\nAda,London').toString('base64'));
  await expect.poll(() => read('#merge-preview')).toContain('Ada');
  await click('#merge-insert');
  await expect.poll(() => read(page)).toContain('«First name»');

  // Capture the bytes at the browser download handoff without opening Safari's Downloads UI.
  await execute(() => {
    document.addEventListener('click', (event) => {
      const link = event.target.closest('a[download]');
      if (!link?.href.startsWith('blob:')) return;
      event.preventDefault();
      window.savedWordCopy = { href: link.href, name: link.download };
    }, { capture: true });
  });
  await click('.quick-menu summary');
  await click('[data-action="mail-merge"]');
  await click('#merge-one');
  await expect.poll(() => execute(() => window.savedWordCopy?.name)).toBe('Project brief - 1.docx');
  const exportBytes = await command('POST', `${session}/execute/async`, {
    script: `const done = arguments[arguments.length - 1];
      fetch(window.savedWordCopy.href).then((response) => response.arrayBuffer()).then(
        (bytes) => done([...new Uint8Array(bytes)]), (error) => done(String(error)));`, args: [],
  });
  assert(Array.isArray(exportBytes), `Could not read the Word export: ${exportBytes}`);
  const document = await JSZip.loadAsync(Uint8Array.from(exportBytes));
  const xml = await document.file('word/document.xml').async('string');
  assert.match(xml, /Milestones/);
  assert.match(xml, />Ada<\/w:t>/);
  assert.doesNotMatch(xml, /MERGEFIELD/);
  const [attachment] = document.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  assert.deepEqual(await attachment.async('nodebuffer'), video);
});
