import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { expect, test, type Download, type Page, type TestInfo } from '@playwright/test';
import JSZip from 'jszip';

async function waitForDraft(page: Page): Promise<void> {
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
}

async function attachments(page: Page) {
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
  return page.getByRole('dialog', { name: 'Document attachments' });
}

async function fileMenu(page: Page, action: string): Promise<void> {
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: action, exact: true }).click();
}

async function downloadBytes(download: Download, info: TestInfo): Promise<Buffer> {
  const path = info.outputPath(download.suggestedFilename());
  await download.saveAs(path);
  return readFile(path);
}

test('plays an attached video and carries exact file bytes with the DOCX across profiles', async ({ page, browser }, info) => {
  const clip = Buffer.from(await readFile(new URL('./fixtures/test-video.webm.base64', import.meta.url), 'utf8'), 'base64');
  const notes = Buffer.from('First line\nField notes\u0000\n');
  const picture = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aFCgAAAAASUVORK5CYII=', 'base64');
  const payloads = [
    { name: 'walkthrough.webm', mimeType: 'video/webm', buffer: clip },
    { name: 'field-notes.bin', mimeType: 'application/octet-stream', buffer: notes },
    { name: 'photo.png', mimeType: 'image/png', buffer: picture },
  ];

  await page.goto('/');
  await waitForDraft(page);
  const dialog = await attachments(page);
  await expect(dialog.getByText('This document has no attachments.')).toBeVisible();
  await dialog.getByLabel('Select attachments').setInputFiles(payloads);
  await expect(dialog.locator('#attachment-status')).toHaveText('Attachments added.');
  const video = dialog.locator('video');
  // A generated silent VP8 clip makes the playback assertion independent of audio hardware.
  await expect.poll(() => video.evaluate((player: HTMLVideoElement) => player.videoWidth)).toBe(48);
  await video.evaluate((player: HTMLVideoElement) => {
    player.muted = true;
    void player.play();
  });
  await expect.poll(() => video.evaluate((player: HTMLVideoElement) => player.currentTime)).toBeGreaterThan(0.05);
  await dialog.getByRole('button', { name: 'photo.png', exact: true }).click();
  await expect.poll(() => dialog.getByRole('img', { name: 'photo.png' }).evaluate((image: HTMLImageElement) => image.naturalWidth)).toBe(1);

  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  await expect(page.locator('#attachment-count')).toHaveText('3');
  await page.reload();
  await waitForDraft(page);
  await page.getByLabel('Document mode').selectOption('viewing');
  await attachments(page);
  await expect(dialog.getByRole('button', { name: 'Attach files…' })).toBeDisabled();
  await expect(dialog.getByRole('button', { name: 'Remove attachment' })).toBeDisabled();
  await dialog.getByRole('button', { name: 'field-notes.bin', exact: true }).click();
  await expect(dialog.getByText('Download this file to open it.')).toBeVisible();
  const downloadingNotes = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download attachment' }).click();
  const notesDownload = await downloadingNotes;
  expect(notesDownload.suggestedFilename()).toBe('field-notes.bin');
  expect(await downloadBytes(notesDownload, info)).toEqual(notes);
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();

  const downloadingDocx = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save DOCX', exact: true }).click();
  const file = info.outputPath('with-attachments.docx');
  await (await downloadingDocx).saveAs(file);
  const zip = await JSZip.loadAsync(await readFile(file));
  const index = await zip.file('customXml/quire-attachments.xml')!.async('string');
  const entries = zip.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  expect(entries).toHaveLength(payloads.length);
  for (const [position, payload] of payloads.entries()) {
    expect(index).toContain(createHash('sha256').update(payload.buffer).digest('hex'));
    expect(index).toContain(payload.name);
    expect(await entries[position].async('nodebuffer')).toEqual(payload.buffer);
  }
  expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).toContain('../customXml/quire-attachments.xml');

  const recipient = await browser.newContext();
  try {
    const received = await recipient.newPage();
    await received.goto(page.url());
    await waitForDraft(received);
    await received.locator('#file-input').setInputFiles(file);
    await expect(received.getByRole('textbox', { name: 'Document name' })).toHaveValue('with-attachments');
    const reopened = await attachments(received);
    await expect(reopened.getByRole('button', { name: 'field-notes.bin', exact: true })).toBeVisible();
    await expect.poll(() => reopened.locator('video').evaluate((player: HTMLVideoElement) => player.videoWidth)).toBe(48);
    await reopened.getByRole('button', { name: 'Done', exact: true }).click();

    const changed = Buffer.from(clip);
    changed[0] ^= 1;
    zip.file(entries[0].name, changed);
    await received.locator('#file-input').setInputFiles({
      name: 'Damaged export.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: await zip.generateAsync({ type: 'nodebuffer' }),
    });
    await expect(received.locator('#notice')).toContainText('damaged attachment “walkthrough.webm”');
    await expect(received.getByRole('textbox', { name: 'Document name' })).toHaveValue('with-attachments');
  } finally {
    await recipient.close();
  }
});

test('plays media from a body link and preserves it when reopening the Word file', async ({ page, browser }, info) => {
  const clip = Buffer.from(await readFile(new URL('./fixtures/test-video.webm.base64', import.meta.url), 'utf8'), 'base64');
  const clipName = 'Walkthrough.webm';
  const player = page.getByRole('region', { name: 'Document media' });
  const mediaLink = '.superdoc-page a[href^="https://quire.invalid/attachment/"]';
  await page.goto('/');
  await waitForDraft(page);

  const heading = page.locator('.superdoc-page').getByText('Welcome to Quire.', { exact: true }).first();
  await heading.click({ position: { x: 2, y: 6 } });
  await page.keyboard.press('Home');
  const panel = await attachments(page);
  await panel.getByLabel('Select attachments').setInputFiles({ name: clipName, mimeType: 'video/webm', buffer: clip });
  await expect(panel.locator('#attachment-status')).toHaveText('Attachment added.');
  await panel.getByRole('button', { name: 'Insert media link' }).click();
  await expect(panel).toBeHidden();
  const links = page.locator(mediaLink);
  // The visual layout can paint one Word hyperlink as several runs.
  await expect.poll(async () => (await links.allTextContents()).join('')).toBe('Play ' + clipName);
  const href = await links.first().getAttribute('href');
  expect(href).toMatch(/^https:\/\/quire\.invalid\/attachment\/[0-9a-f-]+$/);
  expect(await links.evaluateAll((fragments) => [...new Set(fragments.map((link) => link.getAttribute('href')))])).toEqual([href]);
  expect(await links.evaluateAll((fragments) => [...new Set(fragments.map((link) => link.getAttribute('target')))])).toEqual(['_self']);
  await links.last().click();
  await expect(player).toBeVisible();
  const video = player.locator('video');
  await expect.poll(() => video.evaluate((element: HTMLVideoElement) => element.videoWidth)).toBe(48);
  await video.evaluate((element: HTMLVideoElement) => { element.muted = true; void element.play(); });
  await expect.poll(() => video.evaluate((element: HTMLVideoElement) => element.currentTime)).toBeGreaterThan(0.05);
  await player.getByRole('button', { name: 'Close player' }).click();
  await expect(player).toBeHidden();
  await expect(video).toHaveCount(0);

  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save DOCX', exact: true }).click();
  const path = info.outputPath('linked-media.docx');
  await (await downloading).saveAs(path);
  const zip = await JSZip.loadAsync(await readFile(path));
  const body = await zip.file('word/document.xml')!.async('string');
  const firstParagraph = body.match(/<w:p(?:>|\s)[\s\S]*?<\/w:p>/)?.[0];
  expect(firstParagraph).toContain('Welcome to Quire.');
  expect(firstParagraph).toContain('Play ' + clipName);
  expect(firstParagraph).toContain('<w:hyperlink');
  const relations = await zip.file('word/_rels/document.xml.rels')!.async('string');
  expect(relations).toContain('Target="' + href + '"');
  const embedded = zip.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  expect(embedded).toHaveLength(1);
  expect(await embedded[0].async('nodebuffer')).toEqual(clip);

  const receiver = await browser.newContext();
  try {
    const received = await receiver.newPage();
    await received.goto(page.url());
    await waitForDraft(received);
    await received.locator('#file-input').setInputFiles(path);
    await expect(received.getByRole('textbox', { name: 'Document name' })).toHaveValue('linked-media');
    await received.getByLabel('Document mode').selectOption('viewing');
    await received.locator(mediaLink).first().press('Enter');
    const restored = received.getByRole('region', { name: 'Document media' });
    await expect.poll(() => restored.locator('video').evaluate((element: HTMLVideoElement) => element.videoWidth)).toBe(48);
    await received.keyboard.press('Escape');
    await expect(restored).toBeHidden();

    await received.getByLabel('Document mode').selectOption('editing');
    const receivedAttachments = await attachments(received);
    await receivedAttachments.getByRole('button', { name: 'Remove attachment' }).click();
    await expect(receivedAttachments.locator('#attachment-status')).toHaveText('Attachment removed.');
    await receivedAttachments.getByRole('button', { name: 'Done', exact: true }).click();
    await received.locator(mediaLink).last().click();
    await expect(restored.getByRole('status')).toHaveText('The media attachment is unavailable in this document.');
    expect(receiver.pages()).toHaveLength(1);
  } finally {
    await receiver.close();
  }
});

test('plays a WAV attachment from its document link', async ({ page }) => {
  // One second of generated PCM silence avoids an external audio fixture.
  const sampleRate = 8_000;
  const wav = Buffer.alloc(44 + sampleRate, 128);
  wav.write('RIFF', 0);
  wav.writeUInt32LE(wav.length - 8, 4);
  wav.write('WAVEfmt ', 8);
  wav.writeUInt32LE(16, 16);
  wav.writeUInt16LE(1, 20);
  wav.writeUInt16LE(1, 22);
  wav.writeUInt32LE(sampleRate, 24);
  wav.writeUInt32LE(sampleRate, 28);
  wav.writeUInt16LE(1, 32);
  wav.writeUInt16LE(8, 34);
  wav.write('data', 36);
  wav.writeUInt32LE(sampleRate, 40);

  await page.goto('/');
  await waitForDraft(page);
  const heading = page.locator('.superdoc-page').getByText('Welcome to Quire.', { exact: true }).first();
  await heading.click({ position: { x: 2, y: 6 } });
  await page.keyboard.press('Home');
  const panel = await attachments(page);
  await panel.getByLabel('Select attachments').setInputFiles({ name: 'Audio.wav', mimeType: 'audio/wav', buffer: wav });
  await expect(panel.locator('#attachment-status')).toHaveText('Attachment added.');
  await panel.getByRole('button', { name: 'Insert media link' }).click();
  await page.locator('.superdoc-page a[href^="https://quire.invalid/attachment/"]').last().click();
  const audio = page.getByRole('region', { name: 'Document media' }).locator('audio');
  await expect.poll(() => audio.evaluate((element: HTMLAudioElement) => element.duration)).toBe(1);
  await audio.evaluate((element: HTMLAudioElement) => { element.muted = true; void element.play(); });
  await expect.poll(() => audio.evaluate((element: HTMLAudioElement) => element.currentTime)).toBeGreaterThan(0.05);
});

test('retains duplicate content across saved versions and removes the active reference', async ({ page }, info) => {
  await page.goto('/');
  await waitForDraft(page);
  const dialog = await attachments(page);
  const bytes = Buffer.from('one original payload');
  await dialog.getByLabel('Select attachments').setInputFiles([
    { name: 'original.txt', mimeType: 'text/plain', buffer: bytes },
    { name: 'duplicate.txt', mimeType: 'text/plain', buffer: bytes },
  ]);
  await expect(dialog.locator('#attachment-status')).toHaveText('Attachments added.');
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  await fileMenu(page, 'Save a version');
  await expect(page.locator('#notice')).toHaveText('Version saved on this device.');
  await attachments(page);
  const remove = dialog.getByRole('button', { name: 'Remove attachment' });
  await remove.click();
  await expect(dialog.locator('#attachment-list button')).toHaveCount(1);
  await remove.click();
  await expect(dialog.getByText('This document has no attachments.')).toBeVisible();
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  await expect(page.locator('#attachment-count')).toBeHidden();

  await fileMenu(page, 'Version history…');
  await page.getByRole('button', { name: 'Open as copy' }).click();
  await waitForDraft(page);
  await attachments(page);
  await expect(dialog.locator('#attachment-list button')).toHaveCount(2);
  await dialog.getByRole('button', { name: 'original.txt', exact: true }).click();
  const downloading = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download attachment' }).click();
  expect(await downloadBytes(await downloading, info)).toEqual(bytes);
});

test('can duplicate an older tab after another tab removes the last attachment reference', async ({ page, context }, info) => {
  await page.goto('/');
  await waitForDraft(page);
  const first = await attachments(page);
  const bytes = Buffer.from('Attachment on the earlier local draft.');
  await first.getByLabel('Select attachments').setInputFiles({ name: 'earlier.txt', mimeType: 'text/plain', buffer: bytes });
  await expect(first.locator('#attachment-status')).toHaveText('Attachment added.');
  await first.getByRole('button', { name: 'Done', exact: true }).click();

  const other = await context.newPage();
  await other.goto(page.url());
  await waitForDraft(other);
  await expect(other.locator('#attachment-count')).toHaveText('1');

  await attachments(page);
  await first.getByRole('button', { name: 'Remove attachment' }).click();
  await expect(first.getByText('This document has no attachments.')).toBeVisible();
  await first.getByRole('button', { name: 'Done', exact: true }).click();

  await fileMenu(other, 'Duplicate local draft');
  await expect(other.getByRole('textbox', { name: 'Document name' })).toHaveValue('Welcome to Quire copy');
  await other.reload();
  await waitForDraft(other);
  const copy = await attachments(other);
  await expect(copy.getByRole('button', { name: 'earlier.txt', exact: true })).toBeVisible();
  const downloading = other.waitForEvent('download');
  await copy.getByRole('button', { name: 'Download attachment' }).click();
  expect(await downloadBytes(await downloading, info)).toEqual(bytes);
});

test('accepts a dropped audio file and rejects an over-limit selection as a batch', async ({ page }, info) => {
  await page.goto('/');
  await waitForDraft(page);
  const dialog = await attachments(page);
  await dialog.getByLabel('Select attachments').setInputFiles(Array.from({ length: 33 }, (_, index) => ({
    name: `${index}.txt`, mimeType: 'text/plain', buffer: Buffer.alloc(0),
  })));
  await expect(dialog.locator('#attachment-status')).toHaveText('A document can hold up to 32 attachments.');
  await expect(dialog.getByText('This document has no attachments.')).toBeVisible();

  const audio = Buffer.alloc(44 + 8000);
  audio.write('RIFF');
  audio.writeUInt32LE(audio.length - 8, 4);
  audio.write('WAVEfmt ', 8);
  audio.writeUInt32LE(16, 16);
  audio.writeUInt16LE(1, 20); // Linear PCM, mono, 8 kHz, unsigned 8-bit samples.
  audio.writeUInt16LE(1, 22);
  audio.writeUInt32LE(8000, 24);
  audio.writeUInt32LE(8000, 28);
  audio.writeUInt16LE(1, 32);
  audio.writeUInt16LE(8, 34);
  audio.write('data', 36);
  audio.writeUInt32LE(8000, 40);
  audio.fill(128, 44);
  await dialog.evaluate((element, bytes) => {
    const dataTransfer = new DataTransfer();
    dataTransfer.items.add(new File([Uint8Array.from(bytes)], 'audio.wav', { type: 'audio/wav' }));
    dataTransfer.items.add(new File([], 'empty.txt', { type: 'text/plain' }));
    element.dispatchEvent(new DragEvent('drop', { dataTransfer, bubbles: true, cancelable: true }));
  }, [...audio]);
  await expect(dialog.locator('#attachment-status')).toHaveText('Attachments added.');
  await expect.poll(() => dialog.locator('audio').evaluate((player: HTMLAudioElement) => player.duration)).toBe(1);
  await dialog.getByRole('button', { name: 'empty.txt', exact: true }).click();
  const downloading = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download attachment' }).click();
  expect(await downloadBytes(await downloading, info)).toEqual(Buffer.alloc(0));
});
