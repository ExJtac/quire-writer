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
