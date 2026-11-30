import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { _electron, expect } from '@playwright/test';
import JSZip from 'jszip';
import { CFB } from 'xlsx';
import { startServer, stopServer } from './fixtures/collaboration-server.ts';
import { startEmailFixture } from './fixtures/email-server.ts';
import { excelMime, recipientWorkbookFixture } from './fixtures/recipient-workbook.ts';
import { macroDocumentMime, signedVbaFixture } from './fixtures/vba-project.ts';

function launchApplication(profile) {
  const executablePath = process.env.QUIRE_PACKAGED_APP;
  const userData = `--user-data-dir=${profile}`;
  return _electron.launch({ executablePath, args: executablePath ? [userData] : [resolve('.'), userData] });
}

async function readyWindow(application) {
  const page = await application.firstWindow();
  await expect(page.locator('#save-label')).toHaveText('Saved on this device', { timeout: 20_000 });
  return page;
}

async function closeApplication(application) {
  if (!application) return;
  // Close isolated test windows even when an assertion interrupts a save.
  await application.evaluate(({ BrowserWindow }) => {
    for (const window of BrowserWindow.getAllWindows()) window.destroy();
  }).catch(() => {});
  await application.close();
}

test('desktop saves DOCX, attachments, and a merged ZIP through the native bridge', { timeout: 45_000 }, async () => {
  const temp = await mkdtemp(join(tmpdir(), 'quire-desktop-'));
  const file = join(temp, 'Desktop report.docx');
  let application;
  try {
    application = await launchApplication(join(temp, 'profile'));
    const page = await readyWindow(application);
    await expect(page.getByRole('textbox', { name: 'Document name' })).toBeEnabled();
    const config = await application.evaluate(({ BrowserWindow }) => {
      const preferences = BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences();
      return { sandbox: preferences.sandbox, contextIsolation: preferences.contextIsolation, nodeIntegration: preferences.nodeIntegration };
    });
    assert.deepEqual(config, { sandbox: true, contextIsolation: true, nodeIntegration: false });
    assert.equal(await page.evaluate(() => typeof window.require), 'undefined');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, file);

    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'New document', exact: true }).last().click();
    await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Untitled document');
    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
    await page.keyboard.insertText('A document saved from the desktop.');
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
    const layout = page.getByRole('dialog', { name: 'Page layout' });
    await layout.getByRole('combobox', { name: 'Orientation', exact: true }).selectOption('landscape');
    await layout.getByRole('button', { name: 'Apply paper', exact: true }).click();
    await expect(layout.getByRole('status')).toHaveText('Paper settings applied to section 1.');
    await layout.getByLabel('Columns', { exact: true }).fill('2');
    await layout.getByLabel('Gap (in)', { exact: true }).fill('0.375');
    await layout.getByRole('button', { name: 'Apply equal columns', exact: true }).click();
    await expect(layout.getByRole('status')).toHaveText('Columns applied to section 1.');
    await layout.getByRole('button', { name: 'Done', exact: true }).click();
    await page.getByRole('button', { name: 'Save DOCX', exact: true }).click();
    await expect(page.locator('#notice')).toHaveText('Saved Untitled document.docx');
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');

    const zip = await JSZip.loadAsync(await readFile(file));
    const body = await zip.file('word/document.xml').async('string');
    assert.match(body, /A document saved from the desktop\./);
    assert.match(body, /<w:pgSz\b[^>]*w:orient="landscape"/);
    assert.match(body, /<w:cols\b[^>]*w:num="2"/);

    if (process.env.QUIRE_TEST_LEGACY) {
      const legacy = join(temp, 'Legacy report.doc');
      await application.evaluate(({ dialog }, filePath) => {
        dialog.showSaveDialog = async (_owner, options) => {
          if (options.filters[0].extensions[0] !== 'doc') throw new Error('Expected the legacy Word save dialog.');
          return { filePath, canceled: false };
        };
      }, legacy);
      await page.locator('#file-menu summary').click();
      await page.getByRole('button', { name: 'Save Word 97–2003 (.doc)…', exact: true }).click();
      await expect(page.locator('#notice')).toHaveText('Saved Untitled document.doc', { timeout: 30_000 });
      assert.equal((await readFile(legacy)).subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
      await page.locator('#file-input').setInputFiles(legacy);
      await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Legacy report', { timeout: 30_000 });
      await expect(page.locator('.superdoc-page')).toContainText('A document saved from the desktop.');
      await expect(page.locator('#notice')).toHaveText('Imported the .doc file as a DOCX draft.');
      await page.locator('.quick-menu summary').click();
      await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
      await expect(layout.getByRole('combobox', { name: 'Orientation', exact: true })).toHaveValue('landscape');
      await expect(layout.getByRole('spinbutton', { name: 'Columns', exact: true })).toHaveValue('2');
      await expect(layout.getByRole('spinbutton', { name: 'Gap (in)', exact: true })).toHaveValue('0.375');
      await layout.getByRole('button', { name: 'Done', exact: true }).click();
      await page.getByRole('textbox', { name: 'Document name' }).fill('Untitled document');
      await page.getByRole('textbox', { name: 'Document name' }).press('Enter');
    }

    const savedAttachment = join(temp, 'reference.txt');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async (_owner, options) => {
        if (options.filters || !options.defaultPath.endsWith('reference.txt')) throw new Error('Expected an unrestricted attachment save dialog.');
        return { filePath, canceled: false };
      };
    }, savedAttachment);
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
    const attachments = page.getByRole('dialog', { name: 'Document attachments' });
    const originalBytes = Buffer.from('Reference material preserved byte for byte.\n');
    await attachments.getByLabel('Select attachments').setInputFiles({ name: 'reference.txt', mimeType: 'text/plain', buffer: originalBytes });
    await expect(attachments.locator('#attachment-status')).toHaveText('Attachment added.');
    await attachments.getByRole('button', { name: 'Download attachment' }).click();
    await expect(attachments.locator('#attachment-status')).toHaveText('Attachment exported.');
    assert.deepEqual(await readFile(savedAttachment), originalBytes);
    await attachments.getByRole('button', { name: 'Done', exact: true }).click();

    const archiveFile = join(temp, 'Invitation batch.zip');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async (_owner, options) => {
        if (options.filters[0].extensions[0] !== 'zip') throw new Error('Expected the ZIP save dialog.');
        return { filePath, canceled: false };
      };
    }, archiveFile);
    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Mail merge…', exact: true }).click();
    const merge = page.getByRole('dialog', { name: 'Mail merge' });
    await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
      name: 'recipients.csv', mimeType: 'text/csv', buffer: Buffer.from('Name\nFirst recipient\nSecond recipient'),
    });
    await merge.getByRole('button', { name: 'Insert field' }).click();
    await expect(merge).not.toBeVisible();
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Mail merge…', exact: true }).click();
    await merge.getByText('Conditional text', { exact: true }).click();
    await merge.getByLabel('Compare to', { exact: true }).fill('Second recipient');
    await merge.getByLabel('When true', { exact: true }).fill('Priority invitation');
    await merge.getByLabel('Otherwise', { exact: true }).fill('Standard invitation');
    await merge.getByRole('button', { name: 'Insert conditional text', exact: true }).click();
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Mail merge…', exact: true }).click();
    const prompts = merge.locator('#merge-prompts');
    await prompts.getByText('Prompts and bookmarks', { exact: true }).click();
    await prompts.getByLabel('Prompt text', { exact: true }).fill('Where is the meeting?');
    await prompts.getByLabel('Ask once per export').check();
    await prompts.getByRole('button', { name: 'Insert prompt or bookmark', exact: true }).click();
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Mail merge…', exact: true }).click();
    await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
    const answer = page.getByRole('dialog', { name: 'Answer mail merge prompt' });
    await expect(answer).toContainText('Where is the meeting?');
    await answer.getByRole('textbox', { name: 'Answer', exact: true }).fill('Meeting room 3');
    await answer.getByRole('button', { name: 'Continue merge' }).click();
    await expect(merge.locator('#merge-status')).toHaveText('Merged documents exported.');
    const archive = await JSZip.loadAsync(await readFile(archiveFile));
    assert.deepEqual(Object.keys(archive.files), ['Untitled document - 1.docx', 'Untitled document - 2.docx']);
    const second = await JSZip.loadAsync(await archive.file('Untitled document - 2.docx').async('nodebuffer'));
    const secondBody = await second.file('word/document.xml').async('string');
    assert.match(secondBody, /Second recipient/);
    assert.match(secondBody, /Priority invitation/);
    assert.match(secondBody, /Meeting room 3/);
    assert.doesNotMatch(secondBody, /Standard invitation/);
    const [attachment] = second.file(/^customXml\/quire-media\/[^/]+\.bin$/);
    assert.deepEqual(await attachment.async('nodebuffer'), originalBytes);

    const envelopes = merge.locator('#merge-envelopes');
    await envelopes.getByText('Envelopes', { exact: true }).click();
    await envelopes.getByRole('combobox', { name: 'Delivery address source', exact: true }).selectOption('manual');
    await envelopes.getByLabel('Delivery address', { exact: true }).fill('Records desk\n700 Market Street');
    const envelopePath = join(temp, 'Mailing envelope.docx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async (_owner, options) => {
        if (options.filters[0].extensions[0] !== 'docx' || !options.defaultPath.endsWith('Mailing envelope.docx')) {
          throw new Error('Expected the envelope Word document save dialog.');
        }
        return { filePath, canceled: false };
      };
    }, envelopePath);
    await envelopes.getByRole('button', { name: 'Save envelope DOCX', exact: true }).click();
    await expect(merge.locator('#merge-status')).toHaveText('Envelope exported.');
    const envelope = await JSZip.loadAsync(await readFile(envelopePath));
    const envelopeBody = await envelope.file('word/document.xml').async('string');
    assert.match(envelopeBody, /<w:pgSz w:w="13680" w:h="5940" w:orient="landscape" w:code="20"\/>/);
    assert.match(envelopeBody, /Records desk<\/w:t><w:br\/><w:t[^>]*>700 Market Street/);

    await merge.getByRole('button', { name: 'Done', exact: true }).click();
    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 4, y: 8 } });
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
    const clip = Buffer.from(await readFile(new URL('./fixtures/test-video.webm.base64', import.meta.url), 'utf8'), 'base64');
    await attachments.getByLabel('Select attachments').setInputFiles({ name: 'clip.webm', mimeType: 'video/webm', buffer: clip });
    await expect(attachments.locator('#attachment-status')).toHaveText('Attachment added.');
    const video = attachments.locator('video');
    await expect.poll(() => video.evaluate((player) => player.videoWidth)).toBe(48);
    await video.evaluate((player) => { player.muted = true; void player.play(); });
    await expect.poll(() => video.evaluate((player) => player.currentTime)).toBeGreaterThan(0.05);

    await attachments.getByRole('button', { name: 'Insert media link', exact: true }).click();
    await page.locator('.superdoc-page a[href^="https://quire.invalid/attachment/"]').last().click();
    const inlineVideo = page.locator('#document-media-player video');
    await expect.poll(() => inlineVideo.evaluate((player) => player.videoWidth)).toBe(48);
    await inlineVideo.evaluate((player) => { player.muted = true; void player.play(); });
    await expect.poll(() => inlineVideo.evaluate((player) => player.currentTime)).toBeGreaterThan(0.05);
    await page.getByRole('button', { name: 'Close player', exact: true }).click();
    await expect(inlineVideo).toHaveCount(0);
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Templates…', exact: true }).click();
    await page.getByRole('dialog', { name: 'Templates' }).getByRole('button', { name: 'Decision memo', exact: true }).click();
    await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Decision memo');
    await expect(page.locator('.document-editor:not(.staging)')).toContainText('Options considered');
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  } finally {
    await closeApplication(application);
    await rm(temp, { recursive: true, force: true });
  }
});

test('desktop round-trips a Word 97–2003 template as an independent editable draft', {
  timeout: 65_000, skip: !process.env.QUIRE_TEST_LEGACY,
}, async () => {
  const temp = await mkdtemp(join(tmpdir(), 'quire-desktop-dot-'));
  let application;
  try {
    application = await launchApplication(join(temp, 'profile'));
    const page = await readyWindow(application);
    const name = page.getByRole('textbox', { name: 'Document name' });
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Templates…', exact: true }).click();
    await page.getByRole('dialog', { name: 'Templates' }).getByRole('button', { name: 'Project brief', exact: true }).click();
    await expect(name).toHaveValue('Project brief');

    const legacy = join(temp, 'Reusable project brief.DOT');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async (_owner, options) => {
        if (options.filters[0].extensions[0] !== 'dot') throw new Error('Expected the legacy template save dialog.');
        return { filePath, canceled: false };
      };
    }, legacy);
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Save Word 97–2003 template (.dot)…', exact: true }).click();
    await expect(page.locator('#notice')).toHaveText('Saved Project brief.dot', { timeout: 30_000 });
    const original = await readFile(legacy);
    const container = CFB.read(original, { type: 'buffer' });
    const fib = Buffer.from(CFB.find(container, 'WordDocument').content);
    assert.equal(fib.readUInt16LE(0), 0xa5ec);
    assert.equal(fib.readUInt16LE(10) & 1, 1, 'The binary Word file has its template flag set.');

    await page.locator('#file-input').setInputFiles(legacy);
    await expect(name).toHaveValue('Reusable project brief', { timeout: 30_000 });
    await expect(page.locator('#notice')).toHaveText('Imported the .dot template as an editable draft.');
    await expect(page.locator('.document-editor:not(.staging)')).toContainText('Target date');
    await name.fill('A separate proposal');
    await name.press('Enter');
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');
    await page.locator('#file-input').setInputFiles(legacy);
    await expect(name).toHaveValue('Reusable project brief', { timeout: 30_000 });
    assert.deepEqual(await readFile(legacy), original);

    const modern = join(temp, 'Reusable project brief.dotx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, modern);
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Save Word template (.dotx)…', exact: true }).click();
    await expect(page.locator('#notice')).toHaveText('Saved Reusable project brief.dotx');
    const template = await JSZip.loadAsync(await readFile(modern));
    assert.match(await template.file('[Content_Types].xml').async('string'), /wordprocessingml\.template\.main\+xml/);
    assert.match(await template.file('word/document.xml').async('string'), /<w:tbl>[\s\S]*?Target date[\s\S]*?<\/w:tbl>/);
  } finally {
    await closeApplication(application);
    await rm(temp, { recursive: true, force: true });
  }
});

test('desktop merges an Excel named range into recipient, directory, and barcode DOCX files', { timeout: 45_000 }, async () => {
  const temp = await mkdtemp(join(tmpdir(), 'quire-desktop-excel-'));
  let application;
  try {
    application = await launchApplication(join(temp, 'profile'));
    const page = await readyWindow(application);
    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
    const openMerge = async () => {
      await page.locator('.quick-menu summary').click();
      await page.getByRole('button', { name: 'Mail merge…', exact: true }).click();
      return page.getByRole('dialog', { name: 'Mail merge' });
    };
    const merge = await openMerge();
    await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
      name: 'recipients.xlsx', mimeType: excelMime, buffer: await recipientWorkbookFixture(),
    });
    const named = merge.getByRole('combobox', { name: 'Named range', exact: true });
    await expect(named).toBeEnabled();
    await named.selectOption({ label: 'InviteList (Invitees)' });
    await expect(merge.getByText('3 recipients loaded')).toBeVisible();
    await expect(merge.locator('#merge-preview')).toContainText('04875');
    await merge.getByRole('combobox', { name: 'Merge field', exact: true }).selectOption('Postal code');
    await merge.getByRole('button', { name: 'Insert field', exact: true }).click();
    await expect(merge).not.toBeVisible();
    await openMerge();
    const document = join(temp, 'Recipient.docx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, document);
    await merge.getByRole('button', { name: 'Save recipient DOCX', exact: true }).click();
    await expect(merge.getByRole('status')).toHaveText('Recipient document exported.');
    const merged = await JSZip.loadAsync(await readFile(document));
    assert.match(await merged.file('word/document.xml').async('string'), /<w:t[^>]*>04875<\/w:t>/);

    await merge.getByText('Directory merge', { exact: true }).click();
    const directoryPath = join(temp, 'Directory.docx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async (_window, options) => {
        if (options.filters[0].extensions[0] !== 'docx' || !options.defaultPath.endsWith(' - directory.docx')) {
          throw new Error('Expected the directory Word document save dialog.');
        }
        return { filePath, canceled: false };
      };
    }, directoryPath);
    await merge.getByRole('button', { name: 'Save directory DOCX', exact: true }).click();
    await expect(merge.getByRole('status')).toHaveText('Directory exported.');
    const directory = await JSZip.loadAsync(await readFile(directoryPath));
    const body = await directory.file('word/document.xml').async('string');
    assert.match(body, />04875<\/w:t>[\s\S]*>02134<\/w:t>[\s\S]*>01512<\/w:t>/);
    assert.doesNotMatch(body, /MERGEFIELD/);
    await merge.getByRole('button', { name: 'Done', exact: true }).click();
    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
    await openMerge();
    await merge.getByText('Barcodes', { exact: true }).click();
    await merge.getByRole('combobox', { name: 'Barcode column', exact: true }).selectOption('Postal code');
    await merge.getByRole('button', { name: 'Insert barcode field', exact: true }).click();
    await expect(merge).not.toBeVisible();
    await openMerge();
    await merge.getByRole('combobox', { name: 'Barcode type', exact: true }).selectOption('NW7');
    await merge.getByRole('button', { name: 'Insert barcode field', exact: true }).click();
    await expect(merge).not.toBeVisible();
    await openMerge();
    const barcodePath = join(temp, 'Barcode.docx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, barcodePath);
    await merge.getByRole('button', { name: 'Save recipient DOCX', exact: true }).click();
    await expect(merge.getByRole('status')).toHaveText('Recipient document exported.');
    const barcode = await JSZip.loadAsync(await readFile(barcodePath));
    const barcodeXml = await barcode.file('word/document.xml').async('string');
    assert.match(barcodeXml, /DISPLAYBARCODE "04875" QR/);
    assert.match(barcodeXml, /DISPLAYBARCODE "04875" NW7 \\d/);
    assert.equal(barcode.file(/^word\/media\/quire-barcode-[^/]+\.png$/).length, 2);
  } finally {
    await closeApplication(application);
    await rm(temp, { recursive: true, force: true });
  }
});

test('desktop opens and saves password-protected Word documents through native dialogs', { timeout: 75_000 }, async () => {
  const temp = await mkdtemp(join(tmpdir(), 'quire-desktop-password-'));
  let application;
  try {
    application = await launchApplication(join(temp, 'profile'));
    const page = await readyWindow(application);
    const encrypted = await readFile(new URL('./fixtures/password-protected.docx.base64', import.meta.url), 'utf8');
    await page.locator('#file-input').setInputFiles({ name: 'Protected desktop.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(encrypted, 'base64') });
    const dialog = page.getByRole('dialog', { name: 'Open password-protected Word file' });
    await dialog.getByLabel('Document password', { exact: true }).fill('Quire fixture 2026!');
    await dialog.getByRole('button', { name: 'Open protected file' }).click();
    await expect(page.locator('#doc-name')).toHaveValue('Protected desktop', { timeout: 25_000 });
    await expect(page.locator('.document-editor:not(.staging)')).toContainText('Quire password test document');
    const destination = join(temp, 'Unlocked copy.docx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, destination);
    await page.getByRole('button', { name: 'Save DOCX', exact: true }).click();
    await expect(page.locator('#notice')).toHaveText('Saved Protected desktop.docx');
    const docx = await JSZip.loadAsync(await readFile(destination));
    assert.match(await docx.file('word/document.xml').async('string'), /Quire password test document/);
    const protectedDestination = join(temp, 'New protection.docx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, protectedDestination);
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Save password-protected DOCX…', exact: true }).click();
    const save = page.getByRole('dialog', { name: 'Save password-protected DOCX' });
    await save.getByLabel('Password', { exact: true }).fill('New desktop password');
    await save.getByLabel('Confirm password').fill('New desktop password');
    await save.getByRole('button', { name: 'Save protected copy' }).click();
    await expect(page.locator('#notice')).toHaveText('Saved Protected desktop.docx', { timeout: 25_000 });
    assert.deepEqual((await readFile(protectedDestination)).subarray(0, 8), Buffer.from('d0cf11e0a1b11ae1', 'hex'));
    await page.locator('#file-input').setInputFiles(protectedDestination);
    await dialog.getByLabel('Document password').fill('New desktop password');
    await dialog.getByRole('button', { name: 'Open protected file' }).click();
    await expect(page.locator('#doc-name')).toHaveValue('New protection', { timeout: 25_000 });
    await expect(page.locator('.document-editor:not(.staging)')).toContainText('Quire password test document');
  } finally {
    await closeApplication(application);
    await rm(temp, { recursive: true, force: true });
  }
});

test('desktop inspects and edits VBA, then saves Word files and source through native dialogs', { timeout: 60_000 }, async () => {
  const temp = await mkdtemp(join(tmpdir(), 'quire-desktop-vba-'));
  let application;
  try {
    application = await launchApplication(join(temp, 'profile'));
    const page = await readyWindow(application);
    const blank = join(temp, 'Seed.docx');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, blank);
    await page.getByRole('button', { name: 'Save DOCX', exact: true }).click();
    await expect(page.locator('#notice')).toHaveText(/^Saved .+\.docx$/);
    const zip = await JSZip.loadAsync(await readFile(blank));
    const fixture = await signedVbaFixture(zip);
    await page.locator('#file-input').setInputFiles({
      name: 'Desktop VBA.docm', mimeType: macroDocumentMime, buffer: await zip.generateAsync({ type: 'nodebuffer' }),
    });
    await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Desktop VBA');
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Inspect VBA project…', exact: true }).click();
    const inspector = page.getByRole('dialog', { name: 'VBA project' });
    const displayedSource = inspector.getByLabel('Module source', { exact: true });
    await expect(displayedSource).toContainText('Welcome, Zoë');
    const source = join(temp, 'Greeting.txt');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async (_owner, options) => {
        if (!options.defaultPath.endsWith('Greeting.txt')) throw new Error('Expected a VBA source filename.');
        return { filePath, canceled: false };
      };
    }, source);
    await inspector.getByRole('button', { name: 'Save source text…' }).click();
    await expect(inspector.getByRole('status')).toHaveText('Saved the module source as UTF-8 text.');
    assert.equal(await readFile(source, 'utf8'), fixture.procedure);
    await inspector.getByRole('button', { name: 'Done', exact: true }).click();
    const docm = join(temp, 'Preserved.docm');
    await application.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async (_owner, options) => {
        if (options.filters[0].extensions[0] !== 'docm') throw new Error('Expected the DOCM save dialog.');
        return { filePath, canceled: false };
      };
    }, docm);
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Save DOCM with VBA…', exact: true }).click();
    await expect(page.locator('#notice')).toHaveText('Saved Desktop VBA.docm');
    const saved = await JSZip.loadAsync(await readFile(docm));
    assert.ok((await saved.file(fixture.path).async('nodebuffer')).equals(fixture.project));
    assert.ok((await saved.file(fixture.relationships).async('nodebuffer')).equals(fixture.projectRels));
    for (const [path, bytes] of fixture.linked) assert.ok((await saved.file(path).async('nodebuffer')).equals(bytes), path);

    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Inspect VBA project…', exact: true }).click();
    await inspector.getByRole('button', { name: 'Edit source', exact: true }).click();
    await inspector.getByRole('textbox', { name: 'Edit module source' }).fill(fixture.procedure.replace('Welcome, Zoë', 'Reviewed by Noël'));
    await inspector.getByRole('button', { name: 'Apply source changes', exact: true }).click();
    await expect(inspector.getByRole('status')).toHaveText('VBA source applied to this draft. Stored signatures were removed.');
    await inspector.getByRole('button', { name: 'Add standard module', exact: true }).click();
    await inspector.getByLabel('New module name').fill('DesktopTools');
    await inspector.getByLabel('Edit module source').fill('Option Explicit\nSub Stamp()\n Do\n  ActiveDocument.Content.InsertAfter " Desktop macro stamp."\n  Exit Do\n Loop\nEnd Sub');
    await inspector.getByRole('button', { name: 'Add module', exact: true }).click();
    await expect(inspector.getByRole('status')).toHaveText('VBA module added to this draft.');
    await inspector.getByRole('button', { name: 'Compile module' }).click();
    await inspector.getByRole('button', { name: 'Preview run' }).click();
    await expect(inspector.getByLabel('Macro preview')).toContainText('Desktop macro stamp.');
    await inspector.getByRole('button', { name: 'Apply macro changes' }).click();
    await expect(inspector.getByRole('status')).toHaveText('Macro changes applied to the document.');
    await inspector.getByRole('button', { name: 'Done', exact: true }).click();
    const templateFormats = [
      { extension: 'dotm', action: 'Save Word template with VBA (.dotm)…',
        mainType: 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml' },
      { extension: 'dotx', action: 'Save Word template (.dotx)…',
        mainType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml' },
    ];
    for (const { extension, action, mainType } of templateFormats) {
      const templatePath = join(temp, `Native template.${extension}`);
      await application.evaluate(({ dialog }, { filePath, suffix }) => {
        dialog.showSaveDialog = async (_owner, options) => {
          if (options.filters[0].extensions[0] !== suffix || !options.defaultPath.endsWith('Desktop VBA.' + suffix)) {
            throw new Error('Expected the Word template save dialog.');
          }
          return { filePath, canceled: false };
        };
      }, { filePath: templatePath, suffix: extension });
      await page.locator('#file-menu summary').click();
      await page.getByRole('button', { name: action, exact: true }).click();
      await expect(page.locator('#notice')).toHaveText(`Saved Desktop VBA.${extension}`);
      const template = await JSZip.loadAsync(await readFile(templatePath));
      assert.ok((await template.file('[Content_Types].xml').async('string')).includes(mainType));
      assert.match(await template.file('word/document.xml').async('string'), /Desktop macro stamp\./);
      if (extension === 'dotm') {
        const authored = CFB.read(await template.file(fixture.path).async('nodebuffer'), { type: 'buffer' });
        assert(CFB.find(authored, '/VBA/DesktopTools'));
        assert.ok(template.file(fixture.path));
        assert.doesNotMatch(await template.file(fixture.relationships).async('string'), /vbaProjectSignature/);
      } else assert.equal(template.file(fixture.path), null);
    }
    await page.locator('#file-input').setInputFiles(join(temp, 'Native template.dotm'));
    await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Native template');
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Inspect VBA project…', exact: true }).click();
    await expect(displayedSource).toContainText('Reviewed by Noël');
    await inspector.getByRole('button', { name: 'Done', exact: true }).click();
    await page.locator('#file-input').setInputFiles(join(temp, 'Native template.dotx'));
    await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Native template');
    await expect(page.locator('#inspect-vba-action')).toHaveText('Create VBA project…');
    await expect(page.locator('#save-macro-action')).toHaveJSProperty('hidden', true);
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  } finally {
    await closeApplication(application);
    await rm(temp, { recursive: true, force: true });
  }
});

test('desktop reviews and sends an email through a loopback SMTP relay', { timeout: 45_000 }, async () => {
  const temp = await mkdtemp(join(tmpdir(), 'quire-desktop-email-'));
  let relay;
  let application;
  try {
    relay = await startEmailFixture(join(temp, 'receipts'), 'quire://app');
    application = await launchApplication(join(temp, 'profile'));
    const page = await readyWindow(application);
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Mail merge…', exact: true }).click();
    const merge = page.getByRole('dialog', { name: 'Mail merge' });
    await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
      name: 'contacts.csv', mimeType: 'text/csv', buffer: Buffer.from('Name,Email\nNina,nina@example.test'),
    });
    await merge.getByText('Email merge', { exact: true }).click();
    await merge.getByLabel('Subject', { exact: true }).fill('Welcome {{Name}}');
    await merge.getByRole('button', { name: 'Prepare emails' }).click();
    await expect(merge.getByLabel('Email message preview')).toContainText('Welcome to Quire');
    await merge.getByLabel('Relay send endpoint').fill(relay.endpoint);
    await merge.getByLabel('Relay access token').fill(relay.token);
    await merge.getByRole('button', { name: 'Send prepared emails' }).click();
    await expect(merge.locator('#email-progress')).toContainText('1 accepted');
    assert.deepEqual(relay.received.map(({ recipients }) => recipients), [['nina@example.test']]);
    assert.match(relay.received[0].raw, /Subject: Welcome Nina/);
  } finally {
    await closeApplication(application);
    await relay?.close();
    await rm(temp, { recursive: true, force: true });
  }
});

test('desktop profiles share attachments and review comments under restricted invitations', { timeout: 60_000 }, async () => {
  const temp = await mkdtemp(join(tmpdir(), 'quire-desktop-coauthor-'));
  let server;
  let host;
  let guest;
  const fileAction = async (page, name) => {
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name, exact: true }).click();
  };
  const openAttachments = async (page) => {
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
    return page.getByRole('dialog', { name: 'Document attachments' });
  };
  try {
    server = await startServer(join(temp, 'rooms'));
    host = await launchApplication(join(temp, 'host'));
    const hostPage = await readyWindow(host);
    const original = Buffer.from('A shared attachment from the desktop.\n');
    const hostAttachments = await openAttachments(hostPage);
    await hostAttachments.getByLabel('Select attachments').setInputFiles({ name: 'shared.txt', mimeType: 'text/plain', buffer: original });
    await expect(hostAttachments.locator('#attachment-status')).toHaveText('Attachment added.');
    await hostAttachments.getByRole('button', { name: 'Done', exact: true }).click();
    await fileAction(hostPage, 'Share and coauthor…');
    await hostPage.getByLabel('Collaboration server').fill(server.address);
    await hostPage.getByRole('button', { name: 'Start sharing' }).click();
    const invitation = hostPage.getByLabel('Editor invitation');
    await expect(invitation).toBeVisible({ timeout: 20_000 });
    await expect.poll(async () => /^ws:\/\/127\.0\.0\.1:\d+\/#quire=[a-f0-9]{64}$/.test(await invitation.inputValue())).toBe(true);
    const invite = await invitation.inputValue();
    await hostPage.getByRole('button', { name: 'Get view-only invitation' }).click();
    const viewInput = hostPage.getByRole('textbox', { name: 'View-only invitation' });
    await expect(viewInput).toBeVisible();
    const viewInvite = await viewInput.inputValue();
    await hostPage.getByRole('button', { name: 'Get commenter invitation' }).click();
    const commentInput = hostPage.getByRole('textbox', { name: 'Commenter invitation' });
    await expect(commentInput).toBeVisible();
    const commenterInvite = await commentInput.inputValue();
    await hostPage.getByRole('dialog', { name: 'Share and coauthor' }).getByRole('button', { name: 'Done', exact: true }).click();

    guest = await launchApplication(join(temp, 'guest'));
    const guestPage = await readyWindow(guest);
    await fileAction(guestPage, 'Share and coauthor…');
    const joining = guestPage.getByLabel('Invitation to join');
    await joining.fill(invite);
    await expect.poll(async () => await joining.inputValue() === invite).toBe(true);
    await guestPage.getByRole('button', { name: 'Join document' }).click();
    await expect(guestPage.locator('#notice')).toHaveText('Joined the shared document.', { timeout: 20_000 });
    const guestAttachments = await openAttachments(guestPage);
    await guestAttachments.getByRole('button', { name: 'shared.txt', exact: true }).click();
    const download = join(temp, 'shared.txt');
    await guest.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ filePath, canceled: false });
    }, download);
    await guestAttachments.getByRole('button', { name: 'Download attachment' }).click();
    await expect(guestAttachments.locator('#attachment-status')).toHaveText('Attachment exported.');
    assert.deepEqual(await readFile(download), original);
    await guestAttachments.getByRole('button', { name: 'Done', exact: true }).click();
    await fileAction(guestPage, 'Shared document…');
    await guestPage.getByRole('button', { name: 'Leave shared session' }).click();
    await expect(guestPage.locator('#notice')).toContainText('Left the shared session.');
    await fileAction(guestPage, 'Share and coauthor…');
    await joining.fill(viewInvite);
    await guestPage.getByRole('button', { name: 'Join document' }).click();
    await expect(guestPage.locator('#notice')).toHaveText('Joined the shared document with view-only access.', { timeout: 20_000 });
    await expect(guestPage.getByRole('combobox', { name: 'Document mode' })).toBeDisabled();
    await expect(guestPage.getByRole('combobox', { name: 'Document mode' })).toHaveValue('viewing');
    await openAttachments(guestPage);
    await expect(guestAttachments.getByRole('button', { name: 'Attach files…' })).toBeDisabled();
    await expect(guestAttachments.getByRole('button', { name: 'shared.txt', exact: true })).toBeVisible();
    await guestAttachments.getByRole('button', { name: 'Done', exact: true }).click();
    await fileAction(guestPage, 'Shared document…');
    await guestPage.getByRole('button', { name: 'Leave shared session' }).click();
    await expect(guestPage.locator('#notice')).toContainText('Left the shared session.');
    await fileAction(guestPage, 'Share and coauthor…');
    await joining.fill(commenterInvite);
    await guestPage.getByRole('button', { name: 'Join document' }).click();
    await expect(guestPage.locator('#notice')).toHaveText('Joined the shared document with commenting access.', { timeout: 20_000 });
    await expect(guestPage.getByRole('combobox', { name: 'Document mode' })).toBeDisabled();
    const openReview = async (window) => {
      await window.locator('.quick-menu summary').click();
      await window.getByRole('button', { name: 'Review comments…' }).click();
      return window.getByRole('dialog', { name: 'Review comments' });
    };
    const review = await openReview(guestPage);
    await review.getByLabel('Display name').fill('Desktop guest');
    await review.getByLabel('Comment', { exact: true }).fill('Please review the desktop attachment.');
    await review.getByRole('button', { name: 'Post comment' }).click();
    await expect(review.getByRole('status')).toHaveText('Comment posted.');
    const hostReview = await openReview(hostPage);
    await expect(hostReview.locator('li')).toContainText('Please review the desktop attachment.');
  } finally {
    await closeApplication(guest);
    await closeApplication(host);
    await stopServer(server);
    await rm(temp, { recursive: true, force: true });
  }
});
