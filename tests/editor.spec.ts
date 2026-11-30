import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { expect, test, type Page, type TestInfo } from '@playwright/test';
import JSZip from 'jszip';
import { CFB, utils as excel, write as writeWorkbook } from 'xlsx';
import { decompressVba } from '../src/vba-compression';
import { compileVba, previewVba } from '../src/vba-runtime';
import { excelMime, recipientWorkbookFixture } from './fixtures/recipient-workbook';
import { macroDocumentMime, signedVbaFixture } from './fixtures/vba-project';
import { startEmailFixture } from './fixtures/email-server';

const mimeType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const dotxMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template';
const dotmMime = 'application/vnd.ms-word.template.macroEnabled.12';
const docxMain = mimeType + '.main+xml';
const dotxMain = dotxMime + '.main+xml';
const docmMain = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const dotmMain = 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml';

function editable(page: Page) {
  return page.locator('.document-editor:not(.staging) .superdoc-page');
}

async function openWorkspace(page: Page): Promise<void> {
  await page.goto('/');
  await expect(page.getByRole('textbox', { name: 'Document name' })).toBeEnabled();
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
}

async function blankDocument(page: Page, name: string): Promise<void> {
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'New document', exact: true }).last().click();
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Untitled document');
  await page.getByRole('textbox', { name: 'Document name' }).fill(name);
  await page.getByRole('textbox', { name: 'Document name' }).press('Enter');
  await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
}

async function captureDocx(page: Page, info: TestInfo, filename: string): Promise<JSZip> {
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save DOCX', exact: true }).click();
  const download = await downloading;
  const path = info.outputPath(filename);
  await download.saveAs(path);
  return JSZip.loadAsync(await readFile(path));
}

async function openFile(page: Page, name: string, buffer: Buffer): Promise<void> {
  await page.locator('#file-input').setInputFiles({ name, mimeType, buffer });
  await expect(page.locator('#canvas')).toHaveAttribute('aria-busy', 'false');
}

async function saveFromFileMenu(page: Page, info: TestInfo, action: string, filename: string): Promise<Buffer> {
  await page.locator('#file-menu summary').click();
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: action, exact: true }).click();
  const download = await downloading;
  await expect(page.locator('#notice')).toHaveText(`Download started for ${filename}`);
  // WebKit on GTK can replace spaces in the suggested filename.
  expect([filename, filename.replace(/ /g, '_')]).toContain(download.suggestedFilename());
  const path = info.outputPath(filename);
  await download.saveAs(path);
  return readFile(path);
}

test('creates, styles, exports, reopens, and restores a local draft', async ({ page }, info) => {
  const errors: Error[] = [];
  page.on('pageerror', (error) => errors.push(error));
  await openWorkspace(page);
  await expect(page.getByRole('button', { name: 'Work with Word files', exact: true })).toBeVisible();
  await blankDocument(page, 'Field report');
  await page.keyboard.insertText('Quarterly report');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Apply Heading 1', exact: true }).click();
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await page.keyboard.insertText('Status ');
  await page.getByRole('button', { name: 'Bold', exact: true }).click();
  await page.keyboard.insertText('complete');

  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await expect(page.locator('#outline')).toContainText('Quarterly report');
  const zip = await captureDocx(page, info, 'roundtrip.docx');
  const xml = await zip.file('word/document.xml')?.async('string');
  expect(xml).toContain('Quarterly report');
  expect(xml).toMatch(/<w:pStyle w:val="Heading1"/);
  expect(xml).toMatch(/<w:rPr>[^]*?<w:b\b[^]*?complete/);

  await page.reload();
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Field report');
  await expect(editable(page)).toContainText('Status complete');
  await openFile(page, 'Original copy.docx', await readFile(info.outputPath('roundtrip.docx')));
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Original copy');
  await expect(editable(page)).toContainText('Status complete');
  expect(errors).toEqual([]);
});

test('leaves the active document intact when a file is invalid', async ({ page }) => {
  await openWorkspace(page);
  await openFile(page, 'Broken.docx', Buffer.from('This is not a Word document.'));
  await expect(page.locator('#notice')).not.toHaveText('');
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Welcome to Quire');
  await expect(editable(page)).toContainText('Welcome to Quire.');
});

test('persists tracked changes and keeps viewing mode read-only', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Review');
  await page.keyboard.insertText('Original text');
  await page.getByLabel('Document mode').selectOption('suggesting');
  await page.keyboard.press('End');
  await page.keyboard.insertText(' revised');

  const zip = await captureDocx(page, info, 'tracked.docx');
  const xml = await zip.file('word/document.xml')?.async('string');
  expect(xml).toMatch(/<w:ins\b[^]*?revised[^]*?<\/w:ins>/);
  await page.getByLabel('Document mode').selectOption('viewing');
  await expect(page.locator('.ProseMirror[contenteditable=true]')).toHaveCount(0);
  await expect(editable(page)).toContainText('Original text');
});

test('opens find and replace inside the editor', async ({ page }) => {
  await openWorkspace(page);
  await blankDocument(page, 'Find test');
  await page.keyboard.insertText('Zebra and zebra');
  await page.keyboard.press('ControlOrMeta+f');
  const search = page.getByRole('textbox', { name: 'Find text', exact: true });
  await expect(search).toBeVisible();
  await search.fill('Zebra');
  await expect(page.locator('body')).toContainText(/1 of 2|2 matches|1\/2/);
});

async function openMailMerge(page: Page) {
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Mail merge…', exact: true }).click();
  return page.getByRole('dialog', { name: 'Mail merge' });
}

test('authors a Word merge field, previews CSV records, and exports personalized copies', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Invitation');
  await page.keyboard.insertText('Welcome ');
  const merge = await openMailMerge(page);
  const csv = merge.getByLabel('Recipients (CSV or Excel)', { exact: true });
  await csv.setInputFiles({ name: 'invalid.csv', mimeType: 'text/csv', buffer: Buffer.from('Name,Name\nAda,Example') });
  await expect(merge.getByRole('status')).toHaveText('Each CSV column needs a unique name.');
  await csv.setInputFiles({
    name: 'invited.csv', mimeType: 'text/csv',
    buffer: Buffer.from('\uFEFFFirst Name,Office\r\n"Ada, ""AJ"" & <team>","Lobby\r\nSide door"\r\n李雷,Reception\r\n'),
  });
  await expect(merge.getByText('2 recipients loaded')).toBeVisible();
  await expect(merge.locator('#merge-preview')).toContainText('Ada, "AJ" & <team>');
  await merge.getByRole('button', { name: 'Insert field' }).click();
  await expect(merge).not.toBeVisible();
  const template = await captureDocx(page, info, 'merge-template.docx');
  expect(await template.file('word/document.xml')?.async('string')).toMatch(/MERGEFIELD\s+&quot;First Name&quot;/);
  await openMailMerge(page);

  await merge.getByLabel('Preview recipient').fill('2');
  await expect(merge.locator('#merge-preview')).toContainText('李雷');
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save recipient DOCX' }).click();
  const download = await downloading;
  expect(download.suggestedFilename().replaceAll('_', ' ')).toBe('Invitation - 2.docx');
  await download.saveAs(info.outputPath('merged-recipient.docx'));
  const recipient = await JSZip.loadAsync(await readFile(info.outputPath('merged-recipient.docx')));
  const personalized = await recipient.file('word/document.xml')?.async('string');
  expect(personalized).toContain('李雷');
  expect(personalized).toContain('Welcome ');
  expect(personalized).not.toMatch(/MERGEFIELD|Ada/);

  const batchDownloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  const batchDownload = await batchDownloading;
  expect(batchDownload.suggestedFilename().replaceAll('_', ' ')).toBe('Invitation - merged.zip');
  await batchDownload.saveAs(info.outputPath('merged-recipients.zip'));
  const batch = await JSZip.loadAsync(await readFile(info.outputPath('merged-recipients.zip')));
  expect(Object.keys(batch.files)).toEqual(['Invitation - 1.docx', 'Invitation - 2.docx']);
  const first = await batch.file('Invitation - 1.docx')!.async('nodebuffer');
  const firstDocument = await JSZip.loadAsync(first);
  expect(await firstDocument.file('word/document.xml')?.async('string')).toContain('Ada, "AJ" &amp; &lt;team&gt;');
  await merge.getByRole('button', { name: 'Done' }).click();
  await expect(editable(page)).toContainText('«First Name»');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.reload();
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Invitation');
  await expect(editable(page)).toContainText('«First Name»');
  await openFile(page, 'Personalized invitation.docx', first);
  await expect(editable(page)).toContainText('Ada, "AJ" & <team>');
  await openMailMerge(page);
  await expect(merge.getByLabel('Merge field', { exact: true })).toBeHidden();
});

test('merges an Excel worksheet range with formatted cells, dates, cached formulas, filtering and numeric sorting', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Excel invitation');
  await page.keyboard.insertText('Placeholder');
  const template = await captureDocx(page, info, 'excel-merge-template.docx');
  const document = template.file('word/document.xml')!;
  const fields = [
    ['Name', ''], ['Postal code', ''], ['Due', ' \\@ &quot;MMMM d, yyyy&quot;'],
    ['Fee', ' \\# &quot;#,##0.00&quot;'], ['Rate', ''], ['Score', ''],
  ].map(([name, picture]) => `<w:fldSimple w:instr="MERGEFIELD &quot;${name}&quot;${picture}"><w:r><w:t>«${name}»</w:t></w:r></w:fldSimple>`);
  template.file('word/document.xml', (await document.async('string')).replace('Placeholder</w:t></w:r>', '</w:t></w:r>' + fields.join('')));
  await openFile(page, 'Excel invitation.docx', await template.generateAsync({ type: 'nodebuffer' }));
  await expect(editable(page)).toContainText('«Postal code»');
  const merge = await openMailMerge(page);
  const source = merge.getByLabel('Recipients (CSV or Excel)');
  await source.setInputFiles({ name: 'recipients.xlsx', mimeType: excelMime, buffer: await recipientWorkbookFixture() });
  const sheet = merge.getByRole('combobox', { name: 'Worksheet', exact: true });
  await expect(sheet).toBeEnabled();
  await expect(sheet).toHaveValue('0');
  await expect(sheet.locator('option').last()).toHaveText('Archive (hidden)');
  await expect(merge.getByRole('status')).toHaveText('Add a header row and at least one recipient to the worksheet.');
  await sheet.selectOption({ label: 'Invitees' });
  await expect(merge.getByRole('status')).toHaveText('Cell G7 needs a saved formula result. Recalculate and save the workbook.');
  const range = merge.getByLabel('Cell range', { exact: true });
  await range.fill('G6:A2');
  await merge.getByRole('button', { name: 'Apply range' }).click();
  await expect(merge.getByRole('status')).toHaveText('Enter a valid worksheet range such as A1:F200.');
  await range.fill('$A$2:$G$6');
  await merge.getByRole('button', { name: 'Apply range' }).click();
  await expect(merge.getByText('3 recipients loaded')).toBeVisible();
  await sheet.selectOption({ label: 'Archive (hidden)' });
  await expect(merge.locator('#merge-preview')).toContainText('Archived recipient');
  const named = merge.getByRole('combobox', { name: 'Named range', exact: true });
  await expect(named.locator('option')).toHaveCount(2);
  await named.selectOption({ label: 'InviteList (Invitees)' });
  await expect(sheet).toHaveValue('1');
  await expect(range).toHaveValue('$A$2:$G$6');
  await expect(merge.getByText('3 recipients loaded')).toBeVisible();
  const preview = merge.locator('#merge-preview');
  for (const value of ['Ada', '04875', '2026-02-27', '$1,234.50', '50%']) await expect(preview).toContainText(value);
  await merge.getByText('Filter and sort recipients', { exact: true }).click();
  await merge.getByLabel('Filter column').selectOption('Region');
  await merge.getByLabel('Contains').fill('north');
  await merge.getByRole('combobox', { name: 'Sort by', exact: true }).selectOption('Fee');
  await expect(merge.getByText('2 of 3 recipients match')).toBeVisible();
  await expect(preview).toContainText('Lin');
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  const result = info.outputPath('excel-recipients.zip');
  await (await downloading).saveAs(result);
  const zip = await JSZip.loadAsync(await readFile(result));
  const output = await Promise.all(Object.values(zip.files).map(async (entry) => {
    const doc = await JSZip.loadAsync(await entry.async('nodebuffer'));
    return doc.file('word/document.xml')!.async('string');
  }));
  expect(output).toHaveLength(2);
  for (const value of ['Lin', '02134', 'February 22, 2026', '210.75', '25%', '>6<']) expect(output[0]).toContain(value);
  for (const value of ['Ada', '04875', 'February 27, 2026', '1,234.50', '50%', '>4<']) expect(output[1]).toContain(value);
  expect(output.join('')).not.toMatch(/MERGEFIELD|Zoe|\$1,234\.50/);
});

test('imports legacy Excel, binary Excel, and macro-enabled workbook recipient cells', async ({ page }) => {
  await openWorkspace(page);
  const merge = await openMailMerge(page);
  const source = merge.getByLabel('Recipients (CSV or Excel)');
  for (const [extension, bookType] of [['xls', 'biff8'], ['xlsb', 'xlsb'], ['xlsm', 'xlsm']] as const) {
    const book = excel.book_new();
    excel.book_append_sheet(book, excel.aoa_to_sheet([['Name', 'Postal code'], ['Zoë 東京', '00402']]), 'Recipients');
    const buffer = writeWorkbook(book, { bookType, type: 'buffer' }) as Buffer;
    await source.setInputFiles({ name: 'recipients.' + extension, mimeType: 'application/octet-stream', buffer });
    await expect(merge.getByText('1 recipient loaded')).toBeVisible();
    await expect(merge.locator('#merge-preview')).toContainText('Zoë 東京');
    await expect(merge.locator('#merge-preview')).toContainText('00402');
  }
  await source.setInputFiles({ name: 'old.csv', mimeType: 'text/csv', buffer: Buffer.from('Name\nCSV fallback') });
  await expect(merge.getByRole('combobox', { name: 'Worksheet', exact: true })).toBeHidden();
  await expect(merge.locator('#merge-preview')).toContainText('CSV fallback');
});

test('rejects oversized expanded workbooks and can read another source afterward', async ({ page }) => {
  const book = await JSZip.loadAsync(await recipientWorkbookFixture());
  book.file('xl/media/padding.bin', Buffer.alloc(64 * 1024 * 1024));
  const compressed = await book.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  expect(compressed.length).toBeLessThan(1024 * 1024);
  await openWorkspace(page);
  const merge = await openMailMerge(page);
  const source = merge.getByLabel('Recipients (CSV or Excel)');
  await source.setInputFiles({ name: 'expanded.xlsx', mimeType: excelMime, buffer: compressed });
  await expect(merge.getByRole('status')).toHaveText('Use a workbook whose expanded contents are 64 MB or less.', { timeout: 20_000 });
  await expect(merge.getByRole('combobox', { name: 'Worksheet', exact: true })).toBeHidden();
  await source.setInputFiles({ name: 'small.csv', mimeType: 'text/csv', buffer: Buffer.from('Name\nSmall file') });
  await expect(merge.locator('#merge-preview')).toContainText('Small file');
});

test('merges imported simple and split complex Word fields without removing ordinary fields', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Merge format');
  const template = await captureDocx(page, info, 'empty-template.docx');
  const original = await template.file('word/document.xml')!.async('string');
  template.file('word/document.xml', original.replace(/(<w:body>)\s*<w:p\b[^]*?<\/w:p>/, '$1' + [
    '<w:p>',
    '<w:fldSimple w:instr="MERGEFIELD Person \\* MERGEFORMAT"><w:r><w:rPr><w:b/></w:rPr><w:t>«Person»</w:t></w:r></w:fldSimple>',
    '<w:r><w:t xml:space="preserve"> — </w:t></w:r>',
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
    '<w:r><w:instrText xml:space="preserve"> MERGE</w:instrText></w:r>',
    '<w:r><w:instrText xml:space="preserve">FIELD "Office" </w:instrText></w:r>',
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
    '<w:r><w:rPr><w:i/></w:rPr><w:t>«Office»</w:t></w:r>',
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
    '</w:p><w:p><w:fldSimple w:instr="NUMWORDS"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>',
  ].join('')));
  await openFile(page, 'Imported merged field.docx', await template.generateAsync({ type: 'nodebuffer' }));
  await expect(editable(page)).toContainText('«Person»');
  await expect(editable(page)).toContainText('«Office»');
  const merge = await openMailMerge(page);
  const csv = merge.getByLabel('Recipients (CSV or Excel)');
  await csv.setInputFiles({ name: 'missing.csv', mimeType: 'text/csv', buffer: Buffer.from('Person\nAda Lovelace') });
  await expect(merge.getByText('1 recipient loaded')).toBeVisible();
  await merge.getByRole('button', { name: 'Save recipient DOCX' }).click();
  await expect(merge.getByRole('status')).toHaveText('CSV columns missing for Office.');
  await csv.setInputFiles({
    name: 'complete.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Person,Office\nAda Lovelace,"East wing\nSecond floor\tReception"'),
  });
  await expect(merge.locator('#merge-preview')).toContainText('Second floor');
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save recipient DOCX' }).click();
  await (await downloading).saveAs(info.outputPath('merged-imported.docx'));
  const doc = await JSZip.loadAsync(await readFile(info.outputPath('merged-imported.docx')));
  const xml = await doc.file('word/document.xml')!.async('string');
  expect(xml).not.toMatch(/MERGEFIELD|«Person»|«Office»/);
  expect(xml).toContain('NUMWORDS');
  expect(xml).toMatch(/<w:rPr>[^<]*<w:b\b[^]*?<\/w:rPr><w:t[^>]*>Ada Lovelace/);
  expect(xml).toMatch(/<w:rPr>[^<]*<w:i\b[^]*?<\/w:rPr><w:t[^>]*>East wing<\/w:t><w:br[^>]*><w:t[^>]*>Second floor<\/w:t><w:tab[^>]*><w:t[^>]*>Reception/);
});

test('formats nonempty merge values and exports only sorted matching recipients', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Filtered mailing');
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'mailing.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Name,Region,Priority\r\nAlice,West,3\r\nbruno,East,1\r\n,East,10\r\nCasey,East,2\r\n'),
  });
  await expect(merge.getByText('4 recipients loaded')).toBeVisible();
  await merge.getByText('Field options', { exact: true }).click();
  await merge.getByLabel('Text before a value').fill('Attn: "');
  await merge.getByLabel('Text after a value').fill('"!');
  await merge.getByLabel('Capitalization').selectOption('Upper');
  await merge.getByRole('button', { name: 'Insert field' }).click();
  await expect(merge).not.toBeVisible();

  await openMailMerge(page);
  await merge.getByText('Filter and sort recipients', { exact: true }).click();
  await merge.getByLabel('Filter column').selectOption('Region');
  await merge.getByLabel('Contains').fill('North');
  await expect(merge.getByText('0 of 4 recipients match')).toBeVisible();
  await expect(merge.getByRole('button', { name: 'Save all as ZIP' })).toBeDisabled();
  await merge.getByLabel('Contains').fill('east');
  await merge.getByRole('combobox', { name: 'Sort by', exact: true }).selectOption('Priority');
  await merge.getByLabel('Sort direction').selectOption('descending');
  await expect(merge.getByText('3 of 4 recipients match')).toBeVisible();
  await expect(merge.locator('#merge-preview')).toContainText('10');

  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await downloading).saveAs(info.outputPath('filtered-merge.zip'));
  const archive = await JSZip.loadAsync(await readFile(info.outputPath('filtered-merge.zip')));
  const files = Object.values(archive.files);
  expect(files).toHaveLength(3);
  const xmls = await Promise.all(files.map(async (file) => {
    const doc = await JSZip.loadAsync(await file.async('nodebuffer'));
    return doc.file('word/document.xml')!.async('string');
  }));
  expect(xmls[0]).not.toContain('Attn:');
  expect(xmls[1]).toContain('Attn: "CASEY"!');
  expect(xmls[2]).toContain('Attn: "BRUNO"!');
  expect(xmls.join('')).not.toMatch(/MERGEFIELD|ALICE/);
});

test('authors native address and greeting fields, inserts matched fields, and merges missing names', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Community mailing');
  const recipients = { name: 'correspondence.csv', mimeType: 'text/csv', buffer: Buffer.from([
    'Person,Family name,Street,City,State,ZIP,Country',
    'Zoë,Tan,26 Oak Lane,Portland,OR,00402,United States',
    ',Tan,,Vancouver,BC,V6B 1A1,Canada',
  ].join('\n')) };
  let merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(recipients);
  await merge.getByText('Address and greeting', { exact: true }).click();
  await merge.getByText('Match recipient columns', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Recipient field', exact: true }).selectOption({ label: 'First name' });
  await merge.getByRole('combobox', { name: 'Recipient column', exact: true }).selectOption({ label: 'Person' });
  await merge.getByLabel('Include country or region in the address').uncheck();
  await expect(merge.locator('#merge-address-result')).toHaveText('Zoë Tan 26 Oak Lane Portland, OR 00402');
  await merge.getByRole('button', { name: 'Insert address block', exact: true }).click();
  await expect(editable(page)).toContainText('«Address block»');
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  merge = await openMailMerge(page);
  await expect(merge.locator('#merge-greeting-result')).toHaveText('Dear Zoë,');
  await merge.getByLabel('Preview recipient').fill('2');
  await expect(merge.locator('#merge-greeting-result')).toHaveText('Hello,');
  await merge.getByRole('button', { name: 'Insert greeting line', exact: true }).click();
  await expect(editable(page)).toContainText('«Greeting line»');
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  merge = await openMailMerge(page);
  await merge.getByRole('button', { name: 'Insert matched field', exact: true }).click();
  await expect(editable(page)).toContainText('«First name»');
  const template = await captureDocx(page, info, 'correspondence-template.docx');
  const instructions = await template.file('word/document.xml')!.async('string');
  expect(instructions).toMatch(/ADDRESSBLOCK.+GREETINGLINE/);
  expect(instructions).toContain('_FIRST0_');
  expect(instructions).toMatch(/MERGEFIELD\s+&quot;FirstName&quot;\s+\\m/);
  merge = await openMailMerge(page);
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await downloading).saveAs(info.outputPath('correspondence.zip'));
  const batch = await JSZip.loadAsync(await readFile(info.outputPath('correspondence.zip')));
  const first = await JSZip.loadAsync(await batch.file('Community mailing - 1.docx')!.async('nodebuffer'));
  const second = await JSZip.loadAsync(await batch.file('Community mailing - 2.docx')!.async('nodebuffer'));
  const matched = await first.file('word/document.xml')!.async('string');
  expect(matched).toMatch(/Zoë Tan<\/w:t><w:br[^>]*><w:t[^>]*>26 Oak Lane<\/w:t><w:br[^>]*><w:t[^>]*>Portland, OR 00402/);
  expect(matched).toContain('Dear Zoë,');
  expect(matched).toMatch(/<w:t[^>]*>Zoë<\/w:t>/);
  expect(matched).not.toMatch(/United States|ADDRESSBLOCK|GREETINGLINE|MERGEFIELD/);
  const fallback = await second.file('word/document.xml')!.async('string');
  expect(fallback).toMatch(/Tan<\/w:t><w:br[^>]*><w:t[^>]*>Vancouver, BC V6B 1A1/);
  expect(fallback).toContain('Hello,');
});

test('merges imported Word address blocks, greeting lines, and mapped fields using the saved column mapping', async ({ page }, info) => {
  const sourceRequests: string[] = [];
  page.on('request', (request) => {
    if (request.url().includes('example.invalid')) sourceRequests.push(request.url());
  });
  await openWorkspace(page);
  await blankDocument(page, 'Imported correspondence');
  const template = await captureDocx(page, info, 'correspondence-seed.docx');
  const source = await template.file('word/document.xml')!.async('string');
  template.file('word/document.xml', source.replace(/(<w:body>)\s*<w:p\b[^]*?<\/w:p>/, '$1' + [
    '<w:p><w:fldSimple w:instr="ADDRESSBLOCK \\f &quot;&lt;&lt;_FIRST0_&gt;&gt;&lt;&lt;_LAST0_&gt;&gt;',
    '&lt;&lt;_STREET1_&gt;&gt;&lt;&lt;_CITY_&gt;&gt;&lt;&lt;,_STATE_&gt;&gt;&lt;&lt;_POSTAL_&gt;&gt;&lt;&lt;_COUNTRY_&gt;&gt;&quot;',
    ' \\c 2 \\e &quot;United States&quot; \\d \\l 1033"><w:r><w:t>«AddressBlock»</w:t></w:r></w:fldSimple></w:p>',
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>',
    '<w:r><w:instrText xml:space="preserve"> GREETING</w:instrText></w:r>',
    '<w:r><w:instrText xml:space="preserve">LINE \\f "&lt;&lt;_BEFORE_ Welcome &gt;&gt;&lt;&lt;_FIRST0_&gt;&gt;',
    '&lt;&lt;_AFTER_ !&gt;&gt;" \\e "Welcome, guest!" </w:instrText></w:r>',
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>«GreetingLine»</w:t></w:r>',
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
    '<w:p><w:fldSimple w:instr="MERGEFIELD &quot;Email Address&quot; \\b &quot;Contact: &quot; \\m \\* Lower">',
    '<w:r><w:t>«Email Address»</w:t></w:r></w:fldSimple></w:p>',
    '<w:p><w:fldSimple w:instr="MERGEFIELD EmailAddress \\b &quot;Literal: &quot;">',
    '<w:r><w:t>«EmailAddress»</w:t></w:r></w:fldSimple></w:p>',
  ].join('')));
  const settings = '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
  const manifest = await template.file('[Content_Types].xml')!.async('string');
  template.file('[Content_Types].xml', manifest.replace('</Types>', '<Override PartName="/word/settings.xml"' +
    ' ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
    '<Override PartName="/word/selection.xml"' +
    ' ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml"/></Types>'));
  const relationships = await template.file('word/_rels/document.xml.rels')!.async('string');
  template.file('word/_rels/document.xml.rels', relationships.replace('</Relationships>', '<Relationship Id="rId990"' +
    ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>'));
  const namedColumns = new Map([[2, 'Given'], [4, 'Family'], [9, 'Line'], [11, 'Locality'], [12, 'Province'], [13, 'Code'], [14, 'Nation'], [19, 'Inbox']]);
  const mapping = Array.from({ length: 30 }, (_, index) => {
    const name = namedColumns.get(index);
    return `<w:fieldMapData><w:type w:val="${name ? 'dbColumn' : 'null'}"/>` +
      (name ? `<w:name w:val="${name}"/><w:mappedName w:val="Ignored by Word"/>` : '') + '</w:fieldMapData>';
  }).join('');
  template.file('word/settings.xml', settings + '<w:mailMerge><w:mainDocumentType w:val="formLetters"/>' +
    `<w:dataType w:val="textFile"/><w:dataSource r:id="rId42"/><w:odso>${mapping}` +
    '<w:recipientData r:id="rId43"/></w:odso></w:mailMerge></w:settings>');
  template.file('word/_rels/settings.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId42" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource"' +
    ' Target="https://example.invalid/private-recipients.csv" TargetMode="External"/>' +
    '<Relationship Id="rId43" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/recipientData"' +
    ' Target="selection.xml"/></Relationships>');
  const oldSelection = '<w:recipients xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:recipientData><w:active w:val="0"/><w:column w:val="0"/>' +
    '<w:uniqueTag w:val="T2xkIHJlY2lwaWVudCBJRA=="/></w:recipientData></w:recipients>';
  template.file('word/selection.xml', oldSelection);
  await openFile(page, 'Word letter.docx', await template.generateAsync({ type: 'nodebuffer' }));
  await expect(editable(page)).toContainText('«GreetingLine»');
  const authoringCopy = await captureDocx(page, info, 'word-letter-authoring.docx');
  expect(await authoringCopy.file('word/selection.xml')!.async('string')).toContain('T2xkIHJlY2lwaWVudCBJRA==');
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({ name: 'letter.csv', mimeType: 'text/csv', buffer: Buffer.from([
    'Given,Family,Line,Locality,Province,Code,Nation,Inbox,EmailAddress',
    'Rina,Powell,9 Main St,Portland,OR,00621,USA,RINA@EXAMPLE.COM,other@example.com',
    ',Meyer,Andreasstraße 18,Berlin,,10178,Germany,,other@example.com',
  ].join('\n')) });
  await expect(merge.getByText('2 recipients loaded')).toBeVisible();
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await downloading).saveAs(info.outputPath('word-letter.zip'));
  const batch = await JSZip.loadAsync(await readFile(info.outputPath('word-letter.zip')));
  const first = await JSZip.loadAsync(await batch.file('Word letter - 1.docx')!.async('nodebuffer'));
  const second = await JSZip.loadAsync(await batch.file('Word letter - 2.docx')!.async('nodebuffer'));
  const domestic = await first.file('word/document.xml')!.async('string');
  expect(domestic).toContain('Rina Powell');
  expect(domestic).toContain('Portland, OR 00621');
  expect(domestic).toMatch(/<w:rPr>[^]*?<w:b\b[^]*?<\/w:rPr><w:t[^>]*>Welcome Rina!/);
  expect(domestic).toContain('Contact: rina@example.com');
  expect(domestic).toContain('Literal: other@example.com');
  expect(domestic).not.toMatch(/USA|ADDRESSBLOCK|GREETINGLINE|MERGEFIELD/);
  for (const copy of [first, second]) {
    expect(await copy.file('word/settings.xml')!.async('string')).not.toContain('<w:mailMerge');
    expect(await copy.file('word/_rels/settings.xml.rels')?.async('string') ?? '').not.toMatch(/private-recipients\.csv|selection\.xml/);
    expect(await copy.file('[Content_Types].xml')!.async('string')).not.toMatch(/selection\.xml|mailMergeRecipientData/);
    expect(copy.file('word/selection.xml')).toBeNull();
  }
  const international = await second.file('word/document.xml')!.async('string');
  expect(international).toMatch(/10178 Berlin<\/w:t><w:br[^>]*><w:t[^>]*>Germany/);
  expect(international).toContain('Welcome, guest!');
  expect(international).not.toContain('Contact:');
  expect(sourceRequests).toEqual([]);
});

test('previews conditional text and merges both results after reopening a Word template', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Conditional greeting');
  const recipients = { name: 'tiers.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Points\n9007199254740993\n9007199254740992') };
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(recipients);
  await merge.getByText('Conditional text', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Comparison', exact: true }).selectOption('>=');
  await merge.getByLabel('Compare to', { exact: true }).fill('9007199254740993');
  await merge.getByLabel('When true', { exact: true }).fill('Priority "welcome" & thanks.');
  await merge.getByLabel('Otherwise', { exact: true }).fill('Standard welcome.');
  await expect(merge.locator('#merge-result')).toHaveText('Priority "welcome" & thanks.');
  await merge.getByLabel('Preview recipient').fill('2');
  await expect(merge.locator('#merge-result')).toHaveText('Standard welcome.');
  await merge.getByRole('button', { name: 'Insert conditional text', exact: true }).click();
  await expect(editable(page)).toContainText('«If Points»');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  const template = await captureDocx(page, info, 'conditional-template.docx');
  const xml = await template.file('word/document.xml')!.async('string');
  expect(xml.match(/w:fldCharType="begin"/g)).toHaveLength(2);
  expect(xml).toMatch(/> IF <\/w:instrText>[^]*?MERGEFIELD\s+&quot;Points&quot;[^]*?&gt;= 9007199254740993/);
  await openFile(page, 'Reopened conditional.docx', await readFile(info.outputPath('conditional-template.docx')));
  await expect(editable(page)).toContainText('«If Points»');
  await page.reload();
  await expect(editable(page)).toContainText('«If Points»');
  await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(recipients);
  const exporting = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await exporting).saveAs(info.outputPath('conditional-results.zip'));
  const archive = await JSZip.loadAsync(await readFile(info.outputPath('conditional-results.zip')));
  const outputs = await Promise.all(Object.values(archive.files).map(async (file) => {
    const document = await JSZip.loadAsync(await file.async('nodebuffer'));
    return document.file('word/document.xml')!.async('string');
  }));
  expect(outputs[0]).toContain('Priority "welcome" &amp; thanks.');
  expect(outputs[1]).toContain('Standard welcome.');
  expect(outputs.join('')).not.toMatch(/fldChar|MERGEFIELD|«If/);
});

test('authors record rules and keeps record numbers distinct from merge sequence numbers', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Ordered merge');
  const recipients = {
    name: 'ordered.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Name,Rank,Region,Include\nCam,3,South,yes\nBea,2,South,no\nAri,1,South,yes\nDrew,0,North,yes'),
  };
  const merge = await openMailMerge(page);
  const caretIsInEditor = () => page.evaluate(() => {
    const active = document.activeElement;
    const anchor = document.getSelection()?.anchorNode;
    return Boolean(active?.matches('.ProseMirror[contenteditable="true"]') && anchor && active.contains(anchor));
  });
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(recipients);
  await merge.getByText('Record rules', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Rule', exact: true }).selectOption('SKIPIF');
  await merge.getByLabel('Rule field').selectOption('Include');
  await merge.getByLabel('Rule value').fill('no');
  await merge.getByRole('button', { name: 'Insert rule' }).click();
  await expect(merge).toBeHidden();
  await expect(editable(page)).toContainText('«Skip record if»');
  await expect.poll(caretIsInEditor).toBe(true);
  await page.keyboard.type('Record ');
  await expect(editable(page)).toContainText('Record ');
  await openMailMerge(page);
  await merge.getByRole('combobox', { name: 'Rule', exact: true }).selectOption('MERGEREC');
  await merge.getByRole('button', { name: 'Insert rule' }).click();
  await expect(merge).toBeHidden();
  await expect(editable(page)).toContainText('«Record number»');
  await expect.poll(caretIsInEditor).toBe(true);
  await page.keyboard.type(' / sequence ');
  await openMailMerge(page);
  await merge.getByRole('combobox', { name: 'Rule', exact: true }).selectOption('MERGESEQ');
  await merge.getByRole('button', { name: 'Insert rule' }).click();
  await expect(merge).toBeHidden();
  await expect(editable(page)).toContainText('«Merge sequence number»');
  await expect.poll(caretIsInEditor).toBe(true);
  await page.keyboard.type(' / recipient ');
  await openMailMerge(page);
  await merge.getByRole('button', { name: 'Insert field', exact: true }).click();
  await expect(merge).toBeHidden();

  const template = await captureDocx(page, info, 'ordered-template.docx');
  const source = await template.file('word/document.xml')!.async('string');
  expect(source).toMatch(/SKIPIF[^]*?MERGEFIELD\s+&quot;Include&quot;[^]*?MERGEREC[^]*?MERGESEQ/);
  await openFile(page, 'Ordered merge.docx', await readFile(info.outputPath('ordered-template.docx')));
  await page.reload();
  await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(recipients);
  await merge.getByText('Filter and sort recipients', { exact: true }).click();
  await merge.getByLabel('Filter column').selectOption('Region');
  await merge.getByLabel('Contains').fill('south');
  await merge.getByRole('combobox', { name: 'Sort by', exact: true }).selectOption('Rank');
  await merge.getByLabel('Preview recipient').fill('2');
  await expect(merge.locator('#merge-preview')).toContainText('Bea');
  await merge.getByRole('button', { name: 'Save recipient DOCX' }).click();
  await expect(merge.getByRole('status')).toHaveText('The template’s record rules produce no document for the selected recipient.');

  await merge.getByLabel('Preview recipient').fill('3');
  const singleDownload = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save recipient DOCX' }).click();
  await (await singleDownload).saveAs(info.outputPath('ordered-single.docx'));
  const single = await JSZip.loadAsync(await readFile(info.outputPath('ordered-single.docx')));
  const readable = (xml: string) => Array.from(xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g), (part) => part[1]).join('');
  expect(readable(await single.file('word/document.xml')!.async('string'))).toContain('Record 3 / sequence 1 / recipient Cam');

  const batchDownload = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await batchDownload).saveAs(info.outputPath('ordered-batch.zip'));
  const batch = await JSZip.loadAsync(await readFile(info.outputPath('ordered-batch.zip')));
  expect(Object.keys(batch.files)).toEqual(['Ordered merge - 1.docx', 'Ordered merge - 3.docx']);
  const merged = await Promise.all(Object.values(batch.files).map(async (file) => {
    const doc = await JSZip.loadAsync(await file.async('nodebuffer'));
    return doc.file('word/document.xml')!.async('string');
  }));
  expect(merged.map(readable)).toEqual(['Record 1 / sequence 1 / recipient Ari', 'Record 3 / sequence 2 / recipient Cam']);
  expect(merged.join('')).not.toMatch(/fldChar|fldSimple|instrText|Bea|Drew/);
});

test('exports filtered recipients in order on custom label sheets with unused slots', async ({ page }, info) => {
  await openWorkspace(page);
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'labels.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Name,Rank,Include\nEva,5,yes\nIgnore,0,no\nCleo,3,yes\nAri & Team,1,yes\nDara,4,yes\nBea,2,yes'),
  });
  await merge.getByText('Filter and sort recipients', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Filter column', exact: true }).selectOption('Include');
  await merge.getByLabel('Contains', { exact: true }).fill('yes');
  await merge.getByRole('combobox', { name: 'Sort by', exact: true }).selectOption('Rank');
  await merge.getByText('Mailing labels', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Label stock', exact: true }).selectOption('custom');
  await merge.getByLabel('Columns', { exact: true }).fill('2');
  await merge.getByLabel('Rows', { exact: true }).fill('2');
  await merge.getByLabel('Vertical gap', { exact: true }).fill('2.54');
  await merge.getByLabel('First label position').fill('2');
  await merge.getByLabel('Font size (pt)').fill('10');
  await merge.getByRole('combobox', { name: 'Label contents', exact: true }).selectOption('custom');
  const labelText = merge.getByLabel('Label text');
  await labelText.fill('Hello ');
  await merge.getByRole('combobox', { name: 'Recipient column', exact: true }).selectOption('Name');
  await merge.getByRole('button', { name: 'Add field to label', exact: true }).click();
  await expect(labelText).toHaveValue('Hello {{Name}}');
  await labelText.fill('Hello {{Name}}\nTicket {{Rank}}');
  await expect(merge.locator('#label-preview')).toHaveText('Hello Ari & Team\nTicket 1');
  await expect(merge.locator('#label-summary')).toHaveText('5 labels on 2 sheets.');
  const save = merge.getByRole('button', { name: 'Save labels DOCX', exact: true });
  await merge.getByLabel('Paper width', { exact: true }).fill('100');
  await expect(merge.locator('#label-summary')).toContainText('extends beyond the sheet');
  await expect(save).toBeDisabled();
  await merge.getByLabel('Paper width', { exact: true }).fill('215.9');

  const download = page.waitForEvent('download');
  await save.click();
  const output = info.outputPath('mailing-labels.docx');
  await (await download).saveAs(output);
  const bytes = await readFile(output);
  const packageZip = await JSZip.loadAsync(bytes);
  const xml = (await packageZip.file('word/document.xml')!.async('string')).replace(/ xmlns:w="[^"]*"/g, '');
  const tables = Array.from(xml.matchAll(/<w:tbl>([^]*?)<\/w:tbl>/g), ([, body]) => body);
  expect(tables).toHaveLength(2);
  for (const table of tables) {
    expect(table).toMatch(/<w:tblLayout w:type="fixed"/);
    expect(table).toMatch(/<w:trHeight w:val="144" w:hRule="exact"/);
    expect(table).toMatch(/<w:gridCol w:w="3780"\/><w:gridCol w:w="180"\/><w:gridCol w:w="3780"\/>/);
  }
  expect(tables[0]).toMatch(/<w:tcW w:w="3780" w:type="dxa"\/><\/w:tcPr><w:p><w:pPr><w:spacing[^>]*\/><\/w:pPr><\/w:p><\/w:tc>[^]*Ari &amp; Team[^]*Bea[^]*Cleo/);
  expect(tables[1]).toMatch(/Dara[^]*Eva/);
  expect(xml).not.toMatch(/Ignore|<w:fldSimple|<w:instrText/);
  expect(xml).toMatch(/<w:sz w:val="20"[^]*Ticket /);
  expect(xml.match(/<w:pageBreakBefore\b/g)).toHaveLength(1);
  await expect(page.getByLabel('Document name', { exact: true })).toHaveValue('Welcome to Quire');
  await openFile(page, 'Mailing labels.docx', bytes);
  await expect(editable(page)).toHaveCount(2);
  await expect(editable(page).first()).toContainText('Cleo');
  await expect(editable(page).last()).toContainText('Eva');
});

test('builds a one-off custom envelope and keeps both independently placed addresses on one page', async ({ page }, info) => {
  await openWorkspace(page);
  const merge = await openMailMerge(page);
  const panel = merge.locator('#merge-envelopes');
  await panel.getByText('Envelopes', { exact: true }).click();
  const save = panel.getByRole('button', { name: 'Save envelope DOCX', exact: true });
  await expect(save).toBeDisabled();
  await panel.getByRole('combobox', { name: 'Envelope size', exact: true }).selectOption('custom');
  await panel.getByLabel('Envelope width (mm)', { exact: true }).fill('200');
  await panel.getByLabel('Envelope height (mm)', { exact: true }).fill('100');
  await panel.getByLabel('Return address', { exact: true }).fill('River Hall\n11 Oak Yard');
  await panel.getByLabel('Delivery address', { exact: true }).fill('Jun Rivera\nSuite 07\n700 Market St\nDuluth, MN 55802');
  await panel.getByText('Address placement and fonts', { exact: true }).click();
  const sender = panel.getByRole('group', { name: 'Return address placement' });
  const delivery = panel.getByRole('group', { name: 'Delivery address placement' });
  for (const [box, settings] of [[sender, ['12', '10', '52', '40']], [delivery, ['70', '20', '116', '53']]] as const) {
    for (const [index, label] of ['From left edge', 'From top edge', 'Box width', 'Box height'].entries()) {
      await box.getByLabel(label + ' (mm)', { exact: true }).fill(settings[index]);
    }
  }
  await delivery.getByRole('combobox', { name: 'Font', exact: true }).selectOption('Times New Roman');
  await expect(panel.locator('#envelope-preview-sender')).toContainText('11 Oak Yard');
  await expect(panel.locator('#envelope-preview-delivery')).toContainText('Suite 07');
  await expect(save).toBeEnabled();
  await delivery.getByLabel('From left edge (mm)', { exact: true }).fill('60');
  await expect(panel.locator('#envelope-summary')).toContainText('do not overlap');
  await expect(save).toBeDisabled();
  await delivery.getByLabel('From left edge (mm)', { exact: true }).fill('70');
  await delivery.getByLabel('Box height (mm)', { exact: true }).fill('7');
  await expect(panel.locator('#envelope-summary')).toContainText('needs more height');
  await expect(save).toBeDisabled();
  await delivery.getByLabel('Box height (mm)', { exact: true }).fill('53');
  const downloading = page.waitForEvent('download');
  await save.click();
  const target = info.outputPath('custom-envelope.docx');
  await (await downloading).saveAs(target);
  const bytes = await readFile(target);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  expect(xml).toContain('<w:pgSz w:w="11339" w:h="5669" w:orient="landscape"/>');
  expect(xml.match(/<w:vMerge w:val="restart"\/>/g)).toHaveLength(2);
  expect(xml).toMatch(/w:ascii="Times New Roman"[^]*Jun Rivera<\/w:t><w:br\/><w:t[^>]*>Suite 07/);
  expect(xml).not.toMatch(/w:pageBreakBefore|w:fldSimple/);
  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await openFile(page, 'Custom envelope.docx', bytes);
  await expect(editable(page)).toHaveCount(1);
  await expect(editable(page)).toContainText('11 Oak Yard');
  await expect(editable(page)).toContainText('700 Market St');
});

test('merges a filtered envelope batch and reopens its reusable Word template with saved column matches', async ({ page }, info) => {
  await openWorkspace(page);
  let merge = await openMailMerge(page);
  const rows = [
    'Display Name,Mail Street,City,State,Postal Code,Country,Include',
    'Zoë Tan,88 Oak Avenue,Portland,OR,00402,United States,yes',
    'Omit Person,99 Main Street,Salem,OR,97301,United States,no',
    'Ada & Team,26 Grove Lane,Duluth,MN,55802,United States,yes',
  ];
  const recipients = { name: 'postal.csv', mimeType: 'text/csv', buffer: Buffer.from(rows.join('\n')) };
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(recipients);
  await merge.getByText('Match recipient columns', { exact: true }).click();
  const field = merge.getByRole('combobox', { name: 'Recipient field', exact: true });
  const column = merge.getByRole('combobox', { name: 'Recipient column', exact: true });
  await field.selectOption({ label: 'First name' });
  await column.selectOption({ label: 'Display Name' });
  await field.selectOption({ label: 'Address line 1' });
  await column.selectOption({ label: 'Mail Street' });
  await merge.getByText('Filter and sort recipients', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Filter column', exact: true }).selectOption('Include');
  await merge.getByLabel('Contains', { exact: true }).fill('yes');
  await merge.getByRole('combobox', { name: 'Sort by', exact: true }).selectOption('Display Name');
  const panel = merge.locator('#merge-envelopes');
  await panel.getByText('Envelopes', { exact: true }).click();
  await panel.getByRole('combobox', { name: 'Envelope size', exact: true }).selectOption('dl');
  await panel.getByLabel('Return address', { exact: true }).fill('Quire Studio\n11 Oak Yard');
  await expect(panel.locator('#envelope-preview-delivery')).toContainText('Ada & Team');
  await expect(panel.locator('#envelope-summary')).toHaveText('2 envelopes, one per page.');
  await merge.getByLabel('Preview recipient', { exact: true }).fill('2');
  await expect(panel.locator('#envelope-preview-delivery')).toContainText('Zoë Tan');
  const download = async (name: string, filename: string) => {
    const downloading = page.waitForEvent('download');
    await merge.getByRole('button', { name, exact: true }).click();
    const path = info.outputPath(filename);
    await (await downloading).saveAs(path);
    return readFile(path);
  };
  const chosen = await JSZip.loadAsync(await download('Save envelope DOCX', 'selected-envelope.docx'));
  const one = await chosen.file('word/document.xml')!.async('string');
  expect(one).toContain('Zoë Tan');
  expect(one).not.toContain('Ada &amp; Team');
  const batchBytes = await download('Save all envelopes', 'mailing-envelopes.docx');
  const batch = await JSZip.loadAsync(batchBytes);
  const xml = await batch.file('word/document.xml')!.async('string');
  expect(xml).toContain('<w:pgSz w:w="12472" w:h="6236" w:orient="landscape" w:code="27"/>');
  expect(xml.match(/<w:tbl>/g)).toHaveLength(2);
  expect(xml.match(/<w:pageBreakBefore\b/g)).toHaveLength(1);
  expect(xml).toMatch(/Ada &amp; Team[^]*26 Grove Lane[^]*Zoë Tan[^]*88 Oak Avenue[^]*00402/);
  expect(xml).not.toMatch(/Omit Person|w:fldSimple/);
  const templateBytes = await download('Save envelope template', 'mailing-envelope-template.dotx');
  const template = await JSZip.loadAsync(templateBytes);
  expect(await template.file('[Content_Types].xml')!.async('string')).toContain(dotxMain);
  expect(await template.file('word/settings.xml')!.async('string')).toMatch(/<w:mainDocumentType w:val="envelopes"\/>[^]*<w:name w:val="Mail Street"\/>/);
  expect(template.file('word/_rels/settings.xml.rels')).toBeNull();
  const seed = await template.file('word/document.xml')!.async('string');
  expect(seed).toContain('ADDRESSBLOCK');
  expect(seed).not.toMatch(/Ada|Zoë|26 Grove Lane|88 Oak Avenue/);

  await panel.getByRole('combobox', { name: 'Delivery address source', exact: true }).selectOption('custom');
  const composed = panel.getByLabel('Delivery text and fields', { exact: true });
  await composed.fill('Attn: ');
  await panel.getByRole('combobox', { name: 'Envelope recipient column', exact: true }).selectOption('Display Name');
  await panel.getByRole('button', { name: 'Add field to envelope', exact: true }).click();
  await expect(composed).toHaveValue('Attn: {{Display Name}}');
  await expect(panel.locator('#envelope-preview-delivery')).toContainText('Attn: Zoë Tan');
  const custom = await JSZip.loadAsync(await download('Save envelope template', 'custom-envelope-template.dotx'));
  expect(await custom.file('word/document.xml')!.async('string')).toMatch(/MERGEFIELD &quot;Display Name&quot;/);

  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await openFile(page, 'Mailing envelopes.docx', batchBytes);
  await expect(editable(page)).toHaveCount(2);
  await expect(editable(page).first()).toContainText('Ada & Team');
  await expect(editable(page).last()).toContainText('Zoë Tan');
  await page.locator('#file-input').setInputFiles({ name: 'Reusable envelope.dotx', mimeType: dotxMime, buffer: templateBytes });
  await expect(page.locator('#doc-name')).toHaveValue('Reusable envelope');
  merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    ...recipients, buffer: Buffer.from(rows.map((row) => {
      const [person, street, ...rest] = row.split(',');
      return [street, person, ...rest].join(',');
    }).join('\n')),
  });
  const merged = await JSZip.loadAsync(await download('Save recipient DOCX', 'reused-envelope.docx'));
  expect(await merged.file('word/document.xml')!.async('string')).toMatch(/Zoë Tan[^]*88 Oak Avenue[^]*00402/);
  expect(await merged.file('word/settings.xml')!.async('string')).not.toContain('w:mailMerge');
});

test('reopens a full 30-label sheet and its continuation without an extra page', async ({ page }, info) => {
  await openWorkspace(page);
  const merge = await openMailMerge(page);
  const records = Array.from({ length: 31 }, (_, index) => 'Label ' + String(index + 1).padStart(2, '0'));
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'stock.csv', mimeType: 'text/csv', buffer: Buffer.from(['Name', ...records].join('\n')),
  });
  await merge.getByText('Mailing labels', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Label contents', exact: true }).selectOption('custom');
  await merge.getByLabel('Label text').fill('{{Name}}');
  await expect(merge.locator('#label-summary')).toHaveText('31 labels on 2 sheets.');
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save labels DOCX', exact: true }).click();
  const output = info.outputPath('letter-stock.docx');
  await (await downloading).saveAs(output);
  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await openFile(page, 'Letter stock.docx', await readFile(output));
  await expect(editable(page)).toHaveCount(2);
  await expect(editable(page).first()).toContainText('Label 30');
  await expect(editable(page).last()).toContainText('Label 31');
});

test('exports a reusable Word address-label template with one Next rule per following label', async ({ page }, info) => {
  await openWorkspace(page);
  const merge = await openMailMerge(page);
  const source = {
    name: 'address-labels.csv', mimeType: 'text/csv',
    buffer: Buffer.from('First name,Last name,Address line 1,City,ZIP,Country\nNia,Lee,11 Cedar Lane,Bristol,BS1 1AA,United Kingdom'),
  };
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(source);
  await merge.getByText('Mailing labels', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Label stock', exact: true }).selectOption('a4');
  await expect(merge.locator('#label-preview')).toContainText('11 Cedar Lane');
  await merge.getByLabel('Include country or region', { exact: true }).uncheck();
  await expect(merge.locator('#label-preview')).not.toContainText('United Kingdom');
  const download = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save label template', exact: true }).click();
  const output = info.outputPath('mailing-labels.dotx');
  await (await download).saveAs(output);
  const bytes = await readFile(output);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(dotxMain);
  expect(xml.match(/w:instr="ADDRESSBLOCK/g)).toHaveLength(24);
  expect(xml.match(/w:instr="NEXT"/g)).toHaveLength(23);
  expect(xml).toMatch(/<w:pgSz w:w="11906" w:h="16838"/);
  expect(xml).not.toMatch(/Cedar Lane|United Kingdom/);

  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await openFile(page, 'Mailing labels.dotx', bytes);
  await expect(page.getByLabel('Document name', { exact: true })).toHaveValue('Mailing labels');
  await expect(editable(page).first()).toContainText('Address block');
  await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(source);
  const merged = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save recipient DOCX', exact: true }).click();
  const saved = info.outputPath('reused-labels.docx');
  await (await merged).saveAs(saved);
  const personalized = await JSZip.loadAsync(await readFile(saved));
  const body = await personalized.file('word/document.xml')!.async('string');
  expect(body).toMatch(/Nia Lee[^]*11 Cedar Lane[^]*Bristol[^]*BS1 1AA/);
  expect(body).not.toContain('United Kingdom');
});

test('groups recipients in an imported Word label table using Next and Next If', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Label source');
  const template = await captureDocx(page, info, 'label-source.docx');
  const body = await template.file('word/document.xml')!.async('string');
  const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
  const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const instruction = (value: string) => `<w:r><w:instrText xml:space="preserve">${value}</w:instrText></w:r>`;
  const simple = (value: string, cached = '') =>
    `<w:fldSimple w:instr="${value}"><w:r><w:t>${cached}</w:t></w:r></w:fldSimple>`;
  const advanceIf = begin + instruction(' NEXTIF ') + begin + instruction(' MERGEFIELD Flag ') + end +
    instruction(' = "continue" ') + end;
  const label = simple('MERGEFIELD Name', 'Name') + simple('MERGESEQ', '1');
  const cell = (fields: string) => '<w:tc><w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr><w:p>' + fields + '</w:p></w:tc>';
  const table = '<w:tbl><w:tblPr><w:tblW w:w="8100" w:type="dxa"/></w:tblPr><w:tblGrid>' +
    '<w:gridCol w:w="2700"/>'.repeat(3) + '</w:tblGrid><w:tr>' +
    cell(label) + cell(advanceIf + label) + cell(simple('NEXT') + label) + '</w:tr></w:tbl><w:p/>';
  template.file('word/document.xml', body.replace(/(<w:body>)[^]*?(<w:sectPr\b)/, '$1' + table + '$2'));
  await openFile(page, 'Table labels.docx', await template.generateAsync({ type: 'nodebuffer' }));
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'labels.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Name,Flag\nAda,stop\nBen,continue\nCam,stop\nDan,stop\nEli,continue'),
  });
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await downloading).saveAs(info.outputPath('table-labels.zip'));
  const archive = await JSZip.loadAsync(await readFile(info.outputPath('table-labels.zip')));
  expect(Object.keys(archive.files)).toEqual(['Table labels - 1.docx', 'Table labels - 2.docx', 'Table labels - 5.docx']);
  const labels = await Promise.all(Object.values(archive.files).map(async (file) => {
    const doc = await JSZip.loadAsync(await file.async('nodebuffer'));
    const xml = await doc.file('word/document.xml')!.async('string');
    expect(xml).not.toMatch(/fldChar|fldSimple|instrText/);
    return Array.from(xml.matchAll(/<w:tc(?:\s[^>]*)?>([^]*?)<\/w:tc>/g),
      (entry) => Array.from(entry[1].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g), (text) => text[1]).join(''));
  }));
  expect(labels).toEqual([['Ada1', '', ''], ['Ben2', 'Cam3', 'Dan4'], ['Eli5', '', '']]);
});

test('reviews personalized emails and sends each through an authenticated SMTP relay', async ({ page, baseURL, request }) => {
  test.setTimeout(60_000);
  const storage = await mkdtemp(join(tmpdir(), 'quire-test-relay-'));
  let relay: Awaited<ReturnType<typeof startEmailFixture>> | undefined;
  try {
    relay = await startEmailFixture(storage, baseURL!);
    await openWorkspace(page);
    await blankDocument(page, 'Schedules');
    await page.keyboard.insertText('Hello ');
    let merge = await openMailMerge(page);
    await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
      name: 'emails.csv', mimeType: 'text/csv',
      buffer: Buffer.from('Name,Email,Group\nAda,ada@example.test,Send\nLin,lin@example.test,Send\nCris,refused@example.test,Send\nTest,invalid,Skip'),
    });
    await merge.getByRole('button', { name: 'Insert field', exact: true }).click();
    await expect(editable(page)).toContainText('«Name»');
    merge = await openMailMerge(page);
    await merge.getByText('Email merge', { exact: true }).click();
    await merge.getByLabel('Subject', { exact: true }).fill('Schedule {{Name}}');
    const prepare = merge.getByRole('button', { name: 'Prepare emails' });
    await prepare.click();
    await expect(merge.locator('#merge-status')).toHaveText('Recipient 4 needs one valid email address.');
    expect(relay.received).toHaveLength(0);
    await merge.getByText('Filter and sort recipients', { exact: true }).click();
    await merge.getByRole('combobox', { name: 'Filter column', exact: true }).selectOption('Group');
    await merge.getByLabel('Contains', { exact: true }).fill('Send');
    await merge.getByLabel('Attach the personalized Word document').check();
    await prepare.click();
    await expect(merge.getByLabel('Email message preview')).toContainText('Hello Ada');
    await expect(merge.locator('#email-progress')).toContainText('3 prepared');
    expect(relay.received).toHaveLength(0);
    const payloads: string[] = [];
    page.on('request', (sent) => {
      if (sent.url() === relay?.endpoint && sent.method() === 'POST') payloads.push(sent.postData()!);
    });
    await merge.getByLabel('Relay send endpoint').fill(relay.endpoint);
    await merge.getByLabel('Relay access token').fill(relay.token);
    await merge.getByRole('button', { name: 'Send prepared emails' }).click();
    await expect(merge.locator('#email-progress')).toHaveText('3 prepared · 2 accepted · 1 rejected · 0 unconfirmed');
    expect(relay.received.map(({ recipients }) => recipients)).toEqual([['ada@example.test'], ['lin@example.test']]);
    for (const [index, recipient] of ['Ada', 'Lin'].entries()) {
      const mime = relay.received[index].raw;
      expect(mime).toContain('Subject: Schedule ' + recipient);
      expect(mime).toContain('Hello ' + recipient);
      expect(mime).toContain('Content-Type: text/html');
      const document = /Content-Disposition: attachment;[^\r\n]+\r\n\r\n([A-Za-z0-9+/=\r\n]+)\r\n--/.exec(mime)?.[1];
      expect(document).toBeDefined();
      const docx = await JSZip.loadAsync(Buffer.from(document!, 'base64'));
      const xml = await docx.file('word/document.xml')!.async('string');
      expect(xml).toContain('>' + recipient + '</w:t>');
      expect(xml).not.toContain('MERGEFIELD');
    }
    expect(payloads).toHaveLength(3);
    await relay.restart();
    const data = JSON.parse(payloads[0]);
    const authorization = 'Bearer ' + relay.token;
    expect((await request.post(relay.endpoint, { data })).status()).toBe(401);
    const receipt = await request.post(relay.endpoint, { headers: { authorization }, data });
    expect(await receipt.json()).toEqual({ state: 'accepted' });
    expect((await request.post(relay.endpoint, { headers: { authorization }, data: { ...data, subject: 'Changed subject' } })).status()).toBe(409);
    expect((await request.post(relay.endpoint, { headers: { authorization, Origin: 'https://untrusted.example.test' }, data })).status()).toBe(403);
    expect(relay.received).toHaveLength(2);
  } finally {
    await relay?.close();
    await rm(storage, { recursive: true, force: true });
  }
});

test('authors a native Word barcode field and embeds only each recipient’s barcode in the merged DOCX', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Event badges');
  const csv = { name: 'badges.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Ticket URL\nhttps://example.test/ticket/ada\nhttps://example.test/ticket/lin') };
  let merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(csv);
  await merge.getByText('Barcodes', { exact: true }).click();
  await merge.getByRole('button', { name: 'Insert barcode field' }).click();
  await expect(editable(page)).toContainText('«Barcode: Ticket URL»');
  const template = await captureDocx(page, info, 'barcode-template.docx');
  expect(await template.file('word/document.xml')!.async('string')).toMatch(/MERGEBARCODE &quot;Ticket URL&quot; QR/);
  await openFile(page, 'Barcode template.docx', await template.generateAsync({ type: 'nodebuffer' }));
  await expect(editable(page)).toContainText('«Barcode: Ticket URL»');
  merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(csv);
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await downloading).saveAs(info.outputPath('barcodes.zip'));
  const archive = await JSZip.loadAsync(await readFile(info.outputPath('barcodes.zip')));
  const rendered = [];
  for (const [index, recipient] of ['ada', 'lin'].entries()) {
    const bytes = await archive.file(`Barcode template - ${index + 1}.docx`)!.async('nodebuffer');
    const result = await JSZip.loadAsync(bytes);
    const body = await result.file('word/document.xml')!.async('string');
    expect(body).toContain(`DISPLAYBARCODE "https://example.test/ticket/${recipient}" QR`);
    expect(body).not.toMatch(/MERGEBARCODE/);
    const images = result.file(/^word\/media\/quire-barcode-[^/]+\.png$/);
    expect(images).toHaveLength(1);
    const relations = await result.file('word/_rels/document.xml.rels')!.async('string');
    expect(relations).toContain('Target="' + images[0].name.slice(5) + '"');
    expect(await result.file('[Content_Types].xml')!.async('string')).toContain('Extension="png" ContentType="image/png"');
    const png = await images[0].async('nodebuffer');
    expect(png.subarray(0, 8)).toEqual(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
    rendered.push(png);
    if (!index) {
      const path = info.outputPath('barcode-ada.docx');
      await writeFile(path, bytes);
    }
  }
  expect(rendered[0]).not.toEqual(rendered[1]);
  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await openFile(page, 'Barcode Ada.docx', await readFile(info.outputPath('barcode-ada.docx')));
  await expect(page.locator('.superdoc-page img').first()).toBeVisible();
  const reopened = await captureDocx(page, info, 'barcode-reopened.docx');
  expect(await reopened.file('word/document.xml')!.async('string')).toContain('DISPLAYBARCODE');
  expect(reopened.file(/^word\/media\/[^/]+\.png$/)).toHaveLength(1);
});

test('merges imported Code 39 and Code 128 fields into a directory and identifies invalid values', async ({ page }, info) => {
  await openWorkspace(page);
  const template = await captureDocx(page, info, 'linear-barcode-base.docx');
  const xml = await template.file('word/document.xml')!.async('string');
  const field = (instruction: string) => `<w:fldSimple w:instr="${instruction}"><w:r><w:t>Barcode</w:t></w:r></w:fldSimple>`;
  const barcodes = '<w:p>' + field('MERGEBARCODE SKU CODE39 \\d \\t') + field('MERGEBARCODE Ticket CODE128 \\h 480 \\r 1') + '</w:p>';
  template.file('word/document.xml', xml.replace(/(<w:body\b[^>]*>)[\s\S]*?(<w:sectPr\b)/, '$1' + barcodes + '$2'));
  await openFile(page, 'Stock tags.docx', await template.generateAsync({ type: 'nodebuffer' }));
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'stock.csv', mimeType: 'text/csv', buffer: Buffer.from('SKU,Ticket\nABC-1,0101\nABC-1,0202\ninvalid,0303'),
  });
  await merge.getByText('Directory merge', { exact: true }).click();
  await merge.getByRole('button', { name: 'Save directory DOCX' }).click();
  await expect(merge.getByRole('status')).toContainText('Recipient 3 needs a valid Code 39 value in “SKU”.');
  await merge.getByLabel('Last recipient', { exact: true }).fill('2');
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save directory DOCX' }).click();
  const path = info.outputPath('linear-barcode-directory.docx');
  await (await downloading).saveAs(path);
  const directory = await JSZip.loadAsync(await readFile(path));
  const body = await directory.file('word/document.xml')!.async('string');
  expect(body.match(/DISPLAYBARCODE "ABC-1" CODE39/g)).toHaveLength(2);
  expect(body).toContain('DISPLAYBARCODE "0101" CODE128 \\h 480 \\r 1');
  expect(body).toContain('DISPLAYBARCODE "0202" CODE128 \\h 480 \\r 1');
  expect(body).not.toContain('0303');
  expect(directory.file(/^word\/media\/quire-barcode-[^/]+\.png$/)).toHaveLength(3);
  const ids = [...body.matchAll(/<wp:docPr id="([^"]+)"/g)].map((entry) => entry[1]);
  expect(ids).toHaveLength(4);
  expect(new Set(ids).size).toBe(4);
});

test('authors and merges retail, shipping, and postal Word barcode fields', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Shipping labels');
  const columns = ['Codabar', 'Retail', 'Compressed', 'Article', 'Repair', 'Short', 'Package', 'Postal'];
  const first = ['0102-7', '03600029145', '123456', '4006381333931', '4006381333932', '9638507', '1001234500001', '1540031A2-3'];
  const broken = first.with(3, '4006381333932');
  const source = { name: 'labels.csv', mimeType: 'text/csv',
    buffer: Buffer.from([columns, first, broken].map((values) => values.join(',')).join('\n')) };
  let merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(source);
  await merge.getByText('Barcodes', { exact: true }).click();
  await merge.getByLabel('Barcode type').selectOption('NW7');
  await merge.getByRole('button', { name: 'Insert barcode field' }).click();
  await expect(editable(page)).toContainText('«Barcode: Codabar»');

  const template = await captureDocx(page, info, 'retail-barcode-template.docx');
  const bodyPath = 'word/document.xml';
  const original = await template.file(bodyPath)!.async('string');
  expect(original).toContain('MERGEBARCODE &quot;Codabar&quot; NW7 \\d');
  const fields = [
    ['Retail', 'UPCA'], ['Compressed', 'UPCE'], ['Article', 'EAN13'], ['Repair', 'EAN13 \\x'],
    ['Short', 'EAN8'], ['Article', 'JAN13'], ['Short', 'JAN8'], ['Package', 'ITF14'],
    ['Package', 'CASE'], ['Postal', 'JPPOST'],
  ];
  const paragraphs = fields.map(([column, type]) => `<w:p><w:fldSimple w:instr="MERGEBARCODE ${column} ${type}"><w:r><w:t>Barcode</w:t></w:r></w:fldSimple></w:p>`).join('');
  template.file(bodyPath, original.replace(/<w:sectPr\b/, paragraphs + '$&'));
  await openFile(page, 'Shipping template.docx', await template.generateAsync({ type: 'nodebuffer' }));
  merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(source);
  await merge.getByText('Directory merge', { exact: true }).click();
  await merge.getByRole('button', { name: 'Save directory DOCX' }).click();
  await expect(merge.getByRole('status')).toContainText('Recipient 2 needs a valid EAN-13 value in “Article”.');
  await merge.getByLabel('Last recipient', { exact: true }).fill('1');
  const download = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save directory DOCX' }).click();
  const path = info.outputPath('retail-shipping-barcodes.docx');
  await (await download).saveAs(path);
  const result = await JSZip.loadAsync(await readFile(path));
  const body = await result.file(bodyPath)!.async('string');
  expect(body).toContain('DISPLAYBARCODE "0102-7" NW7 \\d');
  for (const [column, type] of fields) expect(body).toContain(`DISPLAYBARCODE "${first[columns.indexOf(column)]}" ${type}`);
  const encoded = await Promise.all(result.file(/^word\/media\/quire-barcode-[^/]+\.png$/).map((image) => image.async('nodebuffer')));
  expect(encoded).toHaveLength(11);
  for (const image of encoded) expect(image.subarray(0, 8)).toEqual(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
  expect(encoded[3]).toEqual(encoded[4]); // A supplied incorrect EAN-13 check digit is repaired.
  expect(encoded[3]).toEqual(encoded[6]); // JAN-13 is the same symbol as EAN-13.
  expect(encoded[5]).toEqual(encoded[7]);
  expect(encoded[8]).toEqual(encoded[9]);
  const postalBars = await page.evaluate(async (bytes) => {
    const image = await createImageBitmap(new Blob([Uint8Array.from(bytes)], { type: 'image/png' }));
    const canvas = document.createElement('canvas');
    canvas.width = image.width;
    canvas.height = image.height;
    const context = canvas.getContext('2d')!;
    context.drawImage(image, 0, 0);
    const { data } = context.getImageData(0, Math.floor(image.height / 2), image.width, 1);
    return Array.from({ length: image.width }, (_, x) => x).filter((x) => data[4 * x] < 128 && (x === 0 || data[4 * (x - 1)] >= 128)).length;
  }, [...encoded[10]]);
  // This address has check digit zero. Both guards use two bars and all 21
  // postal and check characters use three bars each.
  expect(postalBars).toBe(67);
});

test('authors a Word directory template and merges a sorted recipient range into one document', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Community directory');
  await page.keyboard.insertText('Member: ');
  const csv = { name: 'directory.csv', mimeType: 'text/csv', buffer: Buffer.from('Person,Rank,Include\nZoë,30,yes\nOmit,5,no\nAda,10,yes\nLin,20,yes') };
  let merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(csv);
  await expect(merge.getByText('4 recipients loaded')).toBeVisible();
  await merge.getByRole('button', { name: 'Insert field', exact: true }).click();
  await expect(editable(page)).toContainText('«Person»');
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  merge = await openMailMerge(page);
  await merge.getByText('Directory merge', { exact: true }).click();
  const download = async (label: string, name: string) => {
    const downloading = page.waitForEvent('download');
    await merge.getByRole('button', { name: label, exact: true }).click();
    const path = info.outputPath(name);
    await (await downloading).saveAs(path);
    return readFile(path);
  };
  const templateBytes = await download('Save directory template', 'community-directory.dotx');
  const template = await JSZip.loadAsync(templateBytes);
  expect(await template.file('[Content_Types].xml')!.async('string')).toContain(dotxMain);
  const settingsPart = template.file(/^word\/(?:settings|quire-directory-settings)\.xml$/)[0];
  expect(await settingsPart.async('string')).toContain('w:val="catalog"');
  expect(await settingsPart.async('string')).not.toMatch(/dataSource|connectString|query/);
  expect(await template.file('word/document.xml')!.async('string')).toMatch(/MERGEFIELD[^<]*Person/);
  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await page.locator('#file-input').setInputFiles({ name: 'Directory template.dotx', mimeType: dotxMime, buffer: templateBytes });
  await expect(page.locator('#doc-name')).toHaveValue('Directory template');
  merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(csv);
  await merge.getByText('Filter and sort recipients', { exact: true }).click();
  await merge.getByRole('combobox', { name: 'Filter column', exact: true }).selectOption('Include');
  await merge.getByLabel('Contains', { exact: true }).fill('yes');
  await merge.getByRole('combobox', { name: 'Sort by', exact: true }).selectOption('Rank');
  await merge.getByText('Directory merge', { exact: true }).click();
  await merge.getByLabel('First recipient', { exact: true }).fill('2');
  await merge.getByLabel('Last recipient', { exact: true }).fill('4');
  await merge.getByRole('button', { name: 'Save directory DOCX', exact: true }).click();
  await expect(merge.getByRole('status')).toContainText('Choose a directory range');
  await merge.getByLabel('Last recipient', { exact: true }).fill('3');
  const result = await download('Save directory DOCX', 'community-directory.docx');
  const directory = await JSZip.loadAsync(result);
  const xml = await directory.file('word/document.xml')!.async('string');
  expect(xml).toMatch(/Member:[^]*Lin[^]*Member:[^]*Zoë/);
  expect(xml).not.toMatch(/Ada|Omit|MERGEFIELD|pageBreakBefore/);
  for (const part of directory.file(/^word\/(?:settings|quire-directory-settings)\.xml$/)) {
    expect(await part.async('string')).not.toContain('w:mailMerge');
  }
  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await openFile(page, 'Published directory.docx', result);
  await expect(editable(page)).toHaveCount(1);
  await expect(editable(page)).toContainText(/Lin.*Zoë/s);
});

async function addWordFooter(template: JSZip, content: string) {
  const xmlBody = await template.file('word/document.xml')!.async('string');
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  template.file('word/document.xml', xmlBody.replace(/<w:sectPr\b[^>]*>/, '$&' +
    `<w:footerReference xmlns:r="${r}" w:type="default" r:id="rIdQuireFixtureFooter"/>`));
  const relations = await template.file('word/_rels/document.xml.rels')!.async('string');
  template.file('word/_rels/document.xml.rels', relations.replace('</Relationships>',
    `<Relationship Id="rIdQuireFixtureFooter" Type="${r}/footer" Target="footer1.xml"/></Relationships>`));
  const types = await template.file('[Content_Types].xml')!.async('string');
  template.file('[Content_Types].xml', types.replace('</Types>',
    '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'));
  template.file('word/footer1.xml', `<w:ftr xmlns:w="${w}"><w:p>${content}</w:p></w:ftr>`);
}

test('joins directory table rows with one heading, numbering, local references and first-entry footer', async ({ page }, info) => {
  await openWorkspace(page);
  const seed = await captureDocx(page, info, 'directory-base.docx');
  const body = await seed.file('word/document.xml')!.async('string');
  const simple = (field: string) => `<w:fldSimple w:instr="${field}"><w:r><w:t>Field</w:t></w:r></w:fldSimple>`;
  const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="4200" w:type="dxa"/></w:tcPr><w:p>${content}</w:p></w:tc>`;
  const heading = '<w:tr><w:trPr><w:tblHeader/></w:trPr>' +
    cell('<w:r><w:rPr><w:b/></w:rPr><w:t>Member heading</w:t></w:r>') + cell('<w:r><w:t>Sequence</w:t></w:r>') + '</w:tr>';
  const bookmark = '<w:bookmarkStart w:id="8" w:name="MemberAnchor"/>' + simple('MERGEFIELD Person') + '<w:bookmarkEnd w:id="8"/>';
  const reference = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> PAGEREF Member</w:instrText></w:r>' +
    '<w:r><w:instrText xml:space="preserve">Anchor \\h </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Page</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const link = '<w:hyperlink w:anchor="MemberAnchor"><w:r><w:t>Jump</w:t></w:r></w:hyperlink>';
  const entry = '<w:tr>' + cell(bookmark) + cell(simple('MERGESEQ') + link + simple('REF MemberAnchor') + reference) + '</w:tr>';
  const table = '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="8400"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="4200"/><w:gridCol w:w="4200"/></w:tblGrid>' + heading + entry + '</w:tbl><w:p/>';
  seed.file('word/document.xml', body.replace(/(<w:body\b[^>]*>)[\s\S]*?(<w:sectPr\b)/, '$1' + table + '$2'));
  await addWordFooter(seed, '<w:r><w:t>First entry: </w:t></w:r>' + simple('MERGEFIELD Person'));
  await openFile(page, 'Members.docx', await seed.generateAsync({ type: 'nodebuffer' }));
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'members.csv', mimeType: 'text/csv', buffer: Buffer.from('Person\nAda\nLin\nZoë'),
  });
  await merge.getByText('Directory merge', { exact: true }).click();
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save directory DOCX', exact: true }).click();
  const output = info.outputPath('table-directory.docx');
  await (await downloading).saveAs(output);
  const bytes = await readFile(output);
  const doc = await JSZip.loadAsync(bytes);
  const xml = await doc.file('word/document.xml')!.async('string');
  expect(xml.match(/<w:tbl>/g)).toHaveLength(1);
  expect(xml.match(/<w:tr(?:\s[^>]*)?>/g)).toHaveLength(4);
  expect(xml.match(/Member heading/g)).toHaveLength(1);
  expect(xml).toMatch(/>Ada<\/w:t>[^]*>1<\/w:t>[^]*>Lin<\/w:t>[^]*>2<\/w:t>[^]*>Zoë<\/w:t>[^]*>3<\/w:t>/);
  expect(xml).not.toMatch(/MERGEFIELD|MERGESEQ/);
  const startIds = [...xml.matchAll(/<w:bookmarkStart\b[^>]*w:id="([^"]+)"/g)].map((match) => match[1]);
  const endIds = [...xml.matchAll(/<w:bookmarkEnd\b[^>]*w:id="([^"]+)"/g)].map((match) => match[1]);
  expect(startIds).toHaveLength(3);
  expect(new Set(startIds).size).toBe(3);
  expect(endIds).toEqual(startIds);
  const names = [...xml.matchAll(/<w:bookmarkStart\b[^>]*w:name="([^"]+)"/g)].map((match) => match[1]);
  expect(names).toHaveLength(3);
  expect(new Set(names).size).toBe(3);
  for (const [index, row] of [...xml.matchAll(/<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/g)].slice(1).entries()) {
    const name = names[index];
    expect(row[1]).toContain('w:anchor="' + name + '"');
    const instructions = [...row[1].matchAll(/<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g)].map((match) => match[1]).join('');
    expect(instructions.trim()).toBe(`REF ${name} PAGEREF ${name} \\h`);
  }
  const footer = await doc.file(/^word\/footer[^/]*\.xml$/)[0].async('string');
  expect(footer).toMatch(/First entry: [^]*Ada/);
  expect(footer).not.toMatch(/Lin|Zoë|MERGEFIELD/);
  await merge.getByRole('button', { name: 'Done', exact: true }).click();
  await openFile(page, 'Merged members.docx', bytes);
  await expect(editable(page)).toHaveCount(1);
  await expect(editable(page)).toContainText('Zoë');
});

test('merges a native conditional footer with wildcard matching and fields in a result', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Footer template');
  const template = await captureDocx(page, info, 'footer-source.docx');
  const boundary = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const instr = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
  const field = (name: string) => boundary('begin') + instr(` MERGEFIELD ${name} `) + boundary('end');
  await addWordFooter(template, boundary('begin') + instr(' IF "') +
    field('Region') + instr('" = "N?rth*" "Hello ') + field('Name') + instr('" ') + boundary('separate') +
    '<w:r><w:rPr><w:b/></w:rPr><w:t>Regional greeting</w:t></w:r>' + boundary('end'));
  await openFile(page, 'Conditional footer.docx', await template.generateAsync({ type: 'nodebuffer' }));
  await expect(editable(page)).toContainText('Regional greeting');
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'regions.csv', mimeType: 'text/csv', buffer: Buffer.from('Region,Name\nNorthwest,Ada\nSouth,Lin'),
  });
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await (await downloading).saveAs(info.outputPath('footer-results.zip'));
  const archive = await JSZip.loadAsync(await readFile(info.outputPath('footer-results.zip')));
  const [first, second] = await Promise.all(Object.values(archive.files).map(async (file) => {
    const document = await JSZip.loadAsync(await file.async('nodebuffer'));
    return document.file(/^word\/footer[^/]*\.xml$/)[0].async('string');
  }));
  expect(first).toMatch(/<w:b\b[^]*?Hello Ada/);
  expect(second).not.toMatch(/Hello|Lin|fldChar|Regional greeting/);
});

test('authors Word mail merge prompts, reuses an Ask answer, and cancels an export without downloading', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Meeting invitations');
  const csv = { name: 'invitees.csv', mimeType: 'text/csv', buffer: Buffer.from('First name\nAda\nLin') };
  let merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(csv);
  await expect(merge.locator('#merge-preview')).toContainText('Ada');
  const group = merge.locator('#merge-prompts');
  async function insertRule(kind: string, configure: () => Promise<void>) {
    if (!await group.evaluate((details: HTMLDetailsElement) => details.open)) await group.locator('summary').click();
    await group.getByRole('combobox', { name: 'Rule type', exact: true }).selectOption(kind);
    await configure();
    await group.getByRole('button', { name: 'Insert prompt or bookmark' }).click();
    await expect(merge).toBeHidden();
  }
  await insertRule('ASK', async () => {
    await group.getByLabel('Bookmark name', { exact: true }).fill('MeetingDate');
    await group.getByLabel('Prompt text', { exact: true }).fill('When is the meeting?');
    await group.getByLabel('Ask once per export').check();
  });
  await expect(editable(page)).toContainText('«Ask MeetingDate»');
  await openMailMerge(page);
  await insertRule('REF', async () => {});
  await expect(editable(page)).toContainText('«MeetingDate»');
  await openMailMerge(page);
  await insertRule('REF', async () => {});
  await openMailMerge(page);
  await insertRule('FILLIN', async () => {
    await group.getByLabel('Prompt text', { exact: true }).fill('What is the personal note?');
    await group.getByLabel('Ask once per export').uncheck();
    await group.getByLabel('Use a default answer').check();
    await group.getByLabel('Default answer', { exact: true }).fill('General update');
  });
  await expect(editable(page)).toContainText('«Fill in»');
  const template = await saveFromFileMenu(page, info, 'Save Word template (.dotx)…', 'Meeting invitations.dotx');
  const draft = await JSZip.loadAsync(template);
  const native = await draft.file('word/document.xml')!.async('string');
  const instructions = await page.evaluate((xml) => {
    const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    return Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS(word, 'instrText'),
      (instruction) => instruction.textContent?.trim());
  }, native);
  expect(instructions).toEqual(['ASK MeetingDate "When is the meeting?" \\o', 'REF MeetingDate', 'REF MeetingDate',
    'FILLIN "What is the personal note?" \\d "General update"']);

  await page.locator('#file-input').setInputFiles({ name: 'Invitation template.dotx', mimeType: dotxMime, buffer: template });
  await expect(page.locator('#doc-name')).toHaveValue('Invitation template');
  merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles(csv);
  const answers = page.getByRole('dialog', { name: 'Answer mail merge prompt' });
  const answer = answers.getByRole('textbox', { name: 'Answer', exact: true });
  const saveAll = merge.getByRole('button', { name: 'Save all as ZIP' });
  const continued = answers.getByRole('button', { name: 'Continue merge' });
  const downloads: string[] = [];
  page.on('download', (file) => downloads.push(file.suggestedFilename()));
  await saveAll.click();
  await expect(answers).toContainText('When is the meeting?');
  await answers.getByRole('button', { name: 'Cancel merge' }).click();
  await expect(merge.getByRole('status')).toHaveText('Merge canceled.');
  expect(downloads).toEqual([]);

  const downloading = page.waitForEvent('download');
  await saveAll.click();
  await expect(answers).toContainText('Applies to the whole export');
  await answer.fill('11 January & 12 January');
  await continued.click();
  await expect(answers).toContainText('Recipient 1 · Ada');
  await expect(answer).toHaveValue('General update');
  await answer.fill('Bring a notebook.\nCheck in at reception.');
  await continued.click();
  await expect(answers).toContainText('Recipient 2 · Lin');
  await expect(answer).toHaveValue('General update');
  await continued.click();
  await (await downloading).saveAs(info.outputPath('prompt-answers.zip'));
  const archive = await JSZip.loadAsync(await readFile(info.outputPath('prompt-answers.zip')));
  expect(Object.keys(archive.files)).toEqual(['Invitation template - 1.docx', 'Invitation template - 2.docx']);
  for (const [index, file] of Object.values(archive.files).entries()) {
    const bytes = await file.async('nodebuffer');
    await writeFile(info.outputPath(file.name), bytes);
    const doc = await JSZip.loadAsync(bytes);
    const xml = await doc.file('word/document.xml')!.async('string');
    expect(xml.match(/11 January &amp; 12 January/g)).toHaveLength(2);
    expect(xml).not.toMatch(/fldChar|instrText|fldSimple|When is the meeting/);
    if (index === 0) expect(xml).toMatch(/Bring a notebook\.<\/w:t><w:br\/><w:t[^>]*>Check in at reception\./);
    else expect(xml).toContain('General update');
  }
});

test('merges imported nested prompts and bookmark values in field order after record selection', async ({ page }, info) => {
  await openWorkspace(page);
  const template = await captureDocx(page, info, 'prompt-import-base.docx');
  const xml = await template.file('word/document.xml')!.async('string');
  const boundary = (type: string) => '<w:r><w:fldChar w:fldCharType="' + type + '"/></w:r>';
  const instruction = (code: string) => '<w:r><w:instrText xml:space="preserve">' + code + '</w:instrText></w:r>';
  const parsed = (...codes: string[]) => boundary('begin') + codes.join('') + boundary('end');
  const field = (code: string) => parsed(instruction(code));
  const contents = [
    parsed(instruction(' SET Audience "From '), field(' MERGEFIELD Name '), instruction('" ')),
    field(' REF Audience \\* Upper '),
    parsed(instruction(' IF '), field(' MERGEFIELD Region '), instruction(' = "North" "'),
      field(' FILLIN "Northern note?" '), instruction('" "No note" ')),
    field(' SET Audience "All guests" '), field(' REF Audience '),
    parsed(instruction(' SKIPIF '), field(' MERGEFIELD Region '), instruction(' = "Skip" ')),
  ];
  template.file('word/document.xml', xml.replace(/(<w:body\b[^>]*>)[\s\S]*?(<w:sectPr\b)/, '$1<w:p>' + contents.join('</w:p><w:p>') + '</w:p>$2'));
  await addWordFooter(template, field(' REF Audience \\* Lower '));
  await openFile(page, 'Imported prompts.docx', await template.generateAsync({ type: 'nodebuffer' }));
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'regions.csv', mimeType: 'text/csv', buffer: Buffer.from('Name,Region\nOmit,Skip\nAda,North\nLin,South\nBen,North'),
  });
  await expect(merge.locator('#merge-preview')).toContainText('Omit');
  const answers = page.getByRole('dialog', { name: 'Answer mail merge prompt' });
  const answer = answers.getByRole('textbox', { name: 'Answer', exact: true });
  const continued = answers.getByRole('button', { name: 'Continue merge' });
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save all as ZIP' }).click();
  await expect(answers).toContainText('Northern note?');
  await expect(answers).toContainText('Recipient 2');
  await answer.fill('Winter details');
  await continued.click();
  await expect(answers).toContainText('Recipient 4');
  await expect(answer).toHaveValue('Winter details');
  await answer.fill('Snow plan');
  await continued.click();
  await (await downloading).saveAs(info.outputPath('imported-prompt-answers.zip'));
  const archive = await JSZip.loadAsync(await readFile(info.outputPath('imported-prompt-answers.zip')));
  expect(Object.keys(archive.files)).toEqual(['Imported prompts - 2.docx', 'Imported prompts - 3.docx', 'Imported prompts - 4.docx']);
  const [ada, lin, ben] = await Promise.all(Object.values(archive.files).map(async (file) => {
    const doc = await JSZip.loadAsync(await file.async('nodebuffer'));
    const xml = await doc.file('word/document.xml')!.async('string');
    const footer = await doc.file(/^word\/footer[^/]*\.xml$/)[0].async('string');
    expect(footer).toContain('all guests');
    expect(footer).not.toMatch(/fldChar|instrText|fldSimple/);
    expect(xml).not.toMatch(/fldChar|instrText|fldSimple|Omit/);
    expect(xml).toContain('All guests');
    return xml;
  }));
  expect(ada).toMatch(/FROM ADA[\s\S]*Winter details/);
  expect(lin).toMatch(/FROM LIN[\s\S]*No note/);
  expect(ben).toMatch(/FROM BEN[\s\S]*Snow plan/);
});

test('creates independent drafts from the template gallery and exports the original table', async ({ page }, info) => {
  await openWorkspace(page);
  await page.setViewportSize({ width: 440, height: 835 });
  const gallery = page.getByRole('dialog', { name: 'Templates' });
  async function openGallery() {
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Templates…', exact: true }).click();
    await expect(gallery).toBeVisible();
  }
  await openGallery();
  await expect(gallery.getByRole('button', { name: 'Documentary storyboard', exact: true })).toBeVisible();
  await gallery.getByRole('combobox', { name: 'Category' }).selectOption('Reporting');
  await expect(gallery.getByRole('button', { name: 'Documentary storyboard', exact: true })).toBeHidden();
  await gallery.getByRole('button', { name: 'Site visit report', exact: true }).click();
  const name = page.getByRole('textbox', { name: 'Document name' });
  await expect(name).toHaveValue('Site visit report');
  await expect(editable(page)).toContainText('Photo or video filename');
  await name.fill('Central site inspection');
  await name.press('Enter');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await openGallery();
  await gallery.getByRole('button', { name: 'Site visit report', exact: true }).click();
  await expect(name).toHaveValue('Site visit report');
  const file = await captureDocx(page, info, 'site-visit-template.docx');
  const body = await file.file('word/document.xml')!.async('string');
  expect(body).toMatch(/<w:tbl>[\s\S]*?Photo or video filename[\s\S]*?<\/w:tbl>/);
  expect(body).toContain('Use Document');
  await page.reload();
  await expect(name).toHaveValue('Site visit report');
  const sidebar = page.getByRole('complementary', { name: 'Document sidebar' });
  await page.getByRole('button', { name: 'Toggle document sidebar' }).click();
  await expect(sidebar.getByRole('button', { name: 'Central site inspection', exact: true })).toBeVisible();
});

test('searches template names and headings across the expanded gallery and exports a launch plan', async ({ page }, info) => {
  await openWorkspace(page);
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Templates…', exact: true }).click();
  const gallery = page.getByRole('dialog', { name: 'Templates' });
  const search = gallery.getByRole('searchbox', { name: 'Search templates' });
  const category = gallery.getByRole('combobox', { name: 'Category' });
  await search.fill('resume');
  await expect(gallery.getByRole('button', { name: 'One-page résumé', exact: true })).toBeVisible();
  await category.selectOption('Operations');
  await expect(gallery.getByRole('status')).toHaveText('No templates match your search.');
  await search.fill('');
  await expect(gallery.getByRole('button', { name: 'Service handoff', exact: true })).toBeVisible();
  await category.selectOption('Planning');
  await search.fill('launch readiness checks');
  await expect(gallery.locator('.template-card:visible')).toHaveCount(1);
  await gallery.getByRole('button', { name: 'Product launch plan', exact: true }).click();
  await expect(editable(page)).toContainText('Readiness checks');
  const docx = await captureDocx(page, info, 'product-launch-plan.docx');
  const body = await docx.file('word/document.xml')!.async('string');
  expect(body).toMatch(/<w:tbl>[\s\S]*?Evidence required[\s\S]*?<\/w:tbl>/);
  expect(body).toContain('Monitor and respond');
});

test('starts a facilitator guide from Education and reuses its Word template', async ({ page }, info) => {
  await openWorkspace(page);
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Templates…', exact: true }).click();
  const gallery = page.getByRole('dialog', { name: 'Templates' });
  await gallery.getByRole('combobox', { name: 'Category' }).selectOption('Education');
  await expect(gallery.getByRole('button', { name: 'Lesson plan', exact: true })).toBeVisible();
  await expect(gallery.getByRole('button', { name: 'Study guide', exact: true })).toBeVisible();
  await expect(gallery.getByRole('button', { name: 'Grant proposal', exact: true })).toBeHidden();
  await gallery.getByRole('searchbox', { name: 'Search templates' }).fill('facilitator cues');
  await expect(gallery.getByRole('button', { name: 'Lesson plan', exact: true })).toBeHidden();
  await gallery.getByRole('button', { name: 'Workshop facilitator guide', exact: true }).click();
  await expect(editable(page)).toContainText('Participant activity');
  const name = 'Workshop facilitator guide.dotx';
  const buffer = await saveFromFileMenu(page, info, 'Save Word template (.dotx)…', name);
  const word = await JSZip.loadAsync(buffer);
  expect(await word.file('[Content_Types].xml')!.async('string')).toContain(dotxMain);
  expect(await word.file('word/document.xml')!.async('string')).toMatch(/<w:tbl>[\s\S]*?Participant activity[\s\S]*?<\/w:tbl>/);
  await page.locator('#file-input').setInputFiles({ name: 'Community workshop.dotx', mimeType: dotxMime, buffer });
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Community workshop');
  await expect(editable(page)).toContainText('If the group needs more time');
});

test('opens a password-protected Word file locally and keeps the current draft when canceled', async ({ page }, info) => {
  test.setTimeout(100_000);
  await openWorkspace(page);
  const file = {
    name: 'Password sample.docx', mimeType,
    buffer: Buffer.from(await readFile(new URL('./fixtures/password-protected.docx.base64', import.meta.url), 'utf8'), 'base64'),
  };
  const dialog = page.getByRole('dialog', { name: 'Open password-protected Word file' });
  await page.locator('#file-input').setInputFiles(file);
  await expect(dialog).toBeVisible();
  const password = dialog.getByLabel('Document password', { exact: true });
  await password.fill('Quire fixture 2026!');
  await dialog.getByRole('button', { name: 'Open protected file' }).click();
  await expect(dialog.getByRole('status')).toHaveText('Unlocking the document…');
  await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(page.locator('#canvas')).toHaveAttribute('aria-busy', 'false');
  await expect(page.locator('#doc-name')).toHaveValue('Welcome to Quire');

  await page.locator('#file-input').setInputFiles(file);
  await password.fill('deliberately incorrect');
  await dialog.getByRole('button', { name: 'Open protected file' }).click();
  await expect(dialog.getByRole('status')).toHaveText('The document password is incorrect.', { timeout: 45_000 });
  await expect(password).toHaveValue('');
  await password.fill('Quire fixture 2026!');
  await dialog.getByRole('button', { name: 'Open protected file' }).click();
  await expect(dialog).not.toBeVisible({ timeout: 45_000 });
  await expect(page.locator('#doc-name')).toHaveValue('Password sample');
  await expect(editable(page)).toContainText('Quire password test document');
  const output = await captureDocx(page, info, 'unlocked-draft.docx');
  expect(await output.file('word/document.xml')!.async('string')).toContain('Quire password test document');
});

test('saves an authenticated password-protected DOCX and reopens the complete copy', async ({ page }, info) => {
  test.setTimeout(120_000);
  await openWorkspace(page);
  await blankDocument(page, 'Confidential brief');
  await page.keyboard.insertText('Only the intended reader can unlock this brief.');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
  const attachments = page.getByRole('dialog', { name: 'Document attachments' });
  const note = Buffer.from('Keep this attachment alongside the brief.');
  await attachments.getByLabel('Select attachments').setInputFiles({ name: 'Notes.txt', mimeType: 'text/plain', buffer: note });
  await expect(attachments.locator('#attachment-status')).toHaveText('Attachment added.');
  await attachments.getByRole('button', { name: 'Done', exact: true }).click();

  const password = 'Chèvre 🔐 Example!';
  const save = page.getByRole('dialog', { name: 'Save password-protected DOCX' });
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Save password-protected DOCX…', exact: true }).click();
  await save.getByLabel('Password', { exact: true }).fill(password);
  await save.getByLabel('Confirm password').fill('A different password');
  await save.getByRole('button', { name: 'Save protected copy' }).click();
  await expect(save.getByRole('status')).toHaveText('The passwords do not match.');
  await save.getByLabel('Confirm password').fill(password);
  const download = page.waitForEvent('download');
  await save.getByRole('button', { name: 'Save protected copy' }).click();
  const encrypted = await download;
  expect(['Confidential brief.docx', 'Confidential_brief.docx']).toContain(encrypted.suggestedFilename());
  await expect(page.locator('#word-protect-password')).toHaveValue('');
  await expect(page.locator('#word-protect-confirm')).toHaveValue('');
  // The encrypted Office file is a compound container. Only the decrypted
  // OOXML export belongs in the ZIP package inspection suite.
  const path = info.outputPath('password-protected-office.bin');
  await encrypted.saveAs(path);
  const bytes = await readFile(path);
  expect(bytes.subarray(0, 8)).toEqual(Buffer.from('d0cf11e0a1b11ae1', 'hex'));
  const storage = CFB.read(bytes, { type: 'buffer' });
  expect(Buffer.from(CFB.find(storage, '/EncryptionInfo')!.content!).subarray(0, 8)).toEqual(Buffer.from('0400040040000000', 'hex'));
  expect(CFB.find(storage, '/\u0006DataSpaces/DataSpaceMap')).toBeTruthy();

  const open = page.getByRole('dialog', { name: 'Open password-protected Word file' });
  await page.locator('#file-input').setInputFiles({ name: 'Protected readback.docx', mimeType, buffer: bytes });
  const unlock = open.getByLabel('Document password');
  await unlock.fill('deliberately incorrect');
  await open.getByRole('button', { name: 'Open protected file' }).click();
  await expect(open.getByRole('status')).toHaveText('The document password is incorrect.', { timeout: 45_000 });
  await unlock.fill(password);
  await open.getByRole('button', { name: 'Open protected file' }).click();
  await expect(page.locator('#doc-name')).toHaveValue('Protected readback', { timeout: 45_000 });
  await expect(editable(page)).toContainText('Only the intended reader can unlock this brief.');
  const readback = await captureDocx(page, info, 'protected-copy-readback.docx');
  const [payload] = readback.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  expect(await payload.async('nodebuffer')).toEqual(note);

  const damaged = CFB.find(storage, '/EncryptedPackage')!.content!;
  damaged[damaged.length - 1] ^= 1;
  await page.locator('#file-input').setInputFiles({ name: 'Tampered copy.docx', mimeType,
    buffer: Buffer.from(CFB.write(storage, { type: 'array' })) });
  await unlock.fill(password);
  await open.getByRole('button', { name: 'Open protected file' }).click();
  await expect(page.locator('#notice')).toContainText('could not unlock this Word file', { timeout: 45_000 });
  await expect(page.locator('#doc-name')).toHaveValue('Protected readback');
});

test('imports Strict Word documents and templates with their table, footer, measures, and hyperlink', async ({ page }, info) => {
  await openWorkspace(page);
  const template = await captureDocx(page, info, 'strict-template-base.docx');
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const strictWord = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
  const strictRels = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
  const read = (part: string) => template.file(part)!.async('string');
  const visit = (part: string, update: (source: string) => string) => read(part).then((source) => { template.file(part, update(source)); });
  await addWordFooter(template, '<w:r><w:t>Strict running footer</w:t></w:r>');
  await visit('word/document.xml', (source) => source
    .replace(/(<w:body\b[^>]*>)[\s\S]*?(<w:sectPr\b)/, '$1' +
      '<w:p><w:r><w:t>Strict project schedule</w:t></w:r></w:p>' +
      `<w:p><w:hyperlink r:id="rIdStrictText"><w:r><w:t>${strictWord}</w:t></w:r></w:hyperlink></w:p>` +
      '<w:tbl><w:tblPr><w:tblW w:w="60%" w:type="pct"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2in"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2in" w:type="dxa"/></w:tcPr>' +
      '<w:p><w:r><w:t>Milestone due</w:t></w:r></w:p></w:tc></w:tr></w:tbl>$2')
    .replace(/<w:pgSz\b[^>]*\/>/, '<w:pgSz w:w="8.5in" w:h="11in"/>'));
  await visit('word/_rels/document.xml.rels', (source) => source.replace('</Relationships>',
    `<Relationship Id="rIdStrictText" Type="${r}/hyperlink" Target="https://example.test/milestones" TargetMode="External"/></Relationships>`));
  for (const part of Object.keys(template.files).filter((path) => /^(?:word\/[^/]+\.xml|.*\.rels)$/.test(path))) {
    await visit(part, (source) => source.replaceAll(w, strictWord).replaceAll(r, strictRels));
  }
  const source = await template.generateAsync({ type: 'nodebuffer' });
  await openFile(page, 'Strict source.docx', source);
  await expect(editable(page)).toContainText('Strict project schedule');
  await expect(editable(page)).toContainText('Milestone due');
  await expect(page.getByText('Strict running footer', { exact: true })).toBeVisible();
  const result = await captureDocx(page, info, 'strict-imported.docx');
  const body = await result.file('word/document.xml')!.async('string');
  expect(body).toContain('xmlns:w="' + w + '"');
  expect(body).toContain('>' + strictWord + '</w:t>');
  expect(body).toMatch(/<w:pgSz[^>]*w:w="12240"[^>]*w:h="15840"/);
  expect(body).toMatch(/<w:gridCol[^>]*w:w="2880"/);
  expect(await result.file('word/_rels/document.xml.rels')!.async('string')).toContain('https://example.test/milestones');

  await visit('[Content_Types].xml', (source) => source.replace(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', dotxMain));
  await page.locator('#file-input').setInputFiles({
    name: 'Strict reusable.dotx', mimeType: dotxMime, buffer: await template.generateAsync({ type: 'nodebuffer' }),
  });
  await expect(page.locator('#doc-name')).toHaveValue('Strict reusable');
  await expect(editable(page)).toContainText('Milestone due');
  await expect(page.getByText('Strict running footer', { exact: true })).toBeVisible();
});

test('exports and opens a reusable DOTX template with its table, styles, and attachment', async ({ page }, info) => {
  await openWorkspace(page);
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Templates…', exact: true }).click();
  await page.getByRole('button', { name: 'Product launch plan', exact: true }).click();
  await expect(editable(page)).toContainText('Readiness checks');
  const original = await captureDocx(page, info, 'launch-template-source.docx');
  // A Word package renamed to .dotx still declares its document format.
  await page.locator('#file-input').setInputFiles({ name: 'Wrong extension.dotx', mimeType: dotxMime,
    buffer: await original.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('#notice')).toHaveText('The package does not contain a supported DOTX main document.');
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Product launch plan');

  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
  const attachments = page.getByRole('dialog', { name: 'Document attachments' });
  const evidence = Buffer.from('Launch checklist reference.\n');
  await attachments.getByLabel('Select attachments').setInputFiles({ name: 'launch.txt', mimeType: 'text/plain', buffer: evidence });
  await expect(attachments.locator('#attachment-status')).toHaveText('Attachment added.');
  await attachments.getByRole('button', { name: 'Done', exact: true }).click();

  const exported = await saveFromFileMenu(page, info, 'Save Word template (.dotx)…', 'Product launch plan.dotx');
  const dotx = await JSZip.loadAsync(exported);
  expect(await dotx.file('[Content_Types].xml')!.async('string')).toContain(dotxMain);
  expect(await dotx.file('word/document.xml')!.async('string')).toMatch(/<w:tbl>[\s\S]*?Evidence required[\s\S]*?<\/w:tbl>/);
  expect(await dotx.file('word/styles.xml')!.async('string')).toMatch(/w:styleId="Heading1"/);
  const media = dotx.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  expect(media).toHaveLength(1);
  expect((await media[0].async('nodebuffer')).equals(evidence)).toBe(true);

  await page.locator('#file-input').setInputFiles({ name: 'Imported launch.DOTX', mimeType: dotxMime, buffer: exported });
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Imported launch');
  await expect(editable(page)).toContainText('Readiness checks');
  const docx = await captureDocx(page, info, 'launch-from-template.docx');
  expect(await docx.file('[Content_Types].xml')!.async('string')).toContain(docxMain);
  expect((await docx.file(media[0].name)!.async('nodebuffer')).equals(evidence)).toBe(true);
});

test('keeps personal templates through reload and creates independent drafts with their attachments', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Reusable policy');
  await page.keyboard.insertText('Original policy wording.');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
  const attachments = page.getByRole('dialog', { name: 'Document attachments' });
  const evidence = Buffer.from('Policy reference.\n');
  await attachments.getByLabel('Select attachments').setInputFiles({ name: 'policy.txt', mimeType: 'text/plain', buffer: evidence });
  await expect(attachments.locator('#attachment-status')).toHaveText('Attachment added.');
  await attachments.getByRole('button', { name: 'Done', exact: true }).click();
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Add to My templates', exact: true }).click();
  await expect(page.locator('#notice')).toHaveText('Added “Reusable policy” to My templates.');
  await page.reload();
  const name = page.getByRole('textbox', { name: 'Document name' });
  await expect(name).toHaveValue('Reusable policy');

  const gallery = page.getByRole('dialog', { name: 'Templates' });
  async function openPersonalTemplates() {
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Templates…', exact: true }).click();
    await gallery.getByLabel('Category').selectOption('My templates');
    await expect(gallery.getByRole('button', { name: 'Reusable policy', exact: true })).toBeVisible();
  }
  await openPersonalTemplates();
  await gallery.getByRole('button', { name: 'Reusable policy', exact: true }).click();
  await expect(gallery).toBeHidden();
  await expect(page.locator('#canvas')).toHaveAttribute('aria-busy', 'false');
  await editable(page).getByText('Original policy wording.').click();
  await page.keyboard.press('End');
  await page.keyboard.insertText(' Edited copy.');
  await name.fill('Policy draft copy');
  await name.press('Enter');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');

  await openPersonalTemplates();
  await gallery.getByRole('button', { name: 'Reusable policy', exact: true }).click();
  await expect(name).toHaveValue('Reusable policy');
  await expect(editable(page)).not.toContainText('Edited copy.');
  await openPersonalTemplates();
  const remove = gallery.getByRole('button', { name: 'Remove Reusable policy from My templates' });
  page.once('dialog', (confirmation) => confirmation.dismiss());
  await remove.click();
  await expect(remove).toBeVisible();
  page.once('dialog', (confirmation) => confirmation.accept());
  await remove.click();
  await expect(remove).toBeHidden();
  await expect(gallery.getByRole('status')).toHaveText('Add a document to My templates from the File menu.');
  await gallery.getByRole('button', { name: 'Done' }).click();
  const copy = await captureDocx(page, info, 'personal-template-copy.docx');
  const media = copy.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  expect(media).toHaveLength(1);
  expect((await media[0].async('nodebuffer')).equals(evidence)).toBe(true);
});

test('round-trips DOTM templates with existing VBA and macro-enabled templates without a project', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Template source');
  await page.keyboard.insertText('Reusable content with a VBA project.');
  const source = await captureDocx(page, info, 'macro-template-seed.docx');
  const originalManifest = await source.file('[Content_Types].xml')!.async('string');
  const fixture = await signedVbaFixture(source);
  const manifest = source.file('[Content_Types].xml')!;
  source.file('[Content_Types].xml', (await manifest.async('string')).replace(docmMain, dotmMain));
  await page.locator('#file-input').setInputFiles({ name: 'Macro template.dotm', mimeType: dotmMime,
    buffer: await source.generateAsync({ type: 'nodebuffer' }) });
  const name = page.getByRole('textbox', { name: 'Document name' });
  await expect(name).toHaveValue('Macro template');
  await expect(page.locator('#notice')).toHaveText('Opened the DOTM and retained its VBA project.');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.reload();
  await expect(name).toHaveValue('Macro template');
  const exported = await saveFromFileMenu(page, info, 'Save Word template with VBA (.dotm)…', 'Macro template.dotm');
  const dotm = await JSZip.loadAsync(exported);
  expect(await dotm.file('[Content_Types].xml')!.async('string')).toContain(dotmMain);
  expect((await dotm.file(fixture.path)!.async('nodebuffer')).equals(fixture.project)).toBe(true);
  expect((await dotm.file(fixture.relationships)!.async('nodebuffer')).equals(fixture.projectRels)).toBe(true);
  for (const [part, bytes] of fixture.linked) expect((await dotm.file(part)!.async('nodebuffer')).equals(bytes)).toBe(true);

  const plain = await JSZip.loadAsync(await readFile(info.outputPath('macro-template-seed.docx')));
  plain.file('[Content_Types].xml', originalManifest.replace(docxMain, dotmMain));
  await page.locator('#file-input').setInputFiles({ name: 'Blank VBA template.dotm', mimeType: dotmMime,
    buffer: await plain.generateAsync({ type: 'nodebuffer' }) });
  await expect(name).toHaveValue('Blank VBA template');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.reload();
  await expect(name).toHaveValue('Blank VBA template');
  const blank = await saveFromFileMenu(page, info, 'Save macro-enabled Word template (.dotm)…', 'Blank VBA template.dotm');
  const reopened = await JSZip.loadAsync(blank);
  expect(await reopened.file('[Content_Types].xml')!.async('string')).toContain(dotmMain);
  expect(reopened.file('word/vbaProject.bin')).toBeNull();
});

test('explains desktop conversion when a browser is given a legacy Word file', async ({ page }) => {
  await openWorkspace(page);
  for (const extension of ['doc', 'dot']) {
    await page.locator('#file-input').setInputFiles({ name: `Legacy.${extension}`, mimeType: 'application/msword', buffer: Buffer.alloc(8) });
    await expect(page.locator('#notice')).toHaveText(`Open .${extension} files in Quire Writer desktop with LibreOffice installed.`);
    await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Welcome to Quire');
  }
});

test('evaluates Word numeric and date picture switches in an imported template', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Picture fields');
  await page.keyboard.insertText('Placeholder');
  const template = await captureDocx(page, info, 'picture-source.docx');
  const body = await template.file('word/document.xml')!.async('string');
  template.file('word/document.xml', body.replace('Placeholder</w:t></w:r>', [
    '</w:t></w:r>',
    '<w:fldSimple w:instr="MERGEFIELD Amount \\# &quot;$#,##0.00&quot;"><w:r><w:t>«Amount»</w:t></w:r></w:fldSimple>',
    '<w:r><w:t xml:space="preserve"> due </w:t></w:r>',
    '<w:fldSimple w:instr="MERGEFIELD Due \\@ &quot;MMMM d, yyyy&quot;"><w:r><w:t>«Due»</w:t></w:r></w:fldSimple>',
  ].join('')));
  await openFile(page, 'Picture template.docx', await template.generateAsync({ type: 'nodebuffer' }));
  await expect(editable(page)).toContainText('«Amount»');
  const merge = await openMailMerge(page);
  const csv = merge.getByLabel('Recipients (CSV or Excel)');
  const row = (date: string) => ({ name: 'billing.csv', mimeType: 'text/csv', buffer: Buffer.from('Amount,Due\n12345678901234567.895,' + date) });
  await csv.setInputFiles(row('2026-02-31'));
  await merge.getByRole('button', { name: 'Save recipient DOCX' }).click();
  await expect(merge.getByRole('status')).toHaveText('The “Due” column needs dates in YYYY-MM-DD format.');
  await csv.setInputFiles(row('2026-02-27'));
  const downloading = page.waitForEvent('download');
  await merge.getByRole('button', { name: 'Save recipient DOCX' }).click();
  await (await downloading).saveAs(info.outputPath('picture-merged.docx'));
  const result = await JSZip.loadAsync(await readFile(info.outputPath('picture-merged.docx')));
  const xml = await result.file('word/document.xml')!.async('string');
  expect(xml).toContain('$12,345,678,901,234,567.90');
  expect(xml).toContain('February 27, 2026');
});

test('compiles and previews a VBA module and applies its output as one document edit', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Macro output');
  await page.keyboard.insertText('Replace me');
  for (let index = 0; index < 'Replace me'.length; index++) await page.keyboard.press('Shift+ArrowLeft');
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Create VBA project…' }).click();
  const dialog = page.getByRole('dialog', { name: 'VBA project' });
  await dialog.getByRole('button', { name: 'Add standard module' }).click();
  await dialog.getByLabel('New module name').fill('Reports');
  await dialog.getByLabel('Edit module source').fill([
    'Option Explicit',
    'Public Sub Report()',
    '    Dim i As Long, text As String',
    '    text = "Report " & _',
    '        """Q"""',
    '    Selection.TypeText Text:=text',
    '    Selection.TypeParagraph',
    '    For i = 3 To 1 Step -1',
    '        If i = 3 Then',
    '            ActiveDocument.Content.InsertAfter "Three"',
    '        ElseIf i = 2 Then',
    '            Call WriteSecond()',
    '        Else',
    '            ActiveDocument.Content.InsertAfter vbCrLf & CStr(i)',
    '        End If',
    '    Next i',
    '    Do',
    '        Debug.Print UCase("ready")',
    '        Exit Do',
    '    Loop',
    'End Sub',
    'Private Sub WriteSecond()',
    '    ActiveDocument.Content.InsertAfter vbCrLf & "2" & vbTab & "Two"',
    'End Sub',
    'Sub Fault()',
    '    Selection.TypeText "This must stay in the preview"',
    '    Debug.Print 5 / 0',
    'End Sub',
  ].join('\n'));
  await dialog.getByRole('button', { name: 'Add module', exact: true }).click();
  await expect(dialog.getByRole('status')).toHaveText('VBA module added to this draft.');
  await dialog.getByRole('button', { name: 'Compile module' }).click();
  await expect(dialog.getByRole('status')).toHaveText('Module compiled. Choose a public Sub to preview.');
  const procedure = dialog.getByLabel('Procedure');
  await expect(procedure.locator('option')).toHaveText(['Report', 'Fault']);
  await procedure.selectOption('Fault');
  await dialog.getByRole('button', { name: 'Preview run' }).click();
  await expect(dialog.getByRole('status')).toContainText('Division by zero.');
  await expect(dialog.getByRole('button', { name: 'Apply macro changes' })).toBeHidden();
  await expect(editable(page)).toContainText('Replace me');

  await procedure.selectOption('Report');
  await dialog.getByRole('button', { name: 'Preview run' }).click();
  const preview = dialog.getByLabel('Macro preview');
  await expect(preview).toContainText('Report "Q"');
  await expect(preview).toContainText('READY');
  await expect(editable(page)).toContainText('Replace me');
  await dialog.getByRole('button', { name: 'Apply macro changes' }).click();
  await expect(dialog.getByRole('status')).toHaveText('Macro changes applied to the document.');
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  const docx = await captureDocx(page, info, 'macro-output.docx');
  const xml = await docx.file('word/document.xml')!.async('string');
  expect(xml).toMatch(/Report &quot;Q&quot;<\/w:t>[\s\S]*<w:p>.*?Three[\s\S]*<w:p>.*?>2<\/w:t>[\s\S]*<w:tab\b[\s\S]*Two[\s\S]*<w:p>.*?>1<\/w:t>/);
  expect(xml).not.toContain('Replace me');
  expect(xml).not.toContain('This must stay in the preview');
  await editable(page).getByText('Report "Q"', { exact: true }).click();
  await page.keyboard.press(process.platform === 'darwin' ? 'Meta+z' : 'Control+z');
  await expect(editable(page)).toContainText('Replace me');
  await expect(editable(page)).not.toContainText('Three');
});

test('rejects unsupported VBA methods and limits runaway procedures before exposing document edits', () => {
  expect(() => compileVba('Option Explicit\nSub Test()\n Debug.Print missing\nEnd Sub')).toThrow(/Line 3: Variable missing is undeclared/);
  expect(() => compileVba('Sub Test()\n ActiveDocument.Save\nEnd Sub')).toThrow(/Line 2: Method activedocument.save/);
  expect(() => previewVba(compileVba('Sub Test()\n Test\nEnd Sub'), 'Test')).toThrow(/procedure call depth limit/);
  const huge = compileVba('Sub Test()\nFor i = 1 To 1000000\nNext i\nEnd Sub');
  expect(() => previewVba(huge, 'Test')).toThrow(/execution limit/);
});

test('executes VBA condition loops, nested exits, and terminates a runaway Do loop', () => {
  const module = compileVba([
    'Option Explicit',
    'Sub Count()',
    '  Dim i As Long, counter As Long',
    '  Do While i < 2',
    '    i = i + 1',
    '  Loop',
    '  Debug.Print i',
    '  Do Until i = 2',
    '    Debug.Print "skipped"',
    '  Loop',
    '  Do',
    '    i = i + 1',
    '  Loop Until i = 3',
    '  Do',
    '    i = i + 1',
    '  Loop While i < 5',
    '  Debug.Print i',
    '  Do',
    '    While True',
    '      If i = 5 Then',
    '        Exit Do',
    '      End If',
    '    Wend',
    '    Debug.Print "skipped"',
    '  Loop',
    '  For counter = 1 To 3',
    '    Do',
    '      If counter = 2 Then',
    '        Exit For',
    '      End If',
    '      Exit Do',
    '    Loop',
    '    Debug.Print counter',
    '  Next counter',
    '  While i < 6',
    '    i = i + 1',
    '  Wend',
    '  Call StopInLoop()',
    '  ActiveDocument.Content.InsertAfter CStr(i) & CStr(counter)',
    'End Sub',
    'Private Sub StopInLoop()',
    '  Do',
    '    Exit Sub',
    '  Loop',
    '  Debug.Print "skipped"',
    'End Sub',
  ].join('\n'));
  expect(previewVba(module, 'Count')).toEqual({ edits: [{ target: 'end', text: '62' }], output: ['2', '5', '1'] });
  expect(() => compileVba('Sub Bad()\nWhile True\nExit Do\nWend\nEnd Sub')).toThrow(/Line 3: Exit do requires a matching loop/);
  expect(() => compileVba('Sub Bad()\nDo While True\nLoop Until False\nEnd Sub')).toThrow(/Line 3: A Do loop can have only one condition/);
  expect(() => previewVba(compileVba('Sub Busy()\nDo\nLoop\nEnd Sub'), 'Busy')).toThrow(/Line 2: The macro exceeded its execution limit/);
});

test('edits a DOCM across reload and preserves its VBA project only in explicit DOCM exports', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Initial document');
  await page.keyboard.insertText('Macro template');
  const docm = await captureDocx(page, info, 'vba-test-source.docx');
  const manifest = await docm.file('[Content_Types].xml')!.async('string');
  docm.file('[Content_Types].xml', manifest.replace(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    'application/vnd.ms-word.document.macroEnabled.main+xml',
  ).replace('</Types>', [
    '<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>',
    '<Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/>',
    '</Types>',
  ].join('')));
  const rels = await docm.file('word/_rels/document.xml.rels')!.async('string');
  docm.file('word/_rels/document.xml.rels', rels.replace('</Relationships>',
    '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'));
  docm.file('word/_rels/vbaProject.bin.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>');
  const project = Buffer.from('d0cf11e0a1b11ae1ec11ab00', 'hex');
  const supplemental = '<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>';
  docm.file('word/vbaProject.bin', project);
  docm.file('word/vbaData.xml', supplemental);

  await page.locator('#file-input').setInputFiles({
    name: 'Macro template.docm', mimeType: 'application/vnd.ms-word.document.macroEnabled.12',
    buffer: await docm.generateAsync({ type: 'nodebuffer' }),
  });
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Macro template');
  await expect(page.locator('#notice')).toHaveText('Opened the DOCM and retained its VBA project.');
  await editable(page).getByText('Macro template').click();
  await page.keyboard.insertText('Edited in Quire ');
  await expect(editable(page)).toContainText('Edited in Quire');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
  const attachments = page.getByRole('dialog', { name: 'Document attachments' });
  const notes = Buffer.from('Notes about this template');
  await attachments.getByLabel('Select attachments').setInputFiles({ name: 'notes.txt', mimeType: 'text/plain', buffer: notes });
  await expect(attachments.locator('#attachment-status')).toHaveText('Attachment added.');
  await attachments.getByRole('button', { name: 'Done', exact: true }).click();
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.reload();
  await expect(editable(page)).toContainText('Edited in Quire');

  const clean = await captureDocx(page, info, 'vba-free-export.docx');
  expect(clean.file('word/vbaProject.bin')).toBeNull();
  expect(await clean.file('[Content_Types].xml')!.async('string')).not.toContain('macroEnabled');

  await page.locator('#file-menu summary').click();
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save DOCM with VBA…', exact: true }).click();
  await (await downloading).saveAs(info.outputPath('vba-preserved.docm'));
  const exported = await JSZip.loadAsync(await readFile(info.outputPath('vba-preserved.docm')));
  expect(await exported.file('word/vbaProject.bin')!.async('nodebuffer')).toEqual(project);
  expect(await exported.file('word/vbaData.xml')!.async('string')).toBe(supplemental);
  expect(await exported.file('word/document.xml')!.async('string')).toContain('Edited in Quire');
  expect(await exported.file('[Content_Types].xml')!.async('string')).toContain('application/vnd.ms-word.document.macroEnabled.main+xml');
  const [attachment] = exported.file(/^customXml\/quire-media\/[^/]+\.bin$/);
  expect(await attachment.async('nodebuffer')).toEqual(notes);
  await page.locator('#file-input').setInputFiles(info.outputPath('vba-preserved.docm'));
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('vba-preserved');
  await expect(page.locator('#attachment-count')).toHaveText('1');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
  await expect(attachments.getByRole('button', { name: 'notes.txt', exact: true })).toBeVisible();
});

test('inspects visible VBA modules and preserves all signed project parts across a Word export', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'VBA letter');
  await page.keyboard.insertText('Signed VBA letter');
  const template = await captureDocx(page, info, 'unsigned-letter-body.docx');
  const fixture = await signedVbaFixture(template);
  await page.locator('#file-input').setInputFiles({ name: 'Signed letter.docm', mimeType: macroDocumentMime,
    buffer: await template.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Signed letter');
  await editable(page).getByText('Signed VBA letter').click();
  await page.keyboard.insertText('Reviewed ');
  await expect(editable(page)).toContainText('Reviewed');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.reload();
  await expect(editable(page)).toContainText('Reviewed');

  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Inspect VBA project…', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'VBA project' });
  await expect(dialog.getByText('QuireSample', { exact: true })).toBeVisible();
  await expect(dialog.getByText('Stored signature parts (Legacy, Agile, V3).', { exact: false })).toBeVisible();
  const moduleSelect = dialog.getByRole('combobox', { name: 'Module' });
  await expect(moduleSelect.locator('option').first()).toHaveText('Greeting');
  const source = dialog.getByLabel('Module source', { exact: true });
  await expect(source).toContainText('Welcome, Zoë');
  await moduleSelect.selectOption({ label: 'ThisDocument' });
  await expect(dialog.getByText('Document module · Read-only')).toBeVisible();
  await expect(source).toContainText('Attribute VB_Name = "ThisDocument"');
  await moduleSelect.selectOption({ label: 'Greeting' });
  const sourceDownload = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Save source text…', exact: true }).click();
  const text = await sourceDownload;
  expect(text.suggestedFilename()).toBe('Greeting.txt');
  await text.saveAs(info.outputPath('Greeting.txt'));
  expect(await readFile(info.outputPath('Greeting.txt'), 'utf8')).toBe(fixture.procedure);
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();

  const docx = await captureDocx(page, info, 'signed-letter-body-only.docx');
  for (const part of [fixture.path, fixture.relationships, ...fixture.linked.keys()]) expect(docx.file(part)).toBeNull();
  expect(await docx.file('[Content_Types].xml')!.async('string')).not.toMatch(/macroEnabled|vbaProjectSignature/);

  await page.locator('#file-menu summary').click();
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save DOCM with VBA…', exact: true }).click();
  const path = info.outputPath('signed-project-preserved.docm');
  await (await downloading).saveAs(path);
  const docm = await JSZip.loadAsync(await readFile(path));
  expect((await docm.file(fixture.path)!.async('nodebuffer')).equals(fixture.project)).toBe(true);
  expect((await docm.file(fixture.relationships)!.async('nodebuffer')).equals(fixture.projectRels)).toBe(true);
  for (const [part, bytes] of fixture.linked) expect((await docm.file(part)!.async('nodebuffer')).equals(bytes), part).toBe(true);
  expect(await docm.file('word/document.xml')!.async('string')).toContain('Reviewed');
});

test('keeps a protected VBA project intact and hides its source', async ({ page }, info) => {
  await openWorkspace(page);
  const template = await captureDocx(page, info, 'protected-letter-body.docx');
  const original = await signedVbaFixture(template, true);
  await page.locator('#file-input').setInputFiles({ name: 'Protected project.docm', mimeType: macroDocumentMime,
    buffer: await template.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Protected project');
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Inspect VBA project…', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'VBA project' });
  await expect(dialog.getByRole('status')).toHaveText('The VBA project is protected.');
  await expect(dialog.getByRole('combobox', { name: 'Module' })).toBeHidden();
  await expect(dialog.getByLabel('Module source', { exact: true })).toBeHidden();
  await expect(dialog.getByRole('button', { name: 'Edit source', exact: true })).toBeHidden();
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  await page.locator('#file-menu summary').click();
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save DOCM with VBA…', exact: true }).click();
  const path = info.outputPath('protected-project-preserved.docm');
  await (await downloading).saveAs(path);
  const saved = await JSZip.loadAsync(await readFile(path));
  expect((await saved.file(original.path)!.async('nodebuffer')).equals(original.project)).toBe(true);
});

test('creates a VBA project, adds a second module after reopening, and saves a macro template', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'VBA authoring');
  await page.keyboard.insertText('A template with new VBA.');
  async function project(action: string) {
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: action, exact: true }).click();
    return page.getByRole('dialog', { name: 'VBA project' });
  }
  let dialog = await project('Create VBA project…');
  await dialog.getByRole('button', { name: 'Add standard module', exact: true }).click();
  await dialog.getByLabel('New module name').fill('WelcomeText');
  const source = 'Option Explicit\nPublic Function Greeting() As String\n    Greeting = "Hello, reader"\nEnd Function';
  await dialog.getByRole('textbox', { name: 'Edit module source' }).fill(source);
  await dialog.getByRole('button', { name: 'Add module', exact: true }).click();
  await expect(dialog.getByRole('status')).toHaveText('VBA module added to this draft.');
  await expect(dialog.getByLabel('Module source', { exact: true })).toContainText('Attribute VB_Name = "WelcomeText"');
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.reload();
  await expect(page.locator('#doc-name')).toHaveValue('VBA authoring');
  dialog = await project('Inspect VBA project…');
  await dialog.getByRole('combobox', { name: 'Module' }).selectOption({ label: 'WelcomeText' });
  await expect(dialog.getByLabel('Module source', { exact: true })).toContainText('Hello, reader');
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  const docm = await saveFromFileMenu(page, info, 'Save DOCM with VBA…', 'VBA authoring.docm');
  const firstPackage = await JSZip.loadAsync(docm);
  const first = CFB.read(await firstPackage.file('word/vbaProject.bin')!.async('nodebuffer'), { type: 'buffer' });
  const firstBytes = (path: string) => Buffer.from(CFB.find(first, path).content!);
  expect(firstBytes('PROJECT').toString()).toContain('Module=WelcomeText\r\n');
  expect(firstBytes('PROJECTwm').includes(Buffer.from('WelcomeText\0'))).toBe(true);
  expect(Buffer.from(decompressVba(firstBytes('/VBA/WelcomeText'), 2000)).toString()).toContain(source.replaceAll('\n', '\r\n'));
  await openFile(page, 'Authored.docm', docm);
  dialog = await project('Inspect VBA project…');
  await dialog.getByRole('button', { name: 'Add standard module', exact: true }).click();
  await dialog.getByLabel('New module name').fill('welcometext');
  await dialog.getByRole('button', { name: 'Add module', exact: true }).click();
  await expect(dialog.getByRole('status')).toContainText('already uses that module');
  await dialog.getByLabel('New module name').fill('ReportTools');
  await dialog.getByRole('button', { name: 'Add module', exact: true }).click();
  await expect(dialog.getByRole('status')).toHaveText('VBA module added to this draft.');
  await expect(dialog.getByLabel('Module source', { exact: true })).toContainText('Attribute VB_Name = "ReportTools"');
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  const dotm = await saveFromFileMenu(page, info, 'Save Word template with VBA (.dotm)…', 'Authored.dotm');
  const secondPackage = await JSZip.loadAsync(dotm);
  const second = CFB.read(await secondPackage.file('word/vbaProject.bin')!.async('nodebuffer'), { type: 'buffer' });
  const secondBytes = (path: string) => Buffer.from(CFB.find(second, path).content!);
  expect(secondBytes('PROJECT').toString()).toContain('Module=WelcomeText\r\nModule=ReportTools\r\n');
  expect(secondBytes('/VBA/WelcomeText')).toEqual(firstBytes('/VBA/WelcomeText'));
  expect(secondBytes('/VBA/ThisDocument')).toEqual(firstBytes('/VBA/ThisDocument'));
  expect(secondBytes('PROJECTwm').includes(Buffer.from('ReportTools\0'))).toBe(true);
});

test('edits VBA source through a local draft and exports DOCM and DOTM with valid module streams', async ({ page }, info) => {
  await openWorkspace(page);
  const template = await captureDocx(page, info, 'vba-edit-body.docx');
  const fixture = await signedVbaFixture(template);
  await page.locator('#file-input').setInputFiles({ name: 'VBA source edit.docm', mimeType: macroDocumentMime,
    buffer: await template.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('VBA source edit');
  async function openProject() {
    await page.locator('#file-menu summary').click();
    await page.getByRole('button', { name: 'Inspect VBA project…', exact: true }).click();
    await expect(page.getByText('QuireSample', { exact: true })).toBeVisible();
  }
  await openProject();
  const dialog = page.getByRole('dialog', { name: 'VBA project' });
  const choose = dialog.getByRole('combobox', { name: 'Module' });
  const edit = dialog.getByRole('button', { name: 'Edit source', exact: true });
  const apply = dialog.getByRole('button', { name: 'Apply source changes', exact: true });
  const source = dialog.getByRole('textbox', { name: 'Edit module source' });
  await choose.selectOption({ label: 'ThisDocument' });
  await expect(edit).toBeHidden();
  await choose.selectOption({ label: 'Greeting' });
  await edit.click();
  await apply.click();
  await expect(dialog.getByRole('status')).toHaveText('The VBA source is unchanged.');
  await expect(dialog.getByText('Stored signature parts (Legacy, Agile, V3).', { exact: false })).toBeVisible();
  await edit.click();
  await source.fill(fixture.procedure.replace('Greeting"', 'Renamed"'));
  await apply.click();
  await expect(dialog.getByRole('status')).toContainText('Keep them unchanged');
  await source.fill(fixture.procedure.replace('Zoë', '東京'));
  await apply.click();
  await expect(dialog.getByRole('status')).toContainText('VBA code page 1252 cannot represent');
  await dialog.getByRole('button', { name: 'Cancel edit', exact: true }).click();
  await expect(dialog.getByLabel('Module source', { exact: true })).toContainText('Welcome, Zoë');

  // Mix repeated and high-entropy text to exercise copy tokens, full chunks, and final raw padding.
  const comments = Array.from({ length: 153 }, (_, index) =>
    "'" + createHash('sha512').update(String(index)).digest('base64')).join('\r\n');
  const edited = fixture.procedure.replace('Welcome, Zoë', 'Reviewed by Noël') +
    ("'Repeated comment for the compression check.\r\n").repeat(48) + comments + '\r\n';
  await edit.click();
  await source.fill(edited);
  await apply.click();
  await expect(dialog.getByRole('status')).toHaveText('VBA source applied to this draft. Stored signatures were removed.');
  await expect(dialog.getByText('Stored signature parts', { exact: false })).toBeHidden();
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.reload();
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('VBA source edit');
  await openProject();
  await expect(dialog.getByLabel('Module source', { exact: true })).toContainText('Reviewed by Noël');
  await dialog.getByRole('button', { name: 'Done', exact: true }).click();

  let exportedPath: string | undefined;
  for (const [extension, action, contentType] of [
    ['docm', 'Save DOCM with VBA…', docmMain], ['dotm', 'Save Word template with VBA (.dotm)…', dotmMain],
  ]) {
    await page.locator('#file-menu summary').click();
    const downloading = page.waitForEvent('download');
    await page.getByRole('button', { name: action, exact: true }).click();
    exportedPath = info.outputPath('source-edited.' + extension);
    await (await downloading).saveAs(exportedPath);
    const saved = await JSZip.loadAsync(await readFile(exportedPath));
    const manifest = await saved.file('[Content_Types].xml')!.async('string');
    expect(manifest).toContain(contentType);
    expect(manifest).not.toMatch(/vbaProjectSignature/);
    for (const [part, bytes] of fixture.linked) {
      if (part.endsWith('Supplement.xml')) expect(await saved.file(part)!.async('nodebuffer')).toEqual(bytes);
      else expect(saved.file(part)).toBeNull();
    }
    const links = await saved.file(fixture.relationships)!.async('string');
    expect(links).toContain('wordVbaData');
    expect(links).not.toMatch(/vbaProjectSignature/);
    const project = CFB.read(await saved.file(fixture.path)!.async('nodebuffer'), { type: 'buffer' });
    const original = CFB.read(fixture.project, { type: 'buffer' });
    const content = (container: typeof project, path: string) => Buffer.from(CFB.find(container, path).content);
    expect(content(project, '/PROJECT')).toEqual(content(original, '/PROJECT'));
    expect(content(project, '/FormData/after')).toEqual(content(original, '/FormData/after'));
    expect(content(project, '/FormData/BRAVO')).toEqual(content(original, '/FormData/BRAVO'));
    expect(CFB.find(project, '/VBA/__SRP_0')).toBeNull();
    expect(content(project, '/VBA/_VBA_PROJECT').toString('hex')).toBe('cc61ffff000100');
    expect(content(project, '/VBA/ThisDocument')).toEqual(content(original, '/VBA/ThisDocument').subarray(4));
    const packed = content(project, '/VBA/Greeting');
    const expanded = Buffer.from(decompressVba(packed, 1024 * 1024));
    expect(expanded.subarray(0, edited.length).toString('latin1')).toBe(edited);
    expect(expanded.subarray(edited.length).every((byte) => byte === 0)).toBe(true);
  }
  await page.locator('#file-input').setInputFiles(exportedPath!);
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('source-edited');
  await openProject();
  await expect(dialog.getByLabel('Module source', { exact: true })).toContainText('Reviewed by Noël');
  await choose.selectOption({ label: 'ThisDocument' });
  await expect(dialog.getByLabel('Module source', { exact: true })).toContainText('Attribute VB_Name = "ThisDocument"');
});

test('preserves edits from two tabs by requiring a separate draft for conflicts', async ({ page, context }) => {
  await openWorkspace(page);
  await blankDocument(page, 'Shared draft');
  await page.keyboard.insertText('Initial text');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');

  const other = await context.newPage();
  await openWorkspace(other);
  await expect(other.getByRole('textbox', { name: 'Document name' })).toHaveValue('Shared draft');
  await page.keyboard.press('End');
  await page.keyboard.insertText(' first edit');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');

  await other.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
  await other.keyboard.press('End');
  await other.keyboard.insertText(' second edit');
  await expect(other.locator('#notice')).toContainText('changed in another tab');
  await other.locator('#file-menu summary').click();
  await other.getByRole('button', { name: 'Duplicate local draft' }).click();
  await expect(other.getByRole('textbox', { name: 'Document name' })).toHaveValue('Shared draft copy');
  await expect(other.locator('#save-label')).toHaveText('Saved on this device');
  await expect(editable(other)).toContainText('second edit');
  await expect(editable(page)).toContainText('first edit');
});

test('keeps the editor and file actions usable in a narrow viewport', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 760 });
  await openWorkspace(page);
  await expect(page.getByRole('complementary', { name: 'Document sidebar' })).toBeHidden();
  await expect(page.getByRole('button', { name: 'Save DOCX', exact: true })).toBeVisible();
  await page.setViewportSize({ width: 390, height: 460 });
  await page.locator('#file-menu summary').click();
  const print = page.getByRole('button', { name: 'Print / Save as PDF…', exact: true });
  await print.scrollIntoViewIfNeeded();
  await expect(print).toBeInViewport({ ratio: 0.99 });
  await page.locator('#file-menu summary').click();
  await page.setViewportSize({ width: 390, height: 760 });
  await expect.poll(async () => {
    const canvas = await page.locator('#canvas').boundingBox();
    const sheet = await page.locator('.superdoc-page').boundingBox();
    return !!canvas && !!sheet && sheet.width <= canvas.width;
  }).toBe(true);
  await page.getByRole('button', { name: 'Toggle document sidebar' }).click();
  await expect(page.getByRole('complementary', { name: 'Document sidebar' })).toBeVisible();
  const merge = await openMailMerge(page);
  await merge.getByLabel('Recipients (CSV or Excel)').setInputFiles({
    name: 'example.csv', mimeType: 'text/csv', buffer: Buffer.from('Name\nAvery'),
  });
  const batch = merge.getByRole('button', { name: 'Save all as ZIP', exact: true });
  await expect(batch).toBeVisible();
  expect(await batch.evaluate((button) => getComputedStyle(button, '::after').content)).toMatch(/^(none|normal)$/);
});

test('exports and reopens anchored review comments', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Review comment');
  await page.keyboard.insertText('This sentence needs a comment.');
  await page.keyboard.press('ControlOrMeta+a');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Add comment…', exact: true }).click();
  const dialog = page.getByRole('dialog');
  await expect(dialog).toBeVisible();
  await dialog.getByLabel('Comment', { exact: true }).fill('Please verify this sentence.');
  await dialog.getByRole('button', { name: 'Add comment', exact: true }).click();
  const zip = await captureDocx(page, info, 'comment.docx');
  const body = await zip.file('word/document.xml')?.async('string');
  const comments = await zip.file('word/comments.xml')?.async('string');
  expect(body).toContain('<w:commentRangeStart');
  expect(comments).toContain('Please verify this sentence.');

  await openFile(page, 'Comment reopened.docx', await readFile(info.outputPath('comment.docx')));
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Comment reopened');
  await expect(page.locator('.document-editor .superdoc-page')).toContainText('This sentence needs a comment.');
});

test('prints two rendered document pages to two PDF pages', async ({ page, browserName }, info) => {
  test.skip(browserName !== 'chromium', 'Playwright PDF export is Chromium-specific.');
  await openWorkspace(page);
  await blankDocument(page, 'Print verification');
  await page.keyboard.insertText('First page');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Insert page break', exact: true }).click();
  await page.keyboard.insertText('Second page');
  await expect(editable(page)).toHaveCount(2);
  await expect(editable(page).first()).toContainText('First page');
  await expect(editable(page).last()).toContainText('Second page');

  const pdf = await page.pdf({ path: info.outputPath('print.pdf'), preferCSSPageSize: true, printBackground: true });
  const contents = pdf.toString('latin1');
  expect(contents).toMatch(/^%PDF/);
  expect(contents.match(/\/Type\s*\/Page\b/g)).toHaveLength(2);
});

test('keeps a named draft and a saved version independently', async ({ page }) => {
  await openWorkspace(page);
  await blankDocument(page, 'Versioned document');
  await page.keyboard.insertText('Snapshot text.');
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Save a version', exact: true }).click();
  await expect(page.locator('#notice')).toHaveText('Version saved on this device.');
  await page.locator('.superdoc-page .superdoc-fragment').first().click();
  await page.keyboard.press('End');
  await page.keyboard.insertText(' Newer text.');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name: 'Version history…', exact: true }).click();
  await page.getByRole('button', { name: 'Open as copy', exact: true }).click();
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Versioned document version');
  await expect(editable(page)).toContainText('Snapshot text.');
  await expect(editable(page)).not.toContainText('Newer text.');
  await page.getByRole('button', { name: 'Versioned document', exact: true }).click();
  await expect(editable(page)).toContainText('Newer text.');
});

for (const note of ['footnote', 'endnote'] as const) {
  test(`exports an inserted ${note} as WordprocessingML`, async ({ page }, info) => {
    await openWorkspace(page);
    await blankDocument(page, 'Document notes');
    await page.keyboard.insertText('A claim');
    await page.locator('.quick-menu summary').click();
    await page.getByRole('button', { name: `Insert ${note}…`, exact: true }).click();
    const dialog = page.getByRole('dialog', { name: `Insert ${note}` });
    await dialog.getByRole('textbox').fill('A supporting note.');
    await dialog.getByRole('button', { name: `Insert ${note}`, exact: true }).click();
    const zip = await captureDocx(page, info, `${note}.docx`);
    const body = await zip.file('word/document.xml')?.async('string');
    const notes = await zip.file(`word/${note}s.xml`)?.async('string');
    expect(body).toContain(`<w:${note}Reference`);
    expect(notes).toContain('A supporting note.');
  });
}

test('changes paper, margins and columns, then reopens the same section settings', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Layout study');
  await page.keyboard.insertText('Landscape column layout with custom page margins.');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  const layout = page.getByRole('dialog', { name: 'Page layout' });
  await layout.getByLabel('Paper size').selectOption('a4');
  await layout.getByLabel('Orientation').selectOption('landscape');
  await layout.getByRole('button', { name: 'Apply paper', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Paper settings applied to section 1.');
  await layout.getByLabel('Left margin', { exact: true }).fill('1.25');
  await layout.getByLabel('Gutter', { exact: true }).fill('0.25');
  await layout.getByRole('button', { name: 'Apply margins', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Margins applied to section 1.');
  await layout.getByLabel('Columns', { exact: true }).fill('2');
  await layout.getByLabel('Gap (in)', { exact: true }).fill('0.375');
  await layout.getByRole('button', { name: 'Apply equal columns', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Columns applied to section 1.');
  await layout.getByRole('button', { name: 'Done', exact: true }).click();

  await expect.poll(async () => {
    const sheet = await editable(page).first().boundingBox();
    return !!sheet && sheet.width > sheet.height;
  }).toBe(true);
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  const zip = await captureDocx(page, info, 'page-layout.docx');
  const xml = await zip.file('word/document.xml')?.async('string');
  const paper = xml?.match(/<w:pgSz\b[^>]+>/)?.[0];
  const margins = xml?.match(/<w:pgMar\b[^>]+>/)?.[0];
  const columns = xml?.match(/<w:cols\b[^>]+>/)?.[0];
  expect(paper).toContain('w:orient="landscape"');
  expect(paper).toContain('w:w="16838"');
  expect(paper).toContain('w:h="11906"');
  expect(margins).toContain('w:left="1800"');
  expect(margins).toContain('w:gutter="360"');
  expect(columns).toContain('w:num="2"');
  expect(columns).toContain('w:space="540"');

  await openFile(page, 'Reopened layout.docx', await readFile(info.outputPath('page-layout.docx')));
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Reopened layout');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  await expect(layout.getByLabel('Paper size')).toHaveValue('a4');
  await expect(layout.getByLabel('Left margin', { exact: true })).toHaveValue('1.25');
  await expect(layout.getByLabel('Columns', { exact: true })).toHaveValue('2');
  await layout.getByLabel('Left margin', { exact: true }).fill('20');
  await layout.getByRole('button', { name: 'Apply margins', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('The page must have space inside its margins.');
  await layout.getByRole('button', { name: 'Done', exact: true }).click();
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  await expect(layout.getByLabel('Left margin', { exact: true })).toHaveValue('1.25');
});

test('adds distinct first-page headers and preserves existing running text', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Running text');
  await page.keyboard.insertText('First page body');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Insert page break', exact: true }).click();
  await page.keyboard.insertText('Second page body');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  const layout = page.getByRole('dialog', { name: 'Page layout' });
  const position = layout.getByRole('combobox', { name: 'Position', exact: true });
  const pages = layout.getByRole('combobox', { name: 'Pages', exact: true });
  const text = layout.getByLabel('Text to append', { exact: true });
  const add = layout.getByRole('button', { name: 'Add text', exact: true });
  await text.fill('Running title');
  await add.click();
  await expect(layout.getByRole('status')).toHaveText('Text added to the header in section 1.');
  await text.fill('Confidential');
  await add.click();
  await expect(layout.getByRole('status')).toHaveText('Text added to the header in section 1.');
  await layout.getByRole('checkbox', { name: 'Different first page for this section' }).check();
  await pages.selectOption('first');
  await text.fill('Cover title');
  await add.click();
  await expect(layout.getByRole('status')).toHaveText('Text added to the header in section 1.');
  await position.selectOption('footer');
  await pages.selectOption('default');
  await text.fill('Publication footer');
  await add.click();
  await expect(layout.getByRole('status')).toHaveText('Text added to the footer in section 1.');
  await layout.getByRole('button', { name: 'Done', exact: true }).click();

  await expect(editable(page).first()).toContainText('Cover title');
  await expect(editable(page).last()).toContainText('Running title');
  await expect(editable(page).last()).toContainText('Confidential');
  await expect(editable(page).last()).toContainText('Publication footer');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  const zip = await captureDocx(page, info, 'running-text.docx');
  const body = await zip.file('word/document.xml')?.async('string');
  expect(body).toContain('<w:titlePg');
  expect(body).toMatch(/<w:headerReference\b[^>]*w:type="first"/);
  const headers = await Promise.all(zip.file(/^word\/header[^/]*\.xml$/).map((part) => part.async('string')));
  expect(headers.some((header) => header.includes('Running title') && header.includes('Confidential'))).toBe(true);
  expect(headers.some((header) => header.includes('Cover title'))).toBe(true);
  const footers = await Promise.all(zip.file(/^word\/footer[^/]*\.xml$/).map((part) => part.async('string')));
  expect(footers.some((footer) => footer.includes('Publication footer'))).toBe(true);

  await page.reload();
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Running text');
  await expect(editable(page).first()).toContainText('Cover title');
  await expect(editable(page).last()).toContainText('Confidential');
});

test('inserts live page-number and total-page fields into a footer', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Numbered document');
  await page.keyboard.insertText('First page');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Insert page break', exact: true }).click();
  await page.keyboard.insertText('Second page');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  const layout = page.getByRole('dialog', { name: 'Page layout' });
  await layout.getByRole('combobox', { name: 'Position', exact: true }).selectOption('footer');
  await layout.getByRole('textbox', { name: 'Text to append' }).fill('Page');
  await layout.getByRole('button', { name: 'Add text', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Text added to the footer in section 1.');
  await layout.getByRole('combobox', { name: 'Number format', exact: true }).selectOption('upperRoman');
  await layout.getByRole('spinbutton', { name: 'Restart at', exact: true }).fill('7');
  await layout.getByRole('button', { name: 'Apply page numbering', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Page numbering applied to section 1.');
  await layout.getByRole('button', { name: 'Done', exact: true }).click();

  const footerText = editable(page).first().getByText('Page', { exact: true });
  await footerText.scrollIntoViewIfNeeded();
  const bounds = await footerText.boundingBox();
  expect(bounds).not.toBeNull();
  await page.mouse.dblclick(bounds!.x + bounds!.width / 2, bounds!.y + bounds!.height / 2);
  await expect(page.locator('.sd-header-footer[contenteditable="true"]')).toBeFocused();
  await page.keyboard.press('ControlOrMeta+a');
  await expect.poll(() => page.evaluate(() => document.getSelection()?.toString().trim())).toBe('Page');
  await page.keyboard.insertText('Page ');
  await expect.poll(() => page.evaluate(() => document.activeElement?.textContent)).toMatch(/^Page[ \u00a0]$/);
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Insert page number', exact: true }).click();
  await page.keyboard.insertText(' of ');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Insert total pages', exact: true }).click();
  await page.keyboard.press('Escape');

  await expect(editable(page).first()).toContainText('Page VII of 2');
  await expect(editable(page).last()).toContainText('Page VIII of 2');
  await expect(page.locator('#save-label')).toHaveText('Saved on this device');
  const zip = await captureDocx(page, info, 'page-fields.docx');
  const body = await zip.file('word/document.xml')?.async('string');
  const numbering = body?.match(/<w:pgNumType\b[^>]*>/)?.[0];
  expect(numbering).toContain('w:fmt="upperRoman"');
  expect(numbering).toContain('w:start="7"');
  const parts = zip.file(/^word\/footer[^/]*\.xml$/);
  expect(parts).toHaveLength(1);
  const footer = await parts[0].async('string');
  expect(footer).toMatch(/<w:instrText[^>]*>\s*PAGE\s*<\/w:instrText>/);
  expect(footer).toMatch(/<w:instrText[^>]*>\s*NUMPAGES\s+\\\*\s+Arabic\s*<\/w:instrText>/);

  await page.reload();
  await expect(page.getByRole('textbox', { name: 'Document name' })).toHaveValue('Numbered document');
  await expect(editable(page).last()).toContainText('Page VIII of 2');
});

test('changes a single section while preserving the preceding section layout', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Two sections');
  await page.keyboard.insertText('Portrait section');
  await page.keyboard.press('Enter');
  await page.keyboard.insertText('Landscape section');
  await editable(page).first().getByText('Portrait section', { exact: true }).click();
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Insert section break after paragraph', exact: true }).click();
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  const layout = page.getByRole('dialog', { name: 'Page layout' });
  const sections = layout.getByRole('combobox', { name: 'Section', exact: true });
  await sections.selectOption({ label: 'Section 2' });
  await layout.getByRole('combobox', { name: 'Orientation', exact: true }).selectOption('landscape');
  await layout.getByRole('button', { name: 'Apply paper', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Paper settings applied to section 2.');
  await layout.getByRole('combobox', { name: 'Start this section on', exact: true }).selectOption('oddPage');
  await layout.getByRole('button', { name: 'Apply section break', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Section break applied to section 2.');
  await sections.selectOption({ label: 'Section 1' });
  await expect(layout.getByRole('combobox', { name: 'Orientation', exact: true })).toHaveValue('portrait');
  await layout.getByRole('button', { name: 'Done', exact: true }).click();
  const zip = await captureDocx(page, info, 'section-layout.docx');
  const body = await zip.file('word/document.xml')?.async('string');
  const sectionsXml = body?.match(/<w:sectPr\b[^]*?<\/w:sectPr>/g);
  expect(sectionsXml).toHaveLength(2);
  expect(sectionsXml?.[0]).toMatch(/<w:pgSz\b[^>]*w:w="12240"[^>]*w:h="15840"/);
  expect(sectionsXml?.[1]).toContain('w:orient="landscape"');
  expect(sectionsXml?.[1]).toContain('w:val="oddPage"');
});

test('renders a different running header on even pages', async ({ page }, info) => {
  await openWorkspace(page);
  await blankDocument(page, 'Odd and even pages');
  await page.keyboard.insertText('First body');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Insert page break', exact: true }).click();
  await page.keyboard.insertText('Second body');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  const layout = page.getByRole('dialog', { name: 'Page layout' });
  await layout.getByRole('textbox', { name: 'Text to append' }).fill('Odd-page running title');
  await layout.getByRole('button', { name: 'Add text', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Text added to the header in section 1.');
  await layout.getByRole('checkbox', { name: 'Different odd and even pages for the document' }).check();
  await expect(layout.getByRole('status')).toHaveText('Odd and even page behavior updated.');
  await layout.getByRole('combobox', { name: 'Pages', exact: true }).selectOption('even');
  await layout.getByRole('textbox', { name: 'Text to append' }).fill('Even-page running title');
  await layout.getByRole('button', { name: 'Add text', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Text added to the header in section 1.');
  await layout.getByRole('button', { name: 'Done', exact: true }).click();
  await expect(editable(page).first()).toContainText('Odd-page running title');
  await expect(editable(page).last()).toContainText('Even-page running title');
  const zip = await captureDocx(page, info, 'odd-even.docx');
  const settings = await zip.file('word/settings.xml')?.async('string');
  expect(settings).toMatch(/<w:evenAndOddHeaders\b(?![^>]*w:val="0")/);
  const body = await zip.file('word/document.xml')?.async('string');
  expect(body).toMatch(/<w:headerReference\b[^>]*w:type="even"/);
});

test('prints a fractional A3 sheet as one physical PDF page', async ({ page, browserName }, info) => {
  test.skip(browserName !== 'chromium', 'Playwright PDF export is Chromium-specific.');
  await openWorkspace(page);
  await blankDocument(page, 'A3 sheet');
  await page.keyboard.insertText('A3 layout verification');
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Page layout…', exact: true }).click();
  const layout = page.getByRole('dialog', { name: 'Page layout' });
  await layout.getByRole('combobox', { name: 'Paper size', exact: true }).selectOption('a3');
  await layout.getByRole('button', { name: 'Apply paper', exact: true }).click();
  await expect(layout.getByRole('status')).toHaveText('Paper settings applied to section 1.');
  await layout.getByRole('button', { name: 'Done', exact: true }).click();
  await expect.poll(async () => {
    const pixels = await editable(page).first().evaluate((item) => parseFloat((item as HTMLElement).style.height));
    return pixels;
  }).toBeGreaterThan(1500);
  const pdf = await page.pdf({ path: info.outputPath('a3.pdf'), preferCSSPageSize: true, printBackground: true });
  const contents = pdf.toString('latin1');
  expect(contents.match(/\/Type\s*\/Page\b/g)).toHaveLength(1);
  const paper = contents.match(/\/MediaBox\s*\[0\s+0\s+([\d.]+)\s+([\d.]+)\]/);
  expect(paper).not.toBeNull();
  expect(Math.abs(Number(paper![1]) - 841.89)).toBeLessThan(1);
  expect(Math.abs(Number(paper![2]) - 1190.55)).toBeLessThan(1);
});
