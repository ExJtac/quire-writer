import { createHash, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { attachmentRoute, type Attachment, type AttachmentManifest } from '../src/attachment-contract';
import { startServer, stopServer, type Server } from './fixtures/collaboration-server';

const document = (page: Page) => page.locator('.document-editor:not(.staging) .superdoc-page');

async function fileAction(page: Page, name: string) {
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name, exact: true }).click();
}

async function joinRoom(page: Page, invitation: string) {
  await fileAction(page, 'Share and coauthor…');
  await page.getByLabel('Invitation to join').fill(invitation);
  await page.getByRole('button', { name: 'Join document' }).click();
  await expect(page.locator('#notice')).toHaveText('Joined the shared document.', { timeout: 14_000 });
}

async function shareRoom(page: Page, server: Server): Promise<string> {
  await fileAction(page, 'Share and coauthor…');
  await page.getByLabel('Collaboration server').fill(server.address);
  await page.getByRole('button', { name: 'Start sharing' }).click();
  const invitationInput = page.getByLabel('Editor invitation');
  await expect(invitationInput).toBeVisible({ timeout: 20_000 });
  const invitation = await invitationInput.inputValue();
  await page.getByRole('button', { name: 'Done', exact: true }).click();
  return invitation;
}

async function openAttachments(page: Page) {
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Attachments…', exact: true }).click();
  return page.getByRole('dialog', { name: 'Document attachments' });
}

function roomFilesEndpoint(invitation: string): { room: string; endpoint: string; headers: { Authorization: string } } {
  const address = new URL(invitation);
  const token = address.hash.slice('#quire='.length);
  const room = createHash('sha256').update(token).digest('hex');
  return { room, endpoint: `http://${address.host}${attachmentRoute}${room}`, headers: { Authorization: 'Bearer ' + token } };
}

function uploadBatch(files: Attachment[], bodies: Buffer[]): Buffer {
  const metadata = Buffer.from(JSON.stringify(files));
  const prefix = Buffer.alloc(4);
  prefix.writeUInt32BE(metadata.length);
  return Buffer.concat([prefix, metadata, ...bodies]);
}

test('coauthors between browser profiles and restores the room after a server restart', async ({ page, browser, baseURL }) => {
  test.setTimeout(70_000);
  const storage = await mkdtemp(join(tmpdir(), 'quire-room-integration-'));
  let server: Server | undefined;
  const peers: Page[] = [];
  try {
    server = await startServer(storage);
    await page.goto('/');
    await expect(document(page)).toContainText('Welcome to Quire.');
    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
    await page.keyboard.insertText('Shared starting text. ');
    const invitation = await shareRoom(page, server);

    const peer = await browser.newPage({ baseURL });
    peers.push(peer);
    await peer.goto('/');
    const peerSocket = peer.waitForEvent('websocket');
    await joinRoom(peer, invitation);
    await expect(document(peer)).toContainText('Shared starting text.');
    await peer.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
    await peer.keyboard.insertText('Peer contribution. ');
    await expect(document(page)).toContainText('Peer contribution.');
    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
    await page.keyboard.insertText('Creator contribution. ');
    await expect(document(peer)).toContainText('Creator contribution.');

    await fileAction(peer, 'Shared document…');
    await peer.getByRole('button', { name: 'Leave shared session' }).click();
    await expect(peer.locator('#notice')).toHaveText('Left the shared session. Your local draft is saved.');
    const socket = await peerSocket;
    await expect.poll(() => socket.isClosed()).toBe(true);
    await expect(document(peer)).toContainText('Creator contribution.');
    await expect.poll(async () => (await readdir(storage)).some((file) => file.endsWith('.yjs'))).toBe(true);
    await fileAction(page, 'Shared document…');
    await page.getByRole('button', { name: 'Leave shared session' }).click();
    await expect(page.locator('#notice')).toHaveText('Left the shared session. Your local draft is saved.');
    await stopServer(server);

    server = await startServer(storage);
    const restarted = new URL(invitation);
    restarted.port = new URL(server.address).port;
    const returning = await browser.newPage({ baseURL });
    peers.push(returning);
    await returning.goto('/');
    await joinRoom(returning, restarted.href);
    await expect(document(returning)).toContainText('Peer contribution.');
    await expect(document(returning)).toContainText('Creator contribution.');
  } finally {
    for (const peer of peers) await peer.close().catch(() => {});
    await stopServer(server);
    await rm(storage, { recursive: true, force: true });
  }
});

test('shares attachments live, keeps original bytes, and reconnects after the server restarts', async ({ page, browser, baseURL, request }, info) => {
  test.setTimeout(115_000);
  const storage = await mkdtemp(join(tmpdir(), 'quire-shared-attachments-'));
  const peers: Page[] = [];
  let server: Server | undefined;
  const notes = Buffer.concat([Buffer.from('Original local briefing.\n'), Buffer.alloc(256 * 1024, 0x61)]);
  const clip = Buffer.from(await readFile(new URL('./fixtures/test-video.webm.base64', import.meta.url), 'utf8'), 'base64');
  try {
    server = await startServer(storage);
    await page.goto('/');
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');
    let panel = await openAttachments(page);
    await panel.getByLabel('Select attachments').setInputFiles({ name: 'Briefing.txt', mimeType: 'text/plain', buffer: notes });
    await expect(panel.getByText('Attachment added.', { exact: true })).toBeVisible();
    await panel.getByRole('button', { name: 'Done', exact: true }).click();
    const invitation = await shareRoom(page, server);

    const peer = await browser.newPage({ baseURL });
    peers.push(peer);
    await peer.goto('/');
    await expect(peer.locator('#save-label')).toHaveText('Saved on this device');
    await joinRoom(peer, invitation);
    panel = await openAttachments(peer);
    await expect(panel.getByText('Everyone with the invitation can open these attachments.')).toBeVisible();
    await expect(panel.getByRole('button', { name: 'Briefing.txt', exact: true })).toBeVisible();
    const downloading = peer.waitForEvent('download');
    await panel.getByRole('button', { name: 'Download attachment', exact: true }).click();
    await (await downloading).saveAs(info.outputPath('received-briefing.txt'));
    expect(await readFile(info.outputPath('received-briefing.txt'))).toEqual(notes);

    const owner = await openAttachments(page);
    await panel.getByLabel('Select attachments').setInputFiles({ name: 'Room tour.webm', mimeType: 'video/webm', buffer: clip });
    await expect(panel.getByText('Attachment added.', { exact: true })).toBeVisible();
    await owner.getByRole('button', { name: 'Room tour.webm', exact: true }).click();
    await expect.poll(() => owner.locator('video').evaluate((video) => (video as HTMLVideoElement).videoWidth)).toBe(48);
    await owner.getByRole('button', { name: 'Done', exact: true }).click();

    const address = new URL(invitation);
    const { endpoint, headers } = roomFilesEndpoint(invitation);
    expect((await request.get(endpoint)).status()).toBe(401);
    expect((await request.get(endpoint, { headers: { Authorization: 'Bearer ' + '0'.repeat(64) } })).status()).toBe(401);
    const manifest: AttachmentManifest = await (await request.get(endpoint, { headers })).json();
    expect(manifest.files.map(({ name }) => name)).toEqual(['Briefing.txt', 'Room tour.webm']);

    // The first file is valid, but a corrupted second file must prevent both
    // files becoming visible in the room or replacing the previous manifest.
    const digest = createHash('sha256').update('x').digest('hex');
    const invalidFiles = ['Ready.txt', 'Corrupt.txt'].map((name) => ({
      id: randomUUID(), name, mime: 'text/plain', digest, size: 1,
    }));
    const invalid = await request.post(endpoint, {
      headers: { ...headers, 'Content-Type': 'application/octet-stream' }, data: uploadBatch(invalidFiles, [Buffer.from('xy')]),
    });
    expect(invalid.status()).toBe(400);
    expect(await (await request.get(endpoint, { headers })).json()).toEqual(manifest);
    expect((await readdir(storage)).some((name) => name.startsWith('.attachment-upload-'))).toBe(false);

    await stopServer(server);
    server = await startServer(storage, Number(address.port));
    await panel.getByRole('button', { name: 'Done', exact: true }).click();
    await fileAction(peer, 'Shared document…');
    const sharing = peer.getByRole('dialog', { name: 'Share and coauthor' });
    await expect(sharing.getByLabel('Editor invitation')).toBeVisible();
    await sharing.getByRole('button', { name: 'Done', exact: true }).click();
    panel = await openAttachments(peer);
    await expect(panel.getByRole('button', { name: 'Attach files…', exact: true })).toBeEnabled({ timeout: 18_000 });
    await panel.getByLabel('Select attachments').setInputFiles({ name: 'After restart.txt', mimeType: 'text/plain', buffer: Buffer.from('Recovered room') });
    await expect(panel.getByText('Attachment added.', { exact: true })).toBeVisible({ timeout: 18_000 });
    await panel.getByRole('button', { name: 'Done', exact: true }).click();

    const returning = await browser.newPage({ baseURL });
    peers.push(returning);
    await returning.goto('/');
    await expect(returning.locator('#save-label')).toHaveText('Saved on this device');
    await joinRoom(returning, invitation);
    await fileAction(returning, 'Save a version');
    await expect(returning.locator('#notice')).toHaveText('Version saved on this device.');
    const exporting = returning.waitForEvent('download');
    await returning.getByRole('button', { name: 'Save DOCX', exact: true }).click();
    await (await exporting).saveAs(info.outputPath('shared-room.docx'));
    const word = await JSZip.loadAsync(await readFile(info.outputPath('shared-room.docx')));
    const latest: AttachmentManifest = await (await request.get(endpoint, { headers })).json();
    const original = latest.files.find(({ name }) => name === 'Room tour.webm')!;
    expect(await word.file(`customXml/quire-media/${original.id}.bin`)!.async('nodebuffer')).toEqual(clip);

    const returningPanel = await openAttachments(returning);
    await returningPanel.getByRole('button', { name: 'Room tour.webm', exact: true }).click();
    await returningPanel.getByRole('button', { name: 'Remove attachment', exact: true }).click();
    await expect(returningPanel.getByText('Attachment removed.', { exact: true })).toBeVisible();
    await openAttachments(page);
    await expect(owner.getByRole('button', { name: 'Room tour.webm', exact: true })).toHaveCount(0);
    await expect(owner.getByRole('button', { name: 'After restart.txt', exact: true })).toBeVisible();
    expect((await request.get(`${endpoint}/${original.id}`, { headers })).status()).toBe(404);

    await returningPanel.getByRole('button', { name: 'Done', exact: true }).click();
    await fileAction(returning, 'Version history…');
    await returning.getByRole('button', { name: 'Open as copy', exact: true }).click();
    await expect(returning.getByRole('textbox', { name: 'Document name' })).toHaveValue('Welcome to Quire version');
    await openAttachments(returning);
    await expect(returningPanel.getByRole('button', { name: 'Room tour.webm', exact: true })).toBeVisible();

    await fileAction(peer, 'Shared document…');
    await peer.getByRole('button', { name: 'Leave shared session', exact: true }).click();
    await expect(peer.locator('#notice')).toHaveText('Left the shared session. Your local draft is saved.');
    await peer.reload();
    await expect(peer.locator('#save-label')).toHaveText('Saved on this device');
    panel = await openAttachments(peer);
    await expect(panel.getByRole('button', { name: 'Briefing.txt', exact: true })).toBeVisible();
    await expect(panel.getByRole('button', { name: 'After restart.txt', exact: true })).toBeVisible();
  } finally {
    for (const peer of peers) await peer.close().catch(() => {});
    await stopServer(server);
    await rm(storage, { recursive: true, force: true });
  }
});

test('serializes concurrent attachment changes, deduplicates bytes, and handles upload retries', async ({ page, request }) => {
  const storage = await mkdtemp(join(tmpdir(), 'quire-shared-attachment-writes-'));
  let server: Server | undefined;
  try {
    server = await startServer(storage);
    await page.goto('/');
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');
    const { room, endpoint, headers } = roomFilesEndpoint(await shareRoom(page, server));
    const bytes = Buffer.alloc(0);
    const digest = createHash('sha256').update(bytes).digest('hex');
    const first = { id: randomUUID(), name: 'One.txt', mime: 'text/plain', size: 0, digest };
    const second = { ...first, id: randomUUID(), name: 'Two.txt' };
    const submit = (attachment: Attachment) => request.post(endpoint, {
      headers: { ...headers, 'Content-Type': 'application/octet-stream' }, data: uploadBatch([attachment], [bytes]),
    });
    const readers = async () => {
      for (let iteration = 0; iteration < 6; iteration += 1) {
        const result = await request.get(endpoint, { headers });
        expect(result.ok(), result.ok() ? undefined : `${result.status()} ${await result.text()}\n${server?.diagnostics()}`).toBe(true);
        const snapshot: AttachmentManifest = await result.json();
        expect(snapshot.files).toHaveLength(snapshot.revision);
      }
    };
    const [addedFirst, addedSecond] = await Promise.all([submit(first), submit(second), readers()]);
    for (const result of [addedFirst, addedSecond]) {
      expect(result.ok(), result.ok() ? undefined : `${result.status()} ${await result.text()}\n${server.diagnostics()}`).toBe(true);
    }
    const manifest: AttachmentManifest = await (await request.get(endpoint, { headers })).json();
    expect(manifest.revision).toBe(2);
    expect(new Set(manifest.files.map(({ id }) => id))).toEqual(new Set([first.id, second.id]));
    const directory = join(storage, 'attachments', room);
    expect((await readdir(directory)).sort()).toEqual([digest + '.bin', 'manifest.json'].sort());

    const retry = await submit(first);
    expect(await retry.json()).toEqual(manifest);
    expect((await submit({ ...first, name: 'Conflicting.txt' })).status()).toBe(409);
    expect((await request.delete(`${endpoint}/${first.id}`, { headers })).ok()).toBe(true);
    const remaining = await request.get(`${endpoint}/${second.id}`, { headers });
    expect(remaining.ok()).toBe(true);
    expect(await remaining.body()).toEqual(bytes);
    const removed = await request.delete(`${endpoint}/${second.id}`, { headers });
    expect(removed.ok(), removed.ok() ? undefined : `${removed.status()} ${await removed.text()}\n${server.diagnostics()}`).toBe(true);
    expect(await readdir(directory)).toEqual(['manifest.json']);
  } finally {
    await stopServer(server);
    await rm(storage, { recursive: true, force: true });
  }
});
