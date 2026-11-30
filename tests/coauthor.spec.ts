import { createHash, randomUUID } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { HocuspocusProvider, HocuspocusProviderWebsocket } from '@hocuspocus/provider';
import { Doc } from 'yjs';
import { attachmentRoute, type Attachment, type AttachmentManifest } from '../src/attachment-contract';
import { limitedInvitations, viewerInvitationRoute, type SharedRole } from '../src/collaboration-invitations';
import { reviewRoute } from '../src/review-contract';
import { startServer, stopServer, type Server } from './fixtures/collaboration-server';

const document = (page: Page) => page.locator('.document-editor:not(.staging) .superdoc-page');

async function fileAction(page: Page, name: string) {
  await page.locator('#file-menu summary').click();
  await page.getByRole('button', { name, exact: true }).click();
}

async function joinRoom(page: Page, invitation: string, role: SharedRole = 'editor') {
  await fileAction(page, 'Share and coauthor…');
  await page.getByLabel('Invitation to join').fill(invitation);
  await page.getByRole('button', { name: 'Join document' }).click();
  await expect(page.locator('#notice')).toHaveText({
    editor: 'Joined the shared document.', viewer: 'Joined the shared document with view-only access.',
    commenter: 'Joined the shared document with commenting access.',
  }[role], { timeout: 14_000 });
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

async function openReview(page: Page) {
  await page.locator('.quick-menu summary').click();
  await page.getByRole('button', { name: 'Review comments…', exact: true }).click();
  return page.getByRole('dialog', { name: 'Review comments' });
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

test('view-only invitations enforce document and attachment permissions and survive a restart', async ({ page, browser, baseURL, request }) => {
  test.setTimeout(75_000);
  const storage = await mkdtemp(join(tmpdir(), 'quire-viewer-role-'));
  let server: Server | undefined;
  let viewer: Page | undefined;
  const original = Buffer.from('View-only attachment');
  try {
    server = await startServer(storage);
    await page.goto('/');
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');
    // A main document with no linked parts has no document-level relationships part.
    const minimal = new JSZip();
    minimal.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    minimal.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    minimal.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>A minimal shared document.</w:t></w:r></w:p></w:body></w:document>');
    await page.locator('#file-input').setInputFiles({ name: 'Minimal shared document.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: await minimal.generateAsync({ type: 'nodebuffer' }) });
    await expect(document(page)).toContainText('A minimal shared document.');
    const panel = await openAttachments(page);
    await panel.getByLabel('Select attachments').setInputFiles({ name: 'Brief.txt', mimeType: 'text/plain', buffer: original });
    await expect(panel.locator('#attachment-status')).toHaveText('Attachment added.');
    await panel.getByRole('button', { name: 'Done', exact: true }).click();
    const editor = await shareRoom(page, server);
    await fileAction(page, 'Shared document…');
    const roleDialog = page.getByRole('dialog', { name: 'Share and coauthor' });
    await roleDialog.getByRole('button', { name: 'Get view-only invitation' }).click();
    const invitation = roleDialog.getByLabel('View-only invitation', { exact: true });
    await expect(invitation).toBeVisible();
    const view = new URL(await invitation.inputValue());
    await roleDialog.getByRole('button', { name: 'Done', exact: true }).click();

    const { room, endpoint } = roomFilesEndpoint(editor);
    const [, token] = new RegExp('^#quire-view=' + room + '\\.([a-f0-9]{64})$').exec(view.hash)!;
    expect(view.hash).not.toContain(new URL(editor).hash.slice('#quire='.length));
    const headers = { Authorization: 'Bearer view:' + token };
    const manifest: AttachmentManifest = await (await request.get(endpoint, { headers })).json();
    expect(manifest.files.map(({ name }) => name)).toEqual(['Brief.txt']);
    const asset = endpoint + '/' + manifest.files[0].id;
    expect(await (await request.get(asset, { headers })).body()).toEqual(original);
    expect((await request.post(endpoint, { headers })).status()).toBe(403);
    expect((await request.delete(asset, { headers })).status()).toBe(403);
    expect((await request.post('http://' + view.host + viewerInvitationRoute + room, { headers })).status()).toBe(403);

    viewer = await browser.newPage({ baseURL });
    await viewer.goto('/');
    await joinRoom(viewer, view.href, 'viewer');
    await expect(document(viewer)).toContainText('A minimal shared document.');
    await expect(viewer.getByRole('combobox', { name: 'Document mode' })).toHaveValue('viewing');
    await expect(viewer.getByRole('combobox', { name: 'Document mode' })).toBeDisabled();
    const viewPanel = await openAttachments(viewer);
    await expect(viewPanel.getByRole('button', { name: 'Attach files…' })).toBeDisabled();
    await viewPanel.getByRole('button', { name: 'Brief.txt', exact: true }).click();
    await expect(viewPanel.getByRole('button', { name: 'Download attachment' })).toBeEnabled();
    await expect(viewPanel.getByRole('button', { name: 'Remove attachment' })).toBeDisabled();
    await viewPanel.getByRole('button', { name: 'Done', exact: true }).click();

    const readerDoc = new Doc();
    const socket = new HocuspocusProviderWebsocket({ url: server.address, connect: false, quiet: true });
    const transport = new HocuspocusProvider({ name: room, token: 'view:' + token, websocketProvider: socket,
      document: readerDoc, awareness: null, broadcast: false, connect: false, quiet: true });
    try {
      await transport.connect();
      await expect.poll(() => transport.synced).toBe(true);
      expect(transport.authorizedScope).toBe('readonly');
      // Exercise the normal sync API against a server-authorized viewing connection.
      readerDoc.getMap('quire-room').set('name', 'Viewer write');
      expect(transport.hasUnsyncedChanges).toBe(true);
      await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 3, y: 9 } });
      await page.keyboard.insertText('Live revision. ');
      await expect(document(viewer)).toContainText('Live revision.');
      expect(transport.hasUnsyncedChanges).toBe(true);
    } finally {
      transport.destroy();
      socket.destroy();
      readerDoc.destroy();
    }

    await fileAction(viewer, 'Shared document…');
    await expect(viewer.getByRole('textbox', { name: 'View-only invitation', exact: true })).toBeVisible();
    await viewer.getByRole('button', { name: 'Leave shared session' }).click();
    await expect(viewer.getByRole('combobox', { name: 'Document mode' })).toBeEnabled();
    await fileAction(page, 'Shared document…');
    await page.getByRole('button', { name: 'Leave shared session' }).click();
    await expect(page.locator('#notice')).toContainText('Left the shared session.');
    await stopServer(server);
    server = await startServer(storage);
    view.port = new URL(server.address).port;
    await joinRoom(viewer, view.href, 'viewer');
    await expect(document(viewer)).toContainText('Live revision.');
    await expect(viewer.getByRole('textbox', { name: 'Document name' })).toHaveValue('Minimal shared document');
  } finally {
    await viewer?.close().catch(() => {});
    await stopServer(server);
    await rm(storage, { recursive: true, force: true });
  }
});

test('grants commenters separate review permission and persists resolved comments', async ({ page, browser, baseURL, request }) => {
  test.setTimeout(90_000);
  const storage = await mkdtemp(join(tmpdir(), 'quire-commenter-role-'));
  let server: Server | undefined;
  const peers: Page[] = [];
  try {
    server = await startServer(storage);
    await page.goto('/');
    await expect(page.locator('#save-label')).toHaveText('Saved on this device');
    const editor = await shareRoom(page, server);
    const room = roomFilesEndpoint(editor);
    await fileAction(page, 'Shared document…');
    const share = page.getByRole('dialog', { name: 'Share and coauthor' });
    await share.getByRole('button', { name: 'Get commenter invitation' }).click();
    const commentLink = share.getByLabel('Commenter invitation', { exact: true });
    await expect(commentLink).toBeVisible();
    const comment = new URL(await commentLink.inputValue());
    await share.getByRole('button', { name: 'Get view-only invitation' }).click();
    const viewLink = share.getByLabel('View-only invitation', { exact: true });
    await expect(viewLink).toBeVisible();
    const view = new URL(await viewLink.inputValue());
    await share.getByRole('button', { name: 'Done', exact: true }).click();

    const limitedToken = (address: URL, role: 'viewer' | 'commenter') => {
      const { prefix, fragment } = limitedInvitations[role];
      const token = address.hash.slice(`#${fragment}=${room.room}.`.length);
      expect(token).toMatch(/^[a-f0-9]{64}$/);
      return { Authorization: 'Bearer ' + prefix + token };
    };
    const headers = limitedToken(comment, 'commenter');
    const viewHeaders = limitedToken(view, 'viewer');
    const endpoint = 'http://' + comment.host + reviewRoute + room.room;
    const payload = { id: randomUUID(), author: 'Visitor', text: 'Please review the opening.', quote: '' };
    expect((await request.post(endpoint, { headers: viewHeaders, data: payload })).status()).toBe(403);
    expect((await request.post(room.endpoint, { headers })).status()).toBe(403);
    expect((await request.post('http://' + comment.host + limitedInvitations.commenter.route + room.room, { headers })).status()).toBe(403);

    const commenter = await browser.newPage({ baseURL });
    const viewer = await browser.newPage({ baseURL });
    peers.push(commenter, viewer);
    await commenter.goto('/');
    await joinRoom(commenter, comment.href, 'commenter');
    await expect(commenter.getByRole('combobox', { name: 'Document mode' })).toBeDisabled();
    await expect(commenter.getByRole('textbox', { name: 'Document name' })).toBeDisabled();
    await viewer.goto('/');
    await joinRoom(viewer, view.href, 'viewer');
    const viewerReview = await openReview(viewer);
    await expect(viewerReview.getByRole('button', { name: 'Post comment' })).toBeHidden();
    const editorReview = await openReview(page);
    await document(commenter).getByText('Welcome to Quire.', { exact: true }).first().selectText();
    const commenterReview = await openReview(commenter);
    await expect(commenterReview.locator('#review-quote')).toHaveText('Welcome to Quire.');
    await commenterReview.getByLabel('Display name').fill('Ada');
    await commenterReview.getByLabel('Comment', { exact: true }).fill('Check the introductory example.');
    await commenterReview.getByRole('button', { name: 'Post comment' }).click();
    await expect(commenterReview.getByRole('status')).toHaveText('Comment posted.');
    const row = editorReview.locator('li').filter({ hasText: 'Check the introductory example.' });
    await expect(row).toContainText('Ada · Commenter');
    await expect(row.locator('blockquote')).toHaveText('Welcome to Quire.');
    await expect(viewerReview.locator('li')).toContainText('Check the introductory example.');
    const id = await row.getAttribute('data-review-id');
    expect(id).toBeTruthy();
    // Exercise these requests in the commenter's browser after the interactive
    // step, including the CORS preflight for the permission check.
    const statuses = await commenter.evaluate(async ({ endpoint, headers, id }) => {
      async function send(method: 'PATCH' | 'POST', body: object) {
        const response = await fetch(endpoint, {
          method, headers: { ...headers, 'Content-Type': 'application/json' },
          body: JSON.stringify(body),
        });
        return response.status;
      }
      return {
        resolution: await send('PATCH', { id, resolved: true }),
        replay: await send('POST', { id, author: 'Ada', text: 'Check the introductory example.', quote: 'Welcome to Quire.' }),
      };
    }, { endpoint, headers, id });
    expect(statuses).toEqual({ resolution: 403, replay: 200 });
    await expect(editorReview.locator('li')).toHaveCount(1);
    await row.getByRole('button', { name: 'Resolve comment' }).click();
    await expect(editorReview.getByRole('status')).toHaveText('Comment resolved.');
    await expect(commenterReview.locator('li')).toContainText('Resolved');
    await expect(viewerReview.locator('li')).toContainText('Resolved');
    await expect(commenterReview.getByRole('button', { name: 'Reopen comment' })).toBeHidden();
    await page.getByRole('button', { name: 'Done', exact: true }).click();
    await expect(document(page)).toContainText('Welcome to Quire.');
    await expect(document(page)).not.toContainText('Check the introductory example.');

    await fileAction(page, 'Shared document…');
    await page.getByRole('button', { name: 'Leave shared session' }).click();
    await expect(page.locator('#notice')).toContainText('Left the shared session.');
    await Promise.all(peers.splice(0).map((peer) => peer.close()));
    await stopServer(server);
    server = await startServer(storage);
    comment.port = new URL(server.address).port;
    const returning = await browser.newPage({ baseURL });
    peers.push(returning);
    await returning.goto('/');
    await joinRoom(returning, comment.href, 'commenter');
    const restored = await openReview(returning);
    await expect(restored.locator('li')).toContainText('Check the introductory example.');
    await expect(restored.locator('li')).toContainText('Resolved');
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

    await page.locator('.superdoc-page .superdoc-fragment').first().click({ position: { x: 4, y: 9 } });
    const owner = await openAttachments(page);
    await panel.getByLabel('Select attachments').setInputFiles({ name: 'Room tour.webm', mimeType: 'video/webm', buffer: clip });
    await expect(panel.getByText('Attachment added.', { exact: true })).toBeVisible();
    await owner.getByRole('button', { name: 'Room tour.webm', exact: true }).click();
    await expect.poll(() => owner.locator('video').evaluate((video) => (video as HTMLVideoElement).videoWidth)).toBe(48);
    await owner.getByRole('button', { name: 'Insert media link', exact: true }).click();
    await expect(owner).toBeHidden();
    await panel.getByRole('button', { name: 'Done', exact: true }).click();
    const peerMedia = peer.locator('.superdoc-page a[href^="https://quire.invalid/attachment/"]');
    await expect.poll(async () => (await peerMedia.allTextContents()).join('')).toBe('Play Room tour.webm');
    expect(await peerMedia.evaluateAll((fragments) => new Set(fragments.map((link) => link.getAttribute('href'))).size)).toBe(1);
    await peer.getByLabel('Document mode').selectOption('viewing');
    await peerMedia.last().click();
    await expect.poll(() => peer.locator('#document-media-player video').evaluate((player: HTMLVideoElement) => player.videoWidth)).toBe(48);
    await peer.getByRole('button', { name: 'Close player', exact: true }).click();
    await peer.getByLabel('Document mode').selectOption('editing');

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
