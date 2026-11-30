import { HocuspocusProvider, HocuspocusProviderWebsocket } from '@hocuspocus/provider';
import { Doc } from 'yjs';
import { SharedAttachments } from './shared-attachments';
import { invitationKey, roomHttpEndpoint, viewerInvitationRoute, viewerTokenPrefix } from './collaboration-invitations';

const roomMetadata = 'quire-room';
export const localCollaborationServer = 'ws://127.0.0.1:12345';

export type SharedRoom = {
  invite: string;
  doc: Doc;
  provider: HocuspocusProvider;
  attachments: SharedAttachments;
  role: 'editor' | 'viewer';
  makeViewInvitation?: () => Promise<string>;
  name: () => string | undefined;
  publish: (name: string) => Promise<void>;
  close: () => void;
};

function hex(data: ArrayBuffer | Uint8Array): string {
  return [...new Uint8Array(data)].map((byte) => byte.toString(16).padStart(2, '0')).join('');
}

function endpoint(value: string): URL {
  try {
    const url = new URL(value);
    const local = ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname);
    if ((url.protocol === 'wss:' || (url.protocol === 'ws:' && local)) && !url.username && !url.password) return url;
  } catch { /* Report invalid server addresses consistently. */ }
  throw new Error('Enter a secure wss:// server address or a ws:// address on this device.');
}

export function newInvitation(server: string): string {
  const url = endpoint(server);
  if (url.hash) throw new Error('Enter the server address without an invitation fragment.');
  url.hash = 'quire=' + hex(crypto.getRandomValues(new Uint8Array(32)));
  return url.href;
}

function confirmPublished(provider: HocuspocusProvider): Promise<void> {
  return new Promise((resolve, reject) => {
    const cleanup = () => {
      window.clearTimeout(timeout);
      provider.off('unsyncedChanges', check);
    };
    const check = () => {
      if (provider.hasUnsyncedChanges) return;
      cleanup();
      resolve();
    };
    const timeout = window.setTimeout(() => {
      cleanup();
      reject(new Error('The collaboration server did not confirm the shared document.'));
    }, 10_000);
    provider.on('unsyncedChanges', check);
    check();
  });
}

export async function connectRoom(invitation: string): Promise<SharedRoom> {
  const url = endpoint(invitation);
  const view = /^#quire-view=([a-f0-9]{64})\.([a-f0-9]{64})$/.exec(url.hash);
  const token = view ? viewerTokenPrefix + view[2] : /^#quire=([a-f0-9]{64})$/.exec(url.hash)?.[1];
  if (!token) throw new Error('Paste a Quire collaboration invitation.');
  const invite = url.href;
  url.hash = '';
  const room = view ? view[1] : hex(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(token)));
  const socket = new HocuspocusProviderWebsocket({ url: url.href, connect: false });
  const doc = new Doc();
  let closed = false;
  let provider: HocuspocusProvider | undefined;
  let attachments: SharedAttachments | undefined;
  const close = () => {
    if (closed) return;
    closed = true;
    attachments?.close();
    try {
      provider?.destroy();
    } finally {
      try { socket.destroy(); } finally { doc.destroy(); }
    }
  };
  try {
    const connected = await new Promise<HocuspocusProvider>((resolve, reject) => {
      const fail = (error: Error) => {
        window.clearTimeout(timeout);
        reject(error);
      };
      const timeout = window.setTimeout(() => fail(new Error('Could not connect to the collaboration server.')), 10_000);
      try {
        const transport = new HocuspocusProvider({
          name: room,
          token,
          websocketProvider: socket,
          document: doc,
          broadcast: false,
          connect: false,
          quiet: true,
          onSynced: ({ state }) => {
            if (!state) return;
            window.clearTimeout(timeout);
            resolve(transport);
          },
          onAuthenticationFailed: () => fail(new Error('The collaboration server rejected the invitation.')),
        });
        provider = transport;
        void transport.connect().catch(() => fail(new Error('Could not connect to the collaboration server.')));
      } catch (error) {
        window.clearTimeout(timeout);
        reject(error);
      }
    });
    if (view && connected.authorizedScope !== 'readonly') throw new Error('The server did not grant view-only access.');
    const role = connected.authorizedScope === 'readonly' ? 'viewer' : 'editor';
    attachments = new SharedAttachments(url, room, token, connected, role === 'viewer');
    const metadata = doc.getMap(roomMetadata);
    return {
      invite, doc, provider: connected, attachments, close, role,
      makeViewInvitation: role === 'editor' ? async () => {
        const target = roomHttpEndpoint(url, viewerInvitationRoute, room);
        const response = await fetch(target, { method: 'POST', redirect: 'error', credentials: 'omit', cache: 'no-store',
          headers: { Authorization: 'Bearer ' + token }, signal: AbortSignal.timeout(10_000) });
        if (!response.ok) throw new Error('The collaboration server could not create a view-only invitation.');
        const body: unknown = await response.json();
        if (!body || typeof body !== 'object' || !('token' in body) ||
            typeof body.token !== 'string' || !invitationKey.test(body.token)) {
          throw new Error('The collaboration server returned an invalid view-only invitation.');
        }
        const address = new URL(url);
        address.hash = 'quire-view=' + room + '.' + body.token;
        return address.href;
      } : undefined,
      name: () => {
        const name = metadata.get('name');
        return typeof name === 'string' && name.trim() ? name : undefined;
      },
      publish: async (name) => {
        if (role !== 'editor') throw new Error('This invitation grants view-only access.');
        metadata.set('name', name);
        await confirmPublished(connected);
      },
    };
  } catch (error) {
    close();
    throw error;
  }
}
