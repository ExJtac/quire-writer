export const viewerInvitationRoute = '/_quire/view-invitation/';
export const invitationKey = /^[a-f0-9]{64}$/;
export const viewerTokenPrefix = 'view:';
export const limitedInvitations = {
  viewer: { route: viewerInvitationRoute, prefix: viewerTokenPrefix, fragment: 'quire-view' },
  commenter: { route: '/_quire/comment-invitation/', prefix: 'comment:', fragment: 'quire-comment' },
} as const;
export type LimitedRole = keyof typeof limitedInvitations;
export type SharedRole = 'editor' | LimitedRole;

export const invitationLabels = { editor: 'Editor invitation', viewer: 'View-only invitation', commenter: 'Commenter invitation' } as const;

export function invitationBearer(value: string | undefined): string | undefined {
  return /^Bearer ((?:view:|comment:)?[a-f0-9]{64})$/i.exec(value ?? '')?.[1];
}

export function roomHttpEndpoint(address: URL, route: string, room: string): URL {
  const url = new URL(address);
  url.protocol = url.protocol === 'wss:' ? 'https:' : 'http:';
  url.pathname = url.pathname.replace(/\/+$/, '') + route + room;
  return url;
}
