export const viewerInvitationRoute = '/_quire/view-invitation/';
export const invitationKey = /^[a-f0-9]{64}$/;
export const viewerTokenPrefix = 'view:';

export function invitationBearer(value: string | undefined): string | undefined {
  return /^Bearer ((?:view:)?[a-f0-9]{64})$/i.exec(value ?? '')?.[1];
}

export function roomHttpEndpoint(address: URL, route: string, room: string): URL {
  const url = new URL(address);
  url.protocol = url.protocol === 'wss:' ? 'https:' : 'http:';
  url.pathname = url.pathname.replace(/\/+$/, '') + route + room;
  return url;
}
