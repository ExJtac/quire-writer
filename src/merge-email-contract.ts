export const emailAttachmentType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
export const emailAttachmentLimit = 12 * 1024 * 1024;
export const emailTextLimit = 256 * 1024;
export const emailSubjectLimit = 500;
export const emailRequestLimit = Math.ceil(emailAttachmentLimit / 3) * 4 + emailTextLimit * 8 + 8192;
export const emailId = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;
export const emailToken = /^[0-9a-f]{64}$/;

export type EmailMessage = {
  id: string; to: string; subject: string; text: string; html?: string;
  attachment?: { name: string; bytes: ArrayBuffer };
};
export type EmailDelivery = 'accepted' | 'rejected' | 'unknown';

const atom = "[A-Za-z0-9!#$%&'*+/=?^_" + String.fromCharCode(96) + "{|}~-]+";
const localPart = new RegExp('^' + atom + '(?:\\.' + atom + ')*$');
const domainPart = /^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?$/i;

export function isEmailAddress(address: string): boolean {
  const at = address.lastIndexOf('@');
  return at > 0 && at <= 64 && address.length <= 254 &&
    localPart.test(address.slice(0, at)) && domainPart.test(address.slice(at + 1));
}

export function isEmailSubject(subject: string): boolean {
  return Boolean(subject.trim()) && subject.length <= emailSubjectLimit && !/[\u0000-\u001f\u007f\u2028\u2029]/u.test(subject);
}

export function emailRelayUrl(value: string): URL {
  try {
    const url = new URL(value);
    const local = ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname);
    if ((url.protocol === 'https:' || (local && url.protocol === 'http:')) &&
        !url.username && !url.password && !url.hash && !url.search) return url;
  } catch { /* An invalid address gets the same explanation. */ }
  throw new Error('Enter the HTTPS email relay endpoint or its HTTP address on this device.');
}
