import { escapeXml, wordNamespace as word } from './docx';
import { emailAttachmentLimit, emailTextLimit, emailToken, isEmailAddress, isEmailSubject,
  type EmailDelivery, type EmailMessage } from './merge-email-contract';
import { recipientText, type Recipients, type RecipientValue } from './recipient-data';

export type EmailDestination = { kind: 'email'; column: string; subject: string; format: 'plain' | 'html'; attachDocument: boolean };

export function emailHeaders(options: EmailDestination, columns: Recipients['columns']) {
  const addressColumn = columns.indexOf(options.column);
  if (addressColumn < 0) throw new Error('Choose the recipient email address column.');
  if (!isEmailSubject(options.subject)) throw new Error('Enter a subject on one line.');
  const placeholders = [...options.subject.matchAll(/\{\{\s*([^{}]+?)\s*}}/g)];
  const subjectColumns = placeholders.map((match) => {
    const index = columns.indexOf(match[1]);
    if (index < 0) throw new Error('The email subject uses an unknown column “' + match[1] + '”.');
    return index;
  });
  if (/[{}]{2}/.test(options.subject.replace(/\{\{\s*([^{}]+?)\s*}}/g, ''))) {
    throw new Error('Use matching double braces around each subject column.');
  }
  return (row: RecipientValue[], index: number) => {
    const to = recipientText(row[addressColumn]).trim();
    if (!isEmailAddress(to)) throw new Error('Recipient ' + (index + 1) + ' needs one valid email address.');
    let placeholder = 0;
    const subject = options.subject.replace(/\{\{\s*([^{}]+?)\s*}}/g, () => recipientText(row[subjectColumns[placeholder++]])).trim();
    if (!isEmailSubject(subject)) throw new Error('Recipient ' + (index + 1) + ' needs a subject on one line of at most 500 characters.');
    return { to, subject };
  };
}
function bodyContent(xml: Document): { text: string; html: string } {
  const body = xml.getElementsByTagNameNS(word, 'body')[0];
  if (!body) throw new Error('The Word document has no message body.');
  const omitted = new Set(['del', 'moveFrom', 'drawing', 'pict', 'txbxContent', 'pPr', 'rPr', 'tcPr', 'trPr', 'tblPr', 'tblGrid', 'sectPr']);
  function render(node: Element): { text: string; html: string } {
    if (node.namespaceURI !== word || omitted.has(node.localName)) return { text: '', html: '' };
    if (node.localName === 't') {
      const text = node.textContent ?? '';
      return { text, html: escapeXml(text) };
    }
    if (node.localName === 'br' || node.localName === 'cr') return { text: '\n', html: '<br>' };
    if (node.localName === 'tab') return { text: '\t', html: '&emsp;' };
    const children = [...node.children].map(render);
    const text = children.map((part) => part.text).join(node.localName === 'tr' ? '\t' : '');
    let html = children.map((part) => part.html).join('');
    if (node.localName === 'r') {
      const attrs = [...node.children].find((child) => child.namespaceURI === word && child.localName === 'rPr');
      const active = (name: string) => [...attrs?.children ?? []].some((child) =>
        child.namespaceURI === word && child.localName === name && !['0', 'off', 'false', 'none'].includes(child.getAttributeNS(word, 'val') ?? ''));
      if (active('vanish')) return { text: '', html: '' };
      if (active('b')) html = '<strong>' + html + '</strong>';
      if (active('i')) html = '<em>' + html + '</em>';
      if (active('u')) html = '<u>' + html + '</u>';
    }
    switch (node.localName) {
      case 'p': return { text: text + '\n', html: '<p>' + (html || '<br>') + '</p>' };
      case 'tbl': return { text: text + '\n', html: '<table><tbody>' + html + '</tbody></table>' };
      case 'tr': return { text: text + '\n', html: '<tr>' + html + '</tr>' };
      case 'tc': return { text: text.trim(), html: '<td>' + html + '</td>' };
      default: return { text, html };
    }
  }
  const { text, html } = render(body);
  return { text: text.trim(), html };
}

export function emailMessage(xml: Document, header: Pick<EmailMessage, 'to' | 'subject'>,
  options: EmailDestination, attachment?: EmailMessage['attachment']): EmailMessage {
  const { text, html } = bodyContent(xml);
  if ((!text && !attachment) || text.length > emailTextLimit || (options.format === 'html' && html.length > emailTextLimit)) {
    throw new Error('Use a nonempty email body within the 256 KB body limit or attach the personalized Word file.');
  }
  if (attachment && attachment.bytes.byteLength > emailAttachmentLimit) throw new Error('Each email attachment must be 12 MB or less.');
  return { id: crypto.randomUUID(), ...header, text, html: options.format === 'html' ? html : undefined, attachment };
}

function emailBase64(bytes: ArrayBuffer): string {
  const source = new Uint8Array(bytes);
  let result = '';
  for (let index = 0; index < source.length; index += 24_576) {
    result += btoa(String.fromCharCode(...source.subarray(index, index + 24_576)));
  }
  return result;
}

export async function deliverEmail(message: EmailMessage, endpoint: URL, token: string): Promise<EmailDelivery> {
  if (!emailToken.test(token)) throw new Error('Enter the relay’s 64-character hexadecimal access token.');
  const { attachment, ...values } = message;
  const response = await fetch(endpoint, { method: 'POST', redirect: 'error', credentials: 'omit', cache: 'no-store',
    signal: AbortSignal.timeout(120_000), headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + token },
    body: JSON.stringify({ ...values, attachment: attachment && { name: attachment.name, base64: emailBase64(attachment.bytes) } }) })
    .catch(() => { throw new Error('Quire could not confirm the relay response. Retry this prepared batch to recover its receipts.'); });
  if (response.status === 401) throw new Error('The mail relay rejected the access token.');
  if (response.status === 503) throw new Error('The mail relay is busy. Your prepared batch is available to try again.');
  if (!response.ok) throw new Error('The email relay could not return a delivery receipt. Check the relay before preparing a new batch.');
  const receipt: unknown = await response.json();
  if (!receipt || typeof receipt !== 'object' || !('state' in receipt) ||
      (receipt.state !== 'accepted' && receipt.state !== 'rejected' && receipt.state !== 'unknown')) {
    throw new Error('The email relay returned a receipt Quire could not read.');
  }
  return receipt.state;
}
