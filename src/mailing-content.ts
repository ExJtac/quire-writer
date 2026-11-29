import { escapeXml } from './docx';
import { mergeFieldAttributes, type MergeInsertion } from './mail-merge';
import { correspondenceInstruction, parseCorrespondence, renderCorrespondence } from './merge-correspondence';
import { matchMergeColumns, type MergeMapping } from './merge-mapping';
import { invalidXmlText, recipientText, type RecipientValue } from './recipient-data';

export type MailingContents = { kind: 'address'; includeCountry: boolean } | { kind: 'custom'; text: string };
type MailingPart = { kind: 'literal'; text: string } | Extract<MergeInsertion, { kind: 'field' }>;
const plainFieldOptions = { before: '', after: '', letterCase: '', picture: '' } as const;

export function mailingFieldToken(column: string): string {
  return /[{}]/.test(column) ? '{{"' + column + '"}}' : '{{' + column + '}}';
}

function customParts(source: string, columns: string[], item: 'label' | 'envelope'): MailingPart[] {
  if (invalidXmlText.test(source)) throw new Error('The ' + item + ' text contains characters that Word cannot store.');
  const parts: MailingPart[] = [];
  let cursor = 0;
  const literal = (text: string) => {
    if (text.includes('{{')) throw new Error('Close each ' + item + ' field with two braces.');
    if (text) parts.push({ kind: 'literal', text });
  };
  for (const match of source.matchAll(/\{\{(?:"([^"\r\n]+)"|([^{}\r\n]+))\}\}/g)) {
    literal(source.slice(cursor, match.index));
    const name = match[1] ?? match[2];
    if (!columns.includes(name)) throw new Error('The ' + item + ' uses a missing recipient column named “' + name + '”.');
    parts.push({ kind: 'field', name, options: plainFieldOptions });
    cursor = match.index + match[0].length;
  }
  literal(source.slice(cursor));
  if (!parts.some((part) => part.kind === 'field')) throw new Error('Insert at least one recipient column in the custom ' + item + '.');
  return parts;
}

export function wordFieldRun(part: MergeInsertion, properties: string): string {
  const { instruction, resolvedNumber } = mergeFieldAttributes(part);
  return `<w:fldSimple w:instr="${escapeXml(instruction)}"><w:r>${properties}<w:t>${escapeXml(resolvedNumber)}</w:t></w:r></w:fldSimple>`;
}

export function wordLiteralRun(text: string, properties: string): string {
  const content = text.split(/(\r\n|\r|\n|\t)/).filter(Boolean).map((segment) =>
    segment === '\t' ? '<w:tab/>' : /^[\r\n]/.test(segment) ? '<w:br/>' :
      `<w:t xml:space="preserve">${escapeXml(segment)}</w:t>`);
  return `<w:r>${properties}${content.join('')}</w:r>`;
}

export function prepareMailingContent(contents: MailingContents, columns: string[], matches: MergeMapping, item: 'label' | 'envelope') {
  const indices = new Map(columns.map((column, index) => [column, index]));
  const read = (row: RecipientValue[], column: string): string => recipientText(row[indices.get(column) ?? -1] ?? '');
  if (contents.kind === 'address') {
    const field = { kind: 'ADDRESSBLOCK', country: contents.includeCountry ? '1' : '0' } as const;
    const mapping = matchMergeColumns(columns, matches);
    const program = parseCorrespondence([correspondenceInstruction(field)], field.kind);
    return {
      words: (properties: string) => wordFieldRun(field, properties),
      value: (row: RecipientValue[]) => renderCorrespondence(program, (name) => read(row, mapping[name] ?? '')),
    };
  }
  const parts = customParts(contents.text, columns, item);
  return {
    words: (properties: string) => parts.map((part) => part.kind === 'literal'
      ? wordLiteralRun(part.text, properties) : wordFieldRun(part, properties)).join(''),
    value: (row: RecipientValue[]) => parts.map((part) => part.kind === 'literal' ? part.text : read(row, part.name)).join(''),
  };
}
