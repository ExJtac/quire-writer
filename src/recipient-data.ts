export type RecipientValue = string | { text: string; kind: 'number'; value: number } | { text: string; kind: 'date'; value: string };
export type Recipients = { source: 'csv' | 'workbook'; columns: string[]; rows: RecipientValue[][] };

export const invalidXmlText = /[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u;
export const maxRecipientColumns = 256;
export const maxRecipientRows = 10_000;

export function recipientText(value: RecipientValue): string {
  return typeof value === 'string' ? value : value.text;
}

export function validMergeColumn(name: string): boolean {
  return Boolean(name.trim()) && !/["\\\r\n\t]/.test(name) && !invalidXmlText.test(name);
}

export function validateRecipients(records: RecipientValue[][], source: Recipients['source']): Recipients {
  const label = source === 'csv' ? 'CSV' : 'worksheet';
  const [header, ...rows] = records;
  if (!header || !rows.length) throw new Error('Add a header row and at least one recipient to the ' + label + '.');
  if (header.length > maxRecipientColumns || rows.length > maxRecipientRows) {
    throw new Error('Use a ' + label + ' with up to 256 columns and 10,000 recipients.');
  }
  const columns = header.map((value) => recipientText(value).trim());
  if (columns.some((name) => !validMergeColumn(name))) throw new Error('Use nonempty column names without quotes, backslashes, tabs, or line breaks.');
  if (new Set(columns).size !== columns.length) throw new Error('Each ' + label + ' column needs a unique name.');
  if (rows.some((row) => row.some((value) => invalidXmlText.test(recipientText(value))))) {
    throw new Error('The ' + label + ' contains characters that Word documents cannot store.');
  }
  return { source, columns, rows };
}
