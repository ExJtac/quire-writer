import { fieldKeyword, quoteFieldText, type RawInstruction } from './merge-condition';
import { matchMergeColumns, type MergeMapping, type WordMergeField } from './merge-mapping';
import { invalidXmlText, type Recipients } from './recipient-data';

// Word accepts both the long and short placeholder names in field formats.
const correspondenceColumns = {
  _TITLE0_: ['CourtesyTitle', 't0'],
  _FIRST0_: ['FirstName', 'f0'],
  _MIDDLE0_: ['MiddleName', 'm0'],
  _LAST0_: ['LastName', 'l0'],
  _SUFFIX0_: ['Suffix', 's0'],
  _NICK0_: ['Nickname', 'n0'],
  _TITLE1_: ['SpouseCourtesyTitle', 't1'],
  _FIRST1_: ['SpouseFirstName', 'f1'],
  _MIDDLE1_: ['SpouseMiddleName', 'm1'],
  _LAST1_: ['SpouseLastName', 'l1'],
  _SUFFIX1_: ['SpouseNickname', 's1'],
  _NICK1_: [undefined, 'n1'],
  _COMPANY_: ['Company', 'c'],
  _STREET1_: ['Address1', 'r'],
  _STREET2_: ['Address2', 'e'],
  _CITY_: ['City', 'i'],
  _STATE_: ['State', 'a'],
  _POSTAL_: ['PostalCode', 'z'],
  _COUNTRY_: ['CountryorRegion', 'd'],
} as const satisfies Record<string, readonly [WordMergeField | undefined, string]>;

type CorrespondenceColumn = keyof typeof correspondenceColumns;
export type CorrespondenceKind = 'ADDRESSBLOCK' | 'GREETINGLINE';
export type CorrespondenceInsertion = { kind: 'ADDRESSBLOCK'; country: '0' | '1' } | {
  kind: 'GREETINGLINE'; name: 'first' | 'full' | 'formal'; before: string; after: string; alternate: string;
};
type FormatToken = { column: CorrespondenceColumn; before: string; after: string } | string;
export type CorrespondenceField = {
  kind: CorrespondenceKind;
  lines: FormatToken[][];
  alternate: string;
  country: string;
  exclude: string;
  destination: boolean;
};

const defaultName = '<<_FIRST0_>><<_LAST0_>>';
const defaultAddress = '<<_TITLE0_>>' + defaultName + '<<_SUFFIX0_>><<_COMPANY_>><<_STREET1_>><<_STREET2_>>' +
  '<<_CITY_>><<,_STATE_>><<_POSTAL_>><<_COUNTRY_>>';
const columns = Object.keys(correspondenceColumns) as CorrespondenceColumn[];
const aliases = new Map<string, CorrespondenceColumn>(columns.map((column) => [correspondenceColumns[column][1], column]));
const greetingColumns = new Set<CorrespondenceColumn>(['_TITLE0_', '_NICK0_', '_FIRST0_', '_LAST0_', '_SUFFIX0_', '_TITLE1_', '_FIRST1_']);
const greetingFormats = new Set([
  '_TITLE0_ _LAST0_', '_TITLE0_ and _TITLE1_ _LAST0_', '_TITLE0_ _FIRST0_ _LAST0_ _SUFFIX0_',
  '_TITLE0_ _NICK0_ _LAST0_ _SUFFIX0_', '_FIRST0_ _LAST0_ _SUFFIX0_', '_NICK0_ _LAST0_ _SUFFIX0_',
  '_FIRST0_ and _FIRST1_ _LAST0_', '_NICK0_ and _FIRST1_ _LAST0_', '_FIRST0_', '_NICK0_',
  '_FIRST0_ and _FIRST1_', '_NICK0_ and _FIRST1_', 'Mr. and Mrs. _LAST0_',
]);
const switches = /^\s*\\([a-z*])(?:\s+(?!\\)(?:"((?:[^"\\]|\\["\\])*)"|([^\s"\\]+)))?(?=\s|$|\\)/i;

export function correspondenceInstruction(insertion: CorrespondenceInsertion): string {
  if (insertion.kind === 'ADDRESSBLOCK') return `ADDRESSBLOCK \\f ${quoteFieldText(defaultAddress)} \\c ${insertion.country}`;
  const name = insertion.name === 'first' ? '<<_FIRST0_>>' : insertion.name === 'formal' ? '<<_TITLE0_>><<_LAST0_>>' : defaultName + '<<_SUFFIX0_>>';
  const { before, after, alternate } = insertion;
  if (/[<>\r\n\t«»]/.test(before + after) || invalidXmlText.test(before + after + alternate)) {
    throw new Error('Use single-line greeting text without field brackets.');
  }
  const format = (before ? `<<_BEFORE_ ${before}>>` : '') + name + (after ? `<<_AFTER_ ${after}>>` : '');
  return `GREETINGLINE \\f ${quoteFieldText(format)} \\e ${quoteFieldText(alternate)}`;
}

function parseFormat(source: string, kind: CorrespondenceKind): FormatToken[][] {
  const invalid = () => new Error(`The ${kind} format contains an unsupported placeholder.`);
  const format = source.replace(/[«»]/g, (character) => character === '«' ? '<<' : '>>');
  return format.split(/\r\n|[\n\r]/).map((line) => {
    const tokens: FormatToken[] = [];
    for (const part of line.split(/(<<[^<>]*>>|\/(?:[tnfmls][01]|[ceriazdgx])(?![\p{L}\p{N}]))/iu).filter(Boolean)) {
      if (part === '/g' || part === '/x') continue;
      if (!part.startsWith('<<') && !aliases.has(part.slice(1).toLowerCase())) {
        if (/[<>]/.test(part)) throw invalid();
        if (part.trim()) tokens.push(part);
        continue;
      }
      const inner = part.startsWith('<<') ? part.slice(2, -2).trimStart() : part;
      const literal = /^_(?:BEFORE|AFTER)_\s/i.exec(inner);
      if (literal) {
        tokens.push(inner.slice(literal[0].length));
        continue;
      }
      const match = /(_[a-z]+\d?_|\/[a-z][01]?)/i.exec(inner);
      const keyword = match?.[0].toUpperCase();
      const column = keyword && Object.hasOwn(correspondenceColumns, keyword) ? keyword as CorrespondenceColumn
        : keyword && aliases.get(keyword.slice(1).toLowerCase());
      if (!match || !column || (kind === 'GREETINGLINE' && !greetingColumns.has(column))) throw invalid();
      tokens.push({ column, before: inner.slice(0, match.index), after: inner.slice(match.index + match[0].length).trimEnd() });
    }
    return tokens;
  });
}

export function parseCorrespondence(raw: RawInstruction, kind: CorrespondenceKind): CorrespondenceField {
  const invalid = () => new Error(`The template contains an unsupported ${kind} instruction.`);
  if (raw.some((fragment) => typeof fragment !== 'string')) throw invalid();
  let rest = raw.join('').trimStart().slice(fieldKeyword(raw).length);
  const values = new Map<string, string>();
  while (rest.trim()) {
    const match = switches.exec(rest);
    if (!match) throw invalid();
    const key = match[1].toLowerCase();
    const value = match[2]?.replace(/\\(["\\])/g, '$1') ?? match[3];
    if (key === '*' ? value?.toUpperCase() !== 'MERGEFORMAT'
      : key === 'd' ? kind !== 'ADDRESSBLOCK' || value !== undefined
        : value === undefined || !('fel'.includes(key) || (kind === 'ADDRESSBLOCK' && key === 'c'))) throw invalid();
    values.set(key, value ?? '');
    rest = rest.slice(match[0].length);
  }
  const country = values.get('c') ?? '1';
  if (!['0', '1', '2'].includes(country) || (values.has('l') && !/^\d{1,5}$/.test(values.get('l')!))) throw invalid();
  const fallback = kind === 'GREETINGLINE' ? '<<_BEFORE_ Dear >><<_FIRST0_>><<_AFTER_ ,>>' : defaultAddress;
  return { kind, lines: parseFormat(values.get('f') ?? fallback, kind), alternate: values.get('e') ?? '',
    country, exclude: values.get('e') ?? '', destination: values.has('d') };
}

const regions = {
  US: ['United States', 'United States of America', 'USA'], CA: ['Canada'], GB: ['United Kingdom', 'Great Britain', 'UK'],
  IE: ['Ireland'], AU: ['Australia'], NZ: ['New Zealand'], FR: ['France'], DE: ['Germany', 'Deutschland'],
  AT: ['Austria', 'Österreich'], CH: ['Switzerland', 'Schweiz', 'Suisse'],
};
const regionName = (value: string) => value.normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}]/gu, '');
const regionCodes = new Map(Object.entries(regions).flatMap(([code, names]) => [code, ...names].map((name) => [regionName(name), code])));
const streetColumns = ['_COMPANY_', '_STREET1_', '_STREET2_', '_COUNTRY_'];
const localityColumns = ['_CITY_', '_STATE_', '_POSTAL_'];

export function renderCorrespondence(field: CorrespondenceField, valueFor: (field: WordMergeField) => string): string {
  const lookup = (column: CorrespondenceColumn) => {
    const fieldName = correspondenceColumns[column][0];
    return fieldName ? valueFor(fieldName) : '';
  };
  const country = lookup('_COUNTRY_').trim();
  const region = (value: string) => {
    const key = regionName(value);
    return regionCodes.get(key) ?? key;
  };
  const omitCountry = field.country === '0' || (field.country === '2' && region(country) === region(field.exclude));
  const read = (column: CorrespondenceColumn) => column === '_COUNTRY_' && omitCountry ? '' : lookup(column).trim();
  const renderLine = (line: FormatToken[]) => {
    let result = '';
    for (const token of line) {
      if (typeof token === 'string') { result += token; continue; }
      const value = read(token.column);
      if (!value) continue;
      const before = result.trimEnd() ? token.before : token.before.replace(/^\s*[,;]\s*/, '');
      if (result && !/\s$/.test(result) && !/^\s*[,.:;!?]/.test(before)) result += ' ';
      const prefix = before.trimEnd();
      result += prefix + (prefix && /[,\s]$/.test(before) ? ' ' : '') + value + token.after;
    }
    return result.trim();
  };
  if (field.kind === 'GREETINGLINE') {
    const tokens = field.lines.flat();
    const names = tokens.filter((token) => typeof token !== 'string');
    const pattern = names.map(({ column, before, after }) => [before.trim(), column, after.trim()].filter(Boolean).join(' ')).join(' ');
    return !greetingFormats.has(pattern) || names.some((name) => !read(name.column)) ? field.alternate : renderLine(tokens);
  }
  const code = region(country);
  if (field.destination && country && !Object.hasOwn(regions, code)) {
    throw new Error('Destination address formatting is unavailable for “' + country + '”. Use an explicit address layout.');
  }
  // A compact Word address format supplies components in order. Split the
  // standard street and company components into separate postal lines.
  if (field.lines.length > 1) return field.lines.map(renderLine).filter(Boolean).join('\n');
  const lines: FormatToken[][] = [];
  let current: FormatToken[] = [];
  for (const token of field.lines[0]) {
    if (typeof token !== 'string' && streetColumns.includes(token.column)) {
      if (current.length) lines.push(current);
      lines.push([token]);
      current = [];
    } else current.push(token);
  }
  if (current.length) lines.push(current);
  return lines.flatMap((line) => {
    if (!field.destination || !line.every((token) => typeof token !== 'string' && localityColumns.includes(token.column))) {
      return renderLine(line);
    }
    const value = (column: CorrespondenceColumn) => line.some((token) => typeof token !== 'string' && token.column === column) ? read(column) : '';
    const city = value('_CITY_');
    const state = value('_STATE_');
    const postal = value('_POSTAL_');
    if (['FR', 'DE', 'AT', 'CH'].includes(code)) return [[postal, city].filter(Boolean).join(' '), state];
    if (['GB', 'IE'].includes(code)) return [city, state, postal];
    if (['AU', 'NZ'].includes(code)) return [[city, state, postal].filter(Boolean).join(' ')];
    return [[city, [state, postal].filter(Boolean).join(' ')].filter(Boolean).join(', ')];
  }).filter(Boolean).join('\n');
}

export function previewCorrespondence(insertion: CorrespondenceInsertion, data: Recipients, row: number, matched: MergeMapping): string {
  const values = data.rows[row];
  if (!values) return '';
  const mapping = matchMergeColumns(data.columns, matched);
  return renderCorrespondence(parseCorrespondence([correspondenceInstruction(insertion)], insertion.kind), (column) => {
    const index = data.columns.indexOf(mapping[column] ?? '');
    const value = values[index];
    return typeof value === 'string' ? value : value?.text ?? '';
  });
}
