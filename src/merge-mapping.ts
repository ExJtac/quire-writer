import { escapeXml } from './docx';

// Word assigns these predefined fields by position in a complete ODSO map.
export const wordMergeFields = {
  Unique: ['Unique identifier', 'Unique', 'ID'],
  CourtesyTitle: ['Title', 'Salutation'],
  FirstName: ['First name', 'Given name', 'Forename'],
  MiddleName: ['Middle name'],
  LastName: ['Last name', 'Surname', 'Family name'],
  Suffix: ['Suffix'],
  Nickname: ['Nickname'],
  JobTitle: ['Job title', 'Position'],
  Company: ['Company', 'Organization', 'Organisation'],
  Address1: ['Address line 1', 'Street address', 'Street', 'Address'],
  Address2: ['Address line 2', 'Apartment', 'Suite'],
  City: ['City', 'Town', 'Locality'],
  State: ['State or province', 'Province', 'Region'],
  PostalCode: ['Postal code', 'ZIP code', 'ZIP', 'Postcode'],
  CountryorRegion: ['Country or region', 'Country'],
  BusinessPhone: ['Business phone', 'Work phone'],
  BusinessFax: ['Business fax', 'Work fax'],
  HomePhone: ['Home phone'],
  HomeFax: ['Home fax'],
  EmailAddress: ['Email address', 'Email', 'E-mail'],
  WebPage: ['Web page', 'Website'],
  SpouseCourtesyTitle: ['Partner title', 'Spouse/Partner Courtesy Title'],
  SpouseFirstName: ['Partner first name', 'Spouse/Partner First Name'],
  SpouseMiddleName: ['Partner middle name', 'Spouse/Partner Middle Name'],
  SpouseLastName: ['Partner last name', 'Spouse/Partner Last Name'],
  SpouseNickname: ['Partner nickname', 'Spouse/Partner Nickname'],
  RubyFirstName: ['Phonetic first name'],
  RubyLastName: ['Phonetic last name'],
  Address3: ['Address line 3'],
  Department: ['Department'],
} as const;

export type WordMergeField = keyof typeof wordMergeFields;
export type MergeMapping = Partial<Record<WordMergeField, string>>;

const fields = Object.keys(wordMergeFields) as WordMergeField[];
const normalized = (value: string) => value.normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}]/gu, '');
const names = new Map(fields.flatMap((field) => [field, ...wordMergeFields[field]].map((name) => [normalized(name), field] as const)));

export function wordMergeField(name: string): WordMergeField | undefined {
  return names.get(normalized(name));
}

export function matchMergeColumns(source: string[], saved?: MergeMapping): MergeMapping {
  const known = new Map<string, string | undefined>();
  const exact = new Set(source);
  for (const name of source) {
    const key = normalized(name);
    known.set(key, known.has(key) ? undefined : name);
  }
  const mapping: MergeMapping = {};
  for (const field of fields) {
    const prior = saved?.[field];
    mapping[field] = prior !== undefined && (prior === '' || exact.has(prior))
      ? prior : [field, ...wordMergeFields[field]].map((name) => known.get(normalized(name))).find(Boolean);
  }
  return mapping;
}

export function readMergeMapping(mailMerge: Element): MergeMapping {
  const ns = mailMerge.namespaceURI;
  const odso = [...mailMerge.children].find((element) => element.namespaceURI === ns && element.localName === 'odso');
  const entries = [...odso?.children ?? []].filter((element) => element.namespaceURI === ns && element.localName === 'fieldMapData');
  const mapping: MergeMapping = {};
  entries.forEach((entry, index) => {
    const value = (name: string) => [...entry.children].find((child) => child.namespaceURI === ns && child.localName === name)
      ?.getAttributeNS(ns, 'val') ?? '';
    const field = entries.length === fields.length ? fields[index] : wordMergeField(value('mappedName'));
    const name = value('name');
    if (field && name && value('type') !== 'null') mapping[field] = name;
  });
  return mapping;
}
export function wordMergeMappings(columns: string[], matched: MergeMapping): string {
  if (!columns.length) return '';
  const mapping = matchMergeColumns(columns, matched);
  // Word reads these entries by position, including unmapped slots.
  return '<w:odso>' + fields.map((field) => {
    const name = mapping[field] ?? '';
    const column = columns.indexOf(name);
    const type = column < 0 ? 'null' : 'dbColumn';
    return `<w:fieldMapData><w:type w:val="${type}"/>${column < 0 ? '' : `<w:name w:val="${escapeXml(name)}"/>`}` +
      `<w:mappedName w:val="${escapeXml(wordMergeFields[field][0])}"/><w:column w:val="${Math.max(0, column)}"/></w:fieldMapData>`;
  }).join('') + '</w:odso>';
}
