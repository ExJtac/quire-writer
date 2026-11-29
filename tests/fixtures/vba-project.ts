import JSZip from 'jszip';
import { CFB } from 'xlsx';

const relationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
const officeRelationship = 'http://schemas.microsoft.com/office/';
const procedure = 'Attribute VB_Name = "Greeting"\r\nOption Explicit\r\nPublic Function GreetingText() As String\r\n    GreetingText = "Welcome, Zoë"\r\nEnd Function\r\n';
const documentModule = 'Attribute VB_Name = "ThisDocument"\r\nOption Explicit\r\n\'Document module.\r\n';

const short = (value: number) => { const result = Buffer.alloc(2); result.writeUInt16LE(value); return result; };
const number = (value: number) => { const result = Buffer.alloc(4); result.writeUInt32LE(value); return result; };
const record = (id: number, data = Buffer.alloc(0)) => Buffer.concat([short(id), number(data.length), data]);
const code = (text: string) => Buffer.from(text, 'latin1');
const utf16 = (text: string) => Buffer.from(text, 'utf16le');

function literalContainer(data: Buffer, extraFlag = false): Buffer {
  const tokens: Buffer[] = [];
  for (let cursor = 0; cursor < data.length; cursor += 8) tokens.push(Buffer.from([0]), data.subarray(cursor, cursor + 8));
  if (extraFlag) {
    if (data.length % 8 !== 0) throw new Error('The extra VBA flag needs a complete preceding token sequence.');
    tokens.push(Buffer.from([0]));
  }
  const chunk = Buffer.concat(tokens);
  if (chunk.length > 4096) throw new Error('The fixture needs a smaller literal stream.');
  return Buffer.concat([Buffer.from([1]), short(0xb000 | (chunk.length - 1)), chunk]);
}

function moduleRecord(name: string, kind: number, offset: number, readOnly = false) {
  return Buffer.concat([
    record(0x19, code(name)), record(0x47, utf16(name)), record(0x1a, code(name)), record(0x32, utf16(name)),
    record(0x1c), record(0x48), record(0x31, number(offset)), record(0x1e, number(0)), record(0x2c, short(0xffff)),
    record(kind), ...(readOnly ? [record(0x25)] : []), record(0x2b),
  ]);
}

export function vbaProjectFixture(protectedProject = false): Buffer {
  const blob = CFB.utils.cfb_new();
  const prefix = Buffer.from([0xef, 0xbb, 0x13, 0x04]);
  const directory = Buffer.concat([
    record(0x01, number(3)), record(0x02, number(0x409)), record(0x14, number(0x409)), record(0x03, short(1252)),
    record(0x04, code('QuireSample')), record(0x05), record(0x40), record(0x06), record(0x3d),
    record(0x07, number(0)), record(0x08, number(0)), record(0x09, number(1)), short(0),
    record(0x0f, short(2)), record(0x13, short(0xffff)),
    moduleRecord('Greeting', 0x21, prefix.length), moduleRecord('ThisDocument', 0x22, prefix.length, true), record(0x10),
  ]);
  const flags = protectedProject
    ? ['CMG="0705D8E3D8EDDBF1DBF1DFF5DFF5"', 'GC="1517CAF1D6F9D7F9D7F9"']
    : ['CMG="0705D8E3D8EDDBF1DBF1DBF1DBF1"', 'GC="1517CAF1D6F9D7F9D706"'];
  CFB.utils.cfb_add(blob, 'PROJECT', code([
    'ID="{00000000-0000-0000-0000-000000000001}"', 'Document=ThisDocument/&H00000000', 'Module=Greeting',
    'Name="QuireSample"', 'HelpContextID="0"', flags[0], 'DPB="0E0CD1ECDFF4E7F5E7F5E7"', flags[1],
    '', '[Host Extender Info]', '', '[Workspace]', '',
  ].join('\r\n')));
  CFB.utils.cfb_add(blob, 'VBA/dir', literalContainer(directory));
  CFB.utils.cfb_add(blob, 'VBA/_VBA_PROJECT', Buffer.from('cc619000000100cace01', 'hex'));
  CFB.utils.cfb_add(blob, 'VBA/__SRP_0', Buffer.from([3, 1, 4]));
  CFB.utils.cfb_add(blob, 'VBA/Greeting', Buffer.concat([prefix, literalContainer(code(procedure))]));
  CFB.utils.cfb_add(blob, 'VBA/ThisDocument', Buffer.concat([prefix, literalContainer(code(documentModule), true)]));
  CFB.utils.cfb_add(blob, 'FormData/after', Buffer.from('opaque stream'));
  CFB.utils.cfb_add(blob, 'FormData/BRAVO', Buffer.from('another opaque stream'));
  return CFB.write(blob, { type: 'buffer' }) as Buffer;
}

export const macroDocumentMime = 'application/vnd.ms-word.document.macroEnabled.12';

export async function signedVbaFixture(doc: JSZip, protectedProject = false) {
  const path = 'word/macro files/Project.bin';
  const relationships = 'word/macro files/_rels/Project.bin.rels';
  const parts = [
    { name: 'Supplement.xml', contentType: 'application/vnd.ms-word.vbaData+xml', type: '2006/relationships/wordVbaData',
      bytes: Buffer.from('<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>') },
    { name: 'Legacy.bin', contentType: 'application/vnd.ms-office.vbaProjectSignature', type: '2006/relationships/vbaProjectSignature',
      bytes: Buffer.from('Opaque legacy signature fixture') },
    { name: 'Agile.bin', contentType: 'application/vnd.ms-office.vbaProjectSignatureAgile', type: '2014/relationships/vbaProjectSignatureAgile',
      bytes: Buffer.from('Opaque agile signature fixture') },
    { name: 'V3.bin', contentType: 'application/vnd.ms-office.vbaProjectSignatureV3', type: '2020/07/relationships/vbaProjectSignatureV3',
      bytes: Buffer.from('Opaque v3 signature fixture') },
  ];
  const linked = new Map(parts.map(({ name, bytes }) => ['word/macro files/' + name, bytes]));
  const project = vbaProjectFixture(protectedProject);
  const projectRels = Buffer.from(`<Relationships xmlns="${relationshipNamespace}">
    ${parts.map(({ name, type }, index) => `<Relationship Id="rId${index + 1}" Type="${officeRelationship}${type}" Target="${name}"/>`).join('\n')}
</Relationships>`);
  for (const [key, bytes] of linked) doc.file(key, bytes);
  doc.file(path, project);
  doc.file(relationships, projectRels);
  const manifest = await doc.file('[Content_Types].xml')!.async('string');
  doc.file('[Content_Types].xml', manifest.replace('application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    'application/vnd.ms-word.document.macroEnabled.main+xml').replace('</Types>', [
    '<Override PartName="/word/macro%20files/Project.bin" ContentType="application/vnd.ms-office.vbaProject"/>',
    ...parts.map(({ name, contentType }) => `<Override PartName="/word/macro%20files/${name}" ContentType="${contentType}"/>`),
    '</Types>',
  ].join('')));
  const mainRels = await doc.file('word/_rels/document.xml.rels')!.async('string');
  doc.file('word/_rels/document.xml.rels', mainRels.replace('</Relationships>',
    `<Relationship Id="rIdVbaTest" Type="${officeRelationship}2006/relationships/vbaProject" Target="macro%20files/Project.bin"/></Relationships>`));
  return { path, relationships, project, projectRels, linked, procedure };
}
