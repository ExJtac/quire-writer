import JSZip from 'jszip';

const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const relations = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelations = 'http://schemas.openxmlformats.org/package/2006/relationships';
const spreadsheetType = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

export const excelMime = `${spreadsheetType}.sheet`;

export async function recipientWorkbookFixture(): Promise<Buffer> {
  const book = new JSZip();
  const worksheet = (rows: string) => `<worksheet xmlns="${spreadsheet}"><sheetData>${rows}</sheetData></worksheet>`;
  const text = (address: string, value: string) => `<c r="${address}" t="inlineStr"><is><t>${value}</t></is></c>`;
  const number = (address: string, value: number, style = 0) => `<c r="${address}" s="${style}"><v>${value}</v></c>`;
  const row = (index: number, cells: string[]) => `<row r="${index}">${cells.join('')}</row>`;
  book.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="${spreadsheetType}.sheet.main+xml"/>
    <Override PartName="/xl/styles.xml" ContentType="${spreadsheetType}.styles+xml"/>
    ${[1, 2, 3].map((n) => `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="${spreadsheetType}.worksheet+xml"/>`).join('')}
  </Types>`);
  book.file('_rels/.rels', `<Relationships xmlns="${packageRelations}">
    <Relationship Id="rId1" Type="${relations}/officeDocument" Target="xl/workbook.xml"/>
  </Relationships>`);
  book.file('xl/workbook.xml', `<workbook xmlns="${spreadsheet}" xmlns:r="${relations}">
    <workbookPr date1904="1"/>
    <sheets><sheet name="Instructions" sheetId="1" r:id="rId1"/>
      <sheet name="Invitees" sheetId="2" r:id="rId2"/>
      <sheet name="Archive" sheetId="3" state="hidden" r:id="rId3"/></sheets>
    <definedNames><definedName name="InviteList">'Invitees'!$A$2:$G$6</definedName>
      <definedName name="_xlnm.Print_Area" localSheetId="1">'Invitees'!$A$1:$G$7</definedName></definedNames>
  </workbook>`);
  book.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${packageRelations}">
    ${[1, 2, 3].map((n) => `<Relationship Id="rId${n}" Type="${relations}/worksheet" Target="worksheets/sheet${n}.xml"/>`).join('')}
    <Relationship Id="rId4" Type="${relations}/styles" Target="styles.xml"/>
  </Relationships>`);
  book.file('xl/styles.xml', `<styleSheet xmlns="${spreadsheet}">
    <numFmts count="3"><numFmt numFmtId="164" formatCode="00000"/>
      <numFmt numFmtId="165" formatCode="yyyy-mm-dd"/><numFmt numFmtId="166" formatCode="$#,##0.00"/></numFmts>
    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
    <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
    <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
    <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="5">${[0, 164, 165, 166, 9].map((id) =>
      `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('')}</cellXfs>
    <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  </styleSheet>`);
  book.file('xl/worksheets/sheet1.xml', worksheet(row(1, [text('A1', 'Select the Invitees sheet')])));
  book.file('xl/worksheets/sheet3.xml', worksheet(row(1, [text('A1', 'Name')]) + row(2, [text('A2', 'Archived recipient')])));
  const date = (month: number, day: number) => (Date.UTC(2026, month - 1, day) - Date.UTC(1904, 0, 1)) / 86_400_000;
  const guest = (index: number, name: string, postal: number, day: number, fee: number, rate: number, region: string) => row(index, [
    text(`A${index}`, name), number(`B${index}`, postal, 1), number(`C${index}`, date(2, day), 2),
    number(`D${index}`, fee, 3), number(`E${index}`, rate, 4), text(`F${index}`, region),
    `<c r="G${index}"><f>${index}+1</f><v>${index + 1}</v></c>`,
  ]);
  book.file('xl/worksheets/sheet2.xml', worksheet([
    row(1, [text('A1', 'Spring invitation recipients')]),
    row(2, ['Name', 'Postal code', 'Due', 'Fee', 'Rate', 'Region', 'Score'].map((name, i) => text(String.fromCharCode(65 + i) + '2', name))),
    guest(3, 'Ada', 4875, 27, 1234.50, 0.5, 'North'),
    guest(5, 'Lin', 2134, 22, 210.75, 0.25, 'North'),
    guest(6, 'Zoe', 1512, 2, 99, 0.2, 'South'),
    row(7, [text('A7', 'Draft'), '<c r="G7"><f>2+2</f></c>']),
  ].join('')));
  return book.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
