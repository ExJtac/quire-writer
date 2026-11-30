# Third-party components

- **SuperDoc 1.46.3**, AGPL-3.0, by Harbour Enterprises and the SuperDoc contributors. Quire restores the endnote export translator, copies the current section properties when inserting a section boundary, maps the page-break editing node to a native break, and routes Word merge fields through the existing field serializer. Quire also uses SuperDoc’s Agile password verifier and shares the iterated password hash across its verification keys. These changes apply during dependency installation. [Corresponding upstream source](https://github.com/superdoc/docx-editor/tree/v1.46.3)
- **JSZip**, MIT or GPL-3.0 or later, by Stuart Knightley and contributors. Quire uses the MIT terms. [Source and license](https://github.com/Stuk/jszip)
- **CSV Parse**, MIT, by the Node.js CSV project contributors. [Source and license](https://github.com/adaltas/node-csv/tree/master/packages/csv-parse)
- **Nodemailer**, MIT-0, by Nodemailer contributors. The optional email relay uses it for SMTP delivery. [Source and license](https://github.com/nodemailer/nodemailer)
- **bwip-js**, MIT, by Mark Warren and contributors, includes Barcode Writer in Pure PostScript by Terry Burton and an implementation of Sean Barrett’s stb_truetype. Quire uses it to render mail-merge barcode images locally. [Source](https://github.com/metafloor/bwip-js) · [License notices](public/assets/BWIP-JS-LICENSE.txt)
- **SheetJS Community Edition 0.20.3**, Apache-2.0, copyright SheetJS LLC. Quire uses it to read workbook cells in the local mail-merge worker. [Source](https://git.sheetjs.com/sheetjs/sheetjs) · [License](public/assets/SheetJS-LICENSE.txt)
- **Hocuspocus** and **Yjs**, MIT, power shared editing and room storage. [Hocuspocus source and license](https://github.com/ueberdosis/hocuspocus) · [Yjs source and license](https://github.com/yjs/yjs)
- **LibreOffice**, MPL-2.0, is an external optional dependency for legacy Word conversion. [Source and license](https://www.libreoffice.org/about-us/licenses/)
- **Lucide**, ISC, by the Lucide contributors, based on work by Cole Bemis. [Source and license](https://github.com/lucide-icons/lucide)
- **Manrope**, SIL Open Font License 1.1, by Mikhail Sharanda, distributed through Fontsource. [Font source and license](https://github.com/sharanda/manrope)
- **Electron**, MIT, by Electron contributors. Its runtime includes Chromium and Node.js. The packaged application includes Electron runtime notices and Chromium's license inventory. [Source and license](https://github.com/electron/electron)
- **REA**, used as an optional verification tool. REA runs outside the editor and is available under its own license. [Source and license](https://github.com/morluto/rea)

The npm lockfile records the remaining dependencies used to rebuild Quire. The application is distributed under AGPL-3.0-only.
