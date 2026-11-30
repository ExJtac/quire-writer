# Quire Writer

Quire Writer is an open-source word processor for Word files. The browser and desktop applications share an editor and can work with local drafts offline. Browser drafts are stored in IndexedDB for the site that opened them.

Download free desktop builds for Windows, macOS, and Linux from [GitHub Releases](https://github.com/ExJtac/quire-writer/releases).

## Run from source

Use the Node version in `.nvmrc`.

```sh
npm ci
npm run dev
```

Open the development URL printed by Vite. For a production browser build, use `npm run build` and serve the contents of `dist/` on a static server. Use `npm run preview` to check the production build locally.

```sh
npm run desktop:install
npm run desktop
npm run package
```

Package on the operating system you intend to distribute to. The build produces a macOS DMG and ZIP, a Windows NSIS installer, or a Linux AppImage. Development installers are unsigned for distribution purposes.

On Debian 13 ARM64, the AppImage runtime needs `libz.so`, which is provided by [`zlib1g-dev`](https://packages.debian.org/trixie/arm64/zlib1g-dev/filelist).

## Document workflow

Open a Word file from the File menu. Quire keeps the imported file as a local draft and leaves the source file on disk untouched. Rename the draft in the title field. Save DOCX creates a copy through your browser’s download flow or the desktop save dialog.

Quire opens Strict OOXML documents and templates (`.docx` and `.dotx`) as editable drafts. It converts supported markup and measurements on import, then exports a standard Transitional Word copy. [Microsoft Open XML format documentation](https://learn.microsoft.com/en-us/office/open-xml/about-the-open-xml-sdk)

For a modern Word file that uses Office Agile Encryption, enter its password to open an editable local draft. Choose **File → Save password-protected DOCX** to export the document and its attachments as an encrypted DOCX. Quire uses AES-256 and verifies the encrypted package when reopening it. Quire keeps the editable draft unencrypted on this device. Ordinary **Save DOCX** exports an unencrypted copy. [Microsoft Office encryption specification](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/)

Choose **File → Templates** to browse editable layouts for planning, reporting, writing, operations, and education. Search by name, topic, or section heading. Start a grant proposal, documentary storyboard, workshop guide, or another document as a fresh local draft. Template headings, tables, and styles carry into DOCX exports.

Choose **File → Add to My templates** to keep a reusable copy of the current document, including its Quire attachments, on this device. Choose **My templates** in the gallery to find your copies. Each use starts an independent draft. Use **Save Word template (.dotx)** to export a reusable file for Word and **Open Word file** to open an existing DOTX as a draft.

Quire Writer desktop imports and saves Word 97–2003 documents (`.doc`) and templates (`.dot`) through an installed copy of LibreOffice. Opening a template starts an independent editable draft. Use **File → Save Word 97–2003 template (.dot)** to save a reusable template for older Word versions. A nonstandard installation can set `QUIRE_LIBREOFFICE_EXE` to the absolute executable path. Conversion runs in a temporary profile with macros disabled. Legacy conversion can change formatting and omit embedded macros.

Open a `.docm` or `.dotm` to edit its document text. **File → Inspect VBA project** lists the modules of a visible project and can export a module as UTF-8 text. In Editing mode, select a writable module and choose **Edit source** to change its VBA source in the local draft. Keep its `Attribute` lines unchanged and use characters supported by the project's original encoding. A source change removes existing signatures and discards the project's compiled caches so Word can rebuild them. Protected projects stay hidden and can be saved with the document.

In an ordinary document, choose **File → Create VBA project**, then **Add standard module**. Give the module a unique name and add its source. The same command adds a module to a visible, writable project. Quire writes the module metadata and saves the project with the local draft. Export the project in a DOCM document or DOTM template. Adding a module removes stored signatures and compiled caches. [Microsoft VBA file format](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/d88cb9d8-a475-423d-b370-cc0caaf78628)

Select a standard module and choose **Compile module** to check its saved source. Choose a public parameterless `Sub`, select **Preview run**, and review its text changes and `Debug.Print` output. **Apply macro changes** updates the document in one undoable edit. Quire runs a subset of VBA for document text, including scalar variables, arithmetic and comparisons, block `If`, `For … Next`, `Do … Loop`, `While … Wend`, and calls to parameterless procedures in the module. Supported Word methods are `Selection.TypeText`, `Selection.TypeParagraph`, `ActiveDocument.Content.InsertAfter`, and `ActiveDocument.Content.InsertParagraphAfter`. Selection edits work within one ordinary body paragraph. Quire runs procedures on request with access limited to the preview and the current document's text. [VBA language specification](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/d5418146-0bd2-45eb-9c7a-fd9502722c74)

The macro-enabled DOCM and DOTM save options retain the VBA project and its supplemental data. They also retain supported signature parts when the source is unchanged. Use Word for the full VBA runtime and to check signature validity. DOCX, DOTX, and copies added to My templates contain no VBA.

Use the formatting toolbar for text styling, links, images, lists, and tables. The Document menu adds headings, page and section breaks, comments, footnotes, endnotes, and display controls. **Page layout** can set paper dimensions, orientation, margins, gutters, equal columns, section break types, and numbering by section. Add text to default, first-page, or even-page headers and footers. Double-click a visible header or footer to edit it and insert page-number or total-page fields from the Document menu. Use the sidebar to jump to headings or reopen a draft. Press Ctrl+F or Command+F while editing to find and replace text. Suggesting tracks edits and Viewing makes the document read-only.

A local draft belongs to the browser profile or desktop application on that device. Keep exported DOCX copies for personal backups or to move files between devices. Choose **File → Save a version** to keep a snapshot. Version history opens a previous snapshot as a new draft. If two browser tabs edit the same draft, the second save reports a conflict. Use **File → Duplicate local draft** to retain that tab’s edits as another draft.

Use **Document → Attachments** to choose video, audio, images, or other files from your device, or drop files into the attachment panel. Supported media plays in the panel using the browser or desktop runtime’s codecs. Every attachment can be downloaded in its original format. Quire keeps attachments in local drafts, saved versions, personal templates, and exported DOCX, DOCM, DOTX, and DOTM files for reopening in Quire. Each document can hold 32 files, up to 64 MB per file and 128 MB total.

Place the cursor in the document body in Editing mode, then open **Document → Attachments**, select a video or audio attachment and choose **Insert media link**. Click the link to open a player beside it, including while reading a shared document. A saved Word file carries the hyperlink and original media bytes. Reopen it in Quire Writer to play the attachment from the link.

**Document → Mail merge** loads UTF-8 CSV and Excel workbooks (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`). For Excel, choose a worksheet, select a named range, or enter a range such as `A2:F200`. Use the first data row for unique column names. Quire reads displayed Excel values, including leading zeros and currency, and uses saved results for formulas. Recalculate and save the workbook if a formula has no saved result. Recipient data stays on the device in memory for the current draft.

Position the cursor, choose a column, and insert a Word merge field. **Field options** can add text around nonempty values and apply capitalization, number, currency, or date formats. For a CSV, use ungrouped numbers and YYYY-MM-DD dates with these options. **Filter and sort recipients** controls preview and export order. Export a single personalized DOCX or a ZIP of personalized DOCX files. The recipient source can contain up to 10,000 records and 256 columns. Choose an Excel workbook up to 16 MB with up to 64 MB of expanded contents. A batch supports up to 500 output documents and 200 MB of output.

In the same dialog, open **Conditional text** to create a Word `IF` field. Choose a recipient column and a comparison, enter the two possible results, and check the selected recipient’s preview. Quire also merges imported `IF` fields that use supported nested merge fields in comparisons and text results. Equality comparisons accept `*` and `?` wildcards. [Word IF field syntax](https://support.microsoft.com/en-us/word/field-codes-if-field)

Open **Directory merge** to repeat a document body into one DOCX for a catalog, roster, or directory. Leave the range blank for all filtered and sorted recipients, or enter the first and last recipient numbers. A single body table can collect every entry as rows below its heading, and running headers and footers use the first included recipient. Use a single section and keep notes and comments outside the repeating body. **Save directory template** creates a reusable Word DOTX with native catalog settings. [Word directory merge](https://support.microsoft.com/en-us/word/create-a-directory-of-names-addresses-and-other-information)

Open **Barcodes** to insert a native `MERGEBARCODE` field for a recipient column. Choose QR Code, Code 128, Code 39, UPC-A, UPC-E, EAN-8, EAN-13, JAN-8, JAN-13, ITF-14, CASE, NW-7, or Japan Post. A merged DOCX contains a Word `DISPLAYBARCODE` field and an embedded barcode image. Keep identifiers such as tickets and stock codes in text columns to preserve leading zeros. Imported templates can use `\x` to repair a supplied check digit for UPC, EAN, JAN, and ITF-14. [Word barcode fields](https://support.microsoft.com/en-us/word/field-codes-mergebarcode)

### Email delivery

Open **Email merge** to choose the address column and subject. Use `{{Column name}}` in the subject and ordinary Word merge fields in the body. Prepare the filtered batch, then review each message before selecting **Send prepared emails**. Choose plain text or HTML with a plain-text alternative, with an optional personalized DOCX attachment up to 12 MB. HTML includes paragraphs, tables, direct text emphasis, and line breaks. The DOCX carries the document's full layout.

Run `npm run email-relay` from the source checkout with `QUIRE_SMTP_HOST` and `QUIRE_SMTP_FROM` set for your SMTP provider. Set `QUIRE_SMTP_PORT` if the provider uses a port other than 587. Set `QUIRE_SMTP_USER` and `QUIRE_SMTP_PASSWORD` when SMTP requires authentication. Generate a private token with `openssl rand -hex 32` and supply it through `QUIRE_MAIL_TOKEN`. In Quire, enter `http://127.0.0.1:12346/send` and the same token. The relay binds to loopback and requires TLS for remote SMTP. Set `QUIRE_MAIL_ORIGINS` to the comma-separated Quire origins if you serve the browser app at a custom address. An HTTPS reverse proxy can expose the relay to an authorized client.

The relay keeps per-message receipts in `~/.quire-writer/mail-receipts` or `QUIRE_MAIL_RECEIPTS`. Retry the same prepared batch after a connection interruption to recover receipts without resending accepted messages. Resolve unconfirmed receipts with your SMTP provider before creating a new batch. SMTP acceptance confirms the relay handoff. Delivery to each inbox depends on the recipient’s mail provider.

Open **Match recipient columns** to assign a CSV or Excel column to a predefined Word field. Use **Insert matched field** for a native Word field that can use a different column in each recipient source. Manual matches apply to the loaded recipient source. Quire also uses saved Word field mappings when merging an imported template. Personalized copies omit the template's recipient-source connection and saved recipient selection data. [Word mapped field syntax](https://support.microsoft.com/en-us/word/field-codes-mergefield-field)

Open **Address and greeting** to preview and insert a Word address block or greeting line. Choose a greeting name style and text for recipients with missing names. Destination-based locality ordering currently covers the United States, Canada, United Kingdom, Ireland, Australia, New Zealand, France, Germany, Austria, and Switzerland. [Word correspondence fields](https://support.microsoft.com/en-us/word/insert-mail-merge-fields)

Use **Record rules** to group rows in one document, skip recipients, or print a record number. **Next record** advances within the current document, which is useful for mailing labels in an existing table. **Next record if** starts the next output document when its comparison fails and leaves the remaining merge values empty. **Skip record if** drops that document when its comparison succeeds. Put these rules in the main body. **Record number** follows the filtered and sorted source, and **Merge sequence number** counts recipients used in the current export. Header and footer fields use the first recipient in each document. [Word mail merge rules](https://support.microsoft.com/en-us/word/set-the-rules-for-a-mail-merge)

Use **Prompts and bookmarks** to add text supplied during an export. **Fill in** inserts the answer at the field. **Ask** stores the answer under a bookmark. **Set bookmark** assigns text directly. Insert a **Bookmark reference** to repeat the value after its assignment. For references in headers and footers, place the assignment in the main body. Choose **Ask once per export** to share an answer across the merged documents. Per-recipient prompts start with the default answer or the preceding answer to that field. Canceling a prompt cancels the current export. [Word Ask field](https://support.microsoft.com/en-us/word/field-codes-ask-field) · [Word Fill-In field](https://support.microsoft.com/en-us/word/field-codes-fill-in-field)

Open **Mailing labels** in the merge dialog to choose US Letter or A4 stock, or enter custom sheet measurements in millimetres. Set the first label position to leave used labels blank on the first sheet. Use an address block with the current recipient mapping, or compose custom text and add recipient columns. **Save labels DOCX** puts the filtered and sorted recipients into one printable document. **Save label template** creates a reusable Word template with the fields and record rules for one sheet. The template saves the selected starting position as part of its layout.

Open **Envelopes** in the merge dialog to type a one-off delivery address or use the selected recipient, with an optional return address. Choose US #10, Monarch, DL, C5, C6, or enter a custom size in millimetres. **Address placement and fonts** adjusts both address boxes from the paper edges, and the preview shows the selected recipient. **Save all envelopes** puts up to 500 filtered and sorted recipients in one DOCX with one envelope per page. **Save envelope template** creates a reusable DOTX with the current layout and native Word fields for recipient-based addresses. Choose the matching paper size and feed direction in the printer dialog. [Word envelope printing](https://support.microsoft.com/en-us/word/mail-merge-with-envelopes)

Quire exports transitional WordprocessingML and converts supported Strict OOXML when opening a file. Typeface substitutions can affect pagination. Print / Save as PDF uses the platform's print dialog.

## Coauthor a document

Run `npm run collaboration` to start the local server at `ws://127.0.0.1:12345`. In Quire, choose **File → Share and coauthor** and select **Start sharing**. Other editors paste the invitation under **Invitation to join** in their own Quire window. Anyone holding the invitation can edit the document and add, download, or remove its shared attachments.

Select **Get view-only invitation** to share a live document for reading and attachment downloads. Select **Get commenter invitation** to also allow review comments. Open **Document → Review comments** while connected to read or post comments. Select a passage before opening the panel to quote it in the discussion. Editors can resolve and reopen comments. The server keeps review comments with the room and enforces document and attachment editing permissions separately. Review comments stay in the shared room. Keep the collaboration storage directory, including `.viewer-key`, when migrating a server so existing invitations continue to work.

Starting a shared session uploads existing document attachments to the selected server. Coauthors see additions and removals while they work. Quire downloads attachments when needed and retains verified copies in the local draft while they belong to the room. Export DOCX or DOCM, save a version, or duplicate the draft from the shared session to keep a complete copy, including files you haven't opened. Leaving the session saves the local draft with its cached attachments. Older collaboration servers can still coauthor text in documents without attachments.

The server stores documents, review comments, and attachment data in `.quire-rooms/` by default. Set `QUIRE_COLLAB_STORAGE` to choose a persistent directory or `QUIRE_COLLAB_PORT` to change the port. To share across devices, provide a `wss://` endpoint through a TLS reverse proxy. Forward WebSocket upgrades and HTTPS requests under the same endpoint path, including `__quire/attachments/v1/` and `_quire/` subpaths. Allow at least 129 MiB per HTTP request for attachment batches. The browser and desktop accept insecure connections to loopback addresses only. Keep invitations private and back up the complete server storage directory.

## Verify

```sh
npm run build
npx playwright install chromium firefox webkit
npm test
npm run desktop:install
npm run test:desktop
```

The continuous build runs browser and desktop checks on x64 and ARM64 Linux, Intel and Apple Silicon macOS, and x64 Windows. Each job bundles the target installer and corresponding project source. Browser checks cover Chrome, Chromium, Firefox, WebKit, and Microsoft Edge. The macOS 26 Apple Silicon runner also tests templates, video playback, and personalized Word exports in desktop Safari. Run `npm run test:safari` after building on a Mac that has [Safari WebDriver enabled](https://developer.apple.com/documentation/safari-developer-tools/macos-enabling-webdriver). Set `QUIRE_SAFARI_MEDIA_CONTROLS=1` to play standalone reference clips in Safari. Set `QUIRE_CHROME=1` to include an installed Google Chrome in the Playwright checks.

Set `QUIRE_TEST_LEGACY=1` when running the desktop suite to include the real LibreOffice .doc round trip.

Run REA from a trusted installation against exported DOCX or DOCM packages.

```sh
npm run test:rea -- /absolute/path/to/exported.docx
```

Set `REA_EXECUTABLE` to a specific REA executable or its `.mjs` entry point when needed. The verifier retains REA’s original JSON in `test-results/rea/` and checks the source digest and required package parts. Browser tests separately inspect exported WordprocessingML and reopen the edited file. The underlying interchange standard is [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/).

## Contributing

Keep project source and synthetic test fixtures in the public Quire Writer repository. Develop on a branch in the existing checkout. Keep collaboration data, local documents, customer uploads, credentials, and build output out of Git. Report which platforms and features you verified when proposing changes.

[AGPL-3.0 license](LICENSE) · [Third-party notices and source](THIRD_PARTY_NOTICES.md)
