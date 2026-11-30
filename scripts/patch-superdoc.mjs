import assert from 'node:assert/strict';
import { readFile, writeFile } from 'node:fs/promises';

const root = new URL('../node_modules/superdoc/', import.meta.url);
const manifestPath = new URL('package.json', root);
const manifest = JSON.parse(await readFile(manifestPath, 'utf8'));
const { version } = manifest;
assert.equal(version, '1.46.3', 'Recheck the DOCX and editor fixes when upgrading SuperDoc.');

// Use the same password verification before Quire's document package validation.
const cryptoEntry = './dist/chunks/decrypt-docx-p5cG_KjI.es.js';
const cryptoTypes = './dist/super-editor/src/editors/v1/core/ooxml-encryption/decrypt-docx.d.ts';
const cryptoPath = new URL(cryptoEntry, root);
const cryptoSource = await readFile(cryptoPath, 'utf8');
assert(cryptoSource.includes('export { decryptDocxIfNeeded };'), 'The SuperDoc password verifier changed.');
if (!manifest.exports['./quire-word-crypto']) {
  manifest.exports['./quire-word-crypto'] = { types: cryptoTypes, import: cryptoEntry };
  await writeFile(manifestPath, JSON.stringify(manifest, null, 2) + '\n');
}
// Agile uses the same iterated password hash for all three verification keys.
// Derive it once per password attempt and keep each key's block constant.
const seed = [
  'async function deriveKeySeed(password, salt, spinCount, algo) {',
  '\tlet h = await hash(algo, concat(salt, encodeUtf16le(password)));',
  '\tfor (let i = 0; i < spinCount; i++) h = await hash(algo, concat(uint32LE(i), h));',
  '\treturn h;',
  '}',
  'async function deriveKey(h, keyBits, algo, blockKey) {',
].join('\n');
if (!cryptoSource.includes(seed)) {
  const originalKey = [
    'async function deriveKey(password, salt, spinCount, keyBits, hashAlgorithm, blockKey) {',
    '\tconst algo = toWebCryptoHash(hashAlgorithm);',
    '\tlet h = await hash(algo, concat(salt, encodeUtf16le(password)));',
    '\tfor (let i = 0; i < spinCount; i++) h = await hash(algo, concat(uint32LE(i), h));',
  ].join('\n');
  const calls = 'deriveKey(password, passwordSalt, spinCount, passwordKeyBits, passwordHashAlgorithm,';
  const args = 'const { passwordSalt, spinCount, passwordHashAlgorithm, passwordKeyBits, passwordBlockSize } = params;';
  assert(cryptoSource.includes(originalKey) && cryptoSource.split(calls).length === 4 && cryptoSource.split(args).length === 2,
    'The SuperDoc Agile key derivation changed.');
  await writeFile(cryptoPath, cryptoSource.replace(originalKey, seed)
    .replace(args, args + '\n\tconst algo = toWebCryptoHash(passwordHashAlgorithm);\n\tconst seed = await deriveKeySeed(password, passwordSalt, spinCount, algo);')
    .replaceAll(calls, 'deriveKey(seed, passwordKeyBits, algo,'));
}

// The pinned release ships the endnote translator and registers it for import.
// Register that same translator in the WordprocessingML export dispatcher.
const original = '\t\tfootnoteReference: translator$33,\n\t\tshapeContainer: translator$31,';
const replacement = original.replace('\n', '\n\t\tendnoteReference: translator$37,\n');
for (const name of ['SuperConverter-GIBkiQqP.es.js', 'SuperConverter-BzNbDCL-.cjs']) {
  const path = new URL(`dist/chunks/${name}`, root);
  const source = await readFile(path, 'utf8');
  assert(source.includes('generateV2HandlerEntity("endnoteReferenceHandler", translator$37)'),
    `Endnote translator binding changed in ${name}.`);
  let patched = source;
  if (!patched.includes(replacement)) {
    assert.equal(patched.split(original).length, 2, `Export dispatcher changed in ${name}.`);
    patched = patched.replace(original, replacement);
  }

  // A Word package can omit the main relationships part when it has no linked
  // parts. A collaborative join exports its first local snapshot from that package.
  const exportHeaders = '\t\tconst headFootRels = this.#exportProcessHeadersFooters({ isFinalDoc });';
  const ensureRelationships = '\t\tensureDocumentRelationshipsRoot(this.convertedXml);\n' + exportHeaders;
  if (!patched.includes(ensureRelationships)) {
    assert(patched.includes('function ensureDocumentRelationshipsRoot(convertedXml)'), `Relationships helper changed in ${name}.`);
    assert.equal(patched.split(exportHeaders).length, 2, `Relationships export changed in ${name}.`);
    patched = patched.replace(exportHeaders, ensureRelationships);
  }

  // The existing complex-field serializer keeps the instruction and its cache.
  // Register merge fields for both simple and complex imports and keep their
  // cached label visible without running the layout engine's sequence counter.
  const sequence = '\t\tcase "SEQ": return preProcessSeqInstruction;';
  const sequenceAndMerge = '\t\tcase "MERGEFIELD":\n' + sequence;
  const token = '\trun$1.token = "seq";';
  const legacyMergeToken = '\tif (extractFieldKeyword(attrs.instruction) !== "MERGEFIELD") run$1.token = "seq";';
  const conditionalMergeToken = '\tif (!["IF", "MERGEFIELD"].includes(extractFieldKeyword(attrs.instruction))) run$1.token = "seq";';
  const recordMergeToken = '\tif (!["IF", "MERGEFIELD", "MERGEREC", "MERGESEQ", "NEXT", "NEXTIF", "SKIPIF"].includes(extractFieldKeyword(attrs.instruction))) run$1.token = "seq";';
  const mergeAwareToken = recordMergeToken.replace('"IF",', '"ADDRESSBLOCK", "GREETINGLINE", "IF",');
  const promptAwareToken = mergeAwareToken.replace('"IF",', '"ASK", "FILLIN", "REF", "SET", "IF",');
  const barcodeAwareToken = promptAwareToken.replace('"IF",', '"MERGEBARCODE", "IF",');
  const fieldPainter = 'function sequenceFieldNodeToRun(params) {';
  if (!patched.includes(sequenceAndMerge)) {
    assert.equal(patched.split(sequence).length, 2, `Field importer changed in ${name}.`);
    patched = patched.replace(sequence, sequenceAndMerge);
  }
  const patchedStart = patched.indexOf(fieldPainter);
  const patchedEnd = patched.indexOf('\nfunction readObjectAttr', patchedStart);
  assert(patchedStart >= 0 && patchedEnd > patchedStart, `Sequence field painter changed in ${name}.`);
  const actualPainter = patched.slice(patchedStart, patchedEnd);
  if (!actualPainter.includes(barcodeAwareToken)) {
    const previous = [promptAwareToken, mergeAwareToken, recordMergeToken, conditionalMergeToken, legacyMergeToken, token].find((value) => actualPainter.includes(value));
    assert(previous && actualPainter.split(previous).length === 2, `Sequence field painter token changed in ${name}.`);
    patched = patched.slice(0, patchedStart) + actualPainter.replace(previous, barcodeAwareToken) + patched.slice(patchedEnd);
  }

  // Preserve nested instruction runs for IF fields. They are siblings of the
  // surrounding instruction runs in Word, not part of the cached result.
  const conditionalCases = '\t\tcase "IF":\n' + sequenceAndMerge;
  const correspondenceCases = '\t\tcase "ADDRESSBLOCK":\n\t\tcase "GREETINGLINE":\n' + conditionalCases;
  const promptCases = '\t\tcase "ASK":\n\t\tcase "FILLIN":\n\t\tcase "SET":\n' + correspondenceCases;
  const barcodeCases = '\t\tcase "MERGEBARCODE":\n' + promptCases;
  const outsideCache = 'parentField && !parentField.afterSeparate && extractFieldKeyword(parentField.instrText) === "IF"';
  const nestedMerge = 'parentField && !parentField.afterSeparate && ["IF", "SET", "NEXTIF", "SKIPIF"].includes(extractFieldKeyword(parentField.instrText))';
  const headerConditional = '\t\t\tif (fieldInfo && ["IF", "MERGEFIELD"].includes(fieldInfo.fieldType)) {';
  const headerCorrespondence = headerConditional.replace('"IF",', '"ADDRESSBLOCK", "GREETINGLINE", "IF",');
  const headerPrompts = headerCorrespondence.replace('"IF",', '"ASK", "FILLIN", "SET", "IF",');
  const headerBarcode = headerPrompts.replace('"IF",', '"MERGEBARCODE", "IF",');
  const conditionalEdits = [
    [sequenceAndMerge, conditionalCases],
    [
      '\t\t\tlet outputNodes = rawCollectedNodes;\n',
      [
        '\t\t\tconst parentField = currentFieldStack.at(-1);',
        `\t\t\tif (${nestedMerge}) {`,
        '\t\t\t\tparentField.instructionTokens.push({ type: "field", nodes: rawCollectedNodes });',
        '\t\t\t\trawCollectedNodesStack.at(-1).push(...rawCollectedNodes);',
        '\t\t\t\treturn;',
        '\t\t\t}',
        '\t\t\tlet outputNodes = rawCollectedNodes;',
        '',
      ].join('\n'),
    ],
    [
      '\t\tif (node.name === "w:fldSimple") {\n\t\t\tconst instr = node.attributes?.["w:instr"];',
      [
        '\t\tif (node.name === "w:fldSimple") {',
        '\t\t\tconst parentField = currentFieldStack.at(-1);',
        `\t\t\tif (${nestedMerge}) {`,
        '\t\t\t\tparentField.instructionTokens.push({ type: "field", nodes: [rawNode] });',
        '\t\t\t\tcaptureRawNodeForCurrentField(rawNode, capturedRawNodes, rawSourceToken);',
        '\t\t\t\treturn;',
        '\t\t\t}',
        '\t\t\tconst instr = node.attributes?.["w:instr"];',
      ].join('\n'),
    ],
    [
      '\t\t\tconst complexFieldPreprocessor = fieldInfo ? getHeaderFooterFieldPreprocessor(fieldInfo.fieldType) : null;',
      [
        headerBarcode,
        '\t\t\t\tprocessedNodes.push(...preProcessNodesForFldChar(nodes.slice(i$1, fieldInfo.endIndex + 1)).processedNodes);',
        '\t\t\t\ti$1 = fieldInfo.endIndex + 1;',
        '\t\t\t\tcontinue;',
        '\t\t\t}',
        '\t\t\tconst complexFieldPreprocessor = fieldInfo ? getHeaderFooterFieldPreprocessor(fieldInfo.fieldType) : null;',
      ].join('\n'),
    ],
    [
      '\tlet endIndex = -1;\n\tconst contentNodes = [];',
      '\tlet endIndex = -1;\n\tlet nestedDepth = 0;\n\tconst contentNodes = [];',
    ],
    [
      '\t\tconst instrTextEl = node.elements?.find((el) => el.name === "w:instrText");\n\t\tif (instrTextEl) {',
      [
        '\t\tif (fldType === "begin") {',
        '\t\t\tnestedDepth++;',
        '\t\t\tcontinue;',
        '\t\t}',
        '\t\tif (nestedDepth > 0) {',
        '\t\t\tif (fldType === "end") nestedDepth--;',
        '\t\t\tcontinue;',
        '\t\t}',
        '\t\tconst instrTextEl = node.elements?.find((el) => el.name === "w:instrText");',
        '\t\tif (instrTextEl) {',
      ].join('\n'),
    ],
  ];
  patched = patched.replaceAll(outsideCache, nestedMerge);
  patched = patched.replace(headerCorrespondence, headerBarcode).replace(headerPrompts, headerBarcode);
  for (const [before, after] of conditionalEdits) {
    if (patched.includes(after)) continue;
    if (after.includes(headerBarcode) && patched.includes(headerConditional)) {
      patched = patched.replace(headerConditional, headerBarcode);
      continue;
    }
    assert.equal(patched.split(before).length, 2, `Conditional field importer changed in ${name}.`);
    patched = patched.replace(before, after);
  }
  if (!patched.includes(barcodeCases)) {
    const previous = [promptCases, correspondenceCases, conditionalCases].find((value) => patched.includes(value));
    assert(previous, `Merge field importer changed in ${name}.`);
    assert.equal(patched.split(previous).length, 2, `Merge field importer changed in ${name}.`);
    patched = patched.replace(previous, barcodeCases);
  }
  const sequenceExportStart = patched.indexOf('var XML_NODE_NAME$12 = "sd:sequenceField";');
  const sequenceExportEnd = patched.indexOf('function buildResultContentNodes', sequenceExportStart);
  assert(sequenceExportStart >= 0 && sequenceExportEnd > sequenceExportStart, `Sequence field exporter changed in ${name}.`);
  const sequenceExport = patched.slice(sequenceExportStart, sequenceExportEnd);
  if (!sequenceExport.includes('const instructionRuns =')) {
    const declare = 'const instructionElements = buildInstructionElements(node.attrs?.instruction, node.attrs?.instructionTokens);';
    const declaration = [
      'const wrapInstruction = (elements) => ({ name: "w:r", elements: [{ name: "w:rPr", elements: outputMarks }, ...elements] });',
      '\tconst tokens = node.attrs?.instructionTokens;',
      '\tconst instructionRuns = Array.isArray(tokens) && tokens.some((token) => token?.type === "field")',
      '\t\t? tokens.flatMap((token) => token?.type === "field" ? token.nodes : [wrapInstruction(buildInstructionElements(null, [token]))])',
      '\t\t: [wrapInstruction(buildInstructionElements(node.attrs?.instruction, tokens))];',
    ].join('\n');
    const oldRun = '\t\t{\n\t\t\tname: "w:r",\n\t\t\telements: [{\n\t\t\t\tname: "w:rPr",\n\t\t\t\telements: outputMarks\n\t\t\t}, ...instructionElements]\n\t\t},';
    assert(sequenceExport.includes(declare) && sequenceExport.includes(oldRun), `Conditional field exporter changed in ${name}.`);
    patched = patched.slice(0, sequenceExportStart) + sequenceExport.replace(declare, declaration).replace(oldRun, '\t\t...instructionRuns,') + patched.slice(sequenceExportEnd);
  }
  if (patched !== source) await writeFile(path, patched);
}

// A new section boundary ends the content before it. Carry that section's
// properties forward to the new boundary so later edits cannot change its layout.
for (const [name, prefix] of [
  ['src-CZNV1SVe.es.js', ''],
  ['src-_sFY8_fo.cjs', 'require_SuperConverter.'],
]) {
  const sectionBuilder = `function buildSectPrFromCreateInput(input) {\n\tconst sectPr = ${prefix}createSectPrElement();`;
  const inheritedBuilder = [
    'function buildSectPrFromCreateInput(editor, input, insertPos) {',
    `\tconst preceding = ${prefix}resolveSectionProjections(editor).find(({ target }) => target.kind !== "paragraph" || target.pos >= insertPos);`,
    `\tconst sectPr = ${prefix}ensureSectPrElement(preceding ? readTargetSectPr$1(editor, preceding) : void 0);`,
    '\tif (Array.isArray(sectPr.elements)) sectPr.elements = sectPr.elements.filter((child) => child.name !== "w:sectPrChange");',
  ].join('\n');
  const sectionEdits = [
    [sectionBuilder, inheritedBuilder],
    ['function createSectionBreakNode(editor, breakParagraphId, input) {', 'function createSectionBreakNode(editor, breakParagraphId, input, insertPos) {'],
    ['const sectPr = buildSectPrFromCreateInput(input);', 'const sectPr = buildSectPrFromCreateInput(editor, input, insertPos);'],
    ['const paragraphNode = createSectionBreakNode(editor, breakParagraphId, input);', 'const paragraphNode = createSectionBreakNode(editor, breakParagraphId, input, insertPos);'],
  ];
  const path = new URL(`dist/chunks/${name}`, root);
  const source = await readFile(path, 'utf8');
  assert(source.includes('function readTargetSectPr$1(editor, projection)'), `Section reader changed in ${name}.`);
  let patched = source;
  for (const [before, after] of sectionEdits) {
    if (patched.includes(after)) continue;
    assert.equal(patched.split(before).length, 2, `Section break dispatcher changed in ${name}.`);
    patched = patched.replace(before, after);
  }
  // A style-free Word package uses application defaults. Keep its styles part
  // optional when the editor assembles the ZIP, as it does for numbering.
  const stylesEdits = [
    ['const styles = this.converter.schemaToXml(this.converter.convertedXml["word/styles.xml"].elements[0]);',
      'const stylesRoot = this.converter.convertedXml["word/styles.xml"]?.elements?.[0];\n\t\t\tconst styles = stylesRoot ? this.converter.schemaToXml(stylesRoot) : null;'],
    ['"word/styles.xml": String(styles),', '...styles ? { "word/styles.xml": String(styles) } : {},'],
  ];
  for (const [before, after] of stylesEdits) {
    if (patched.includes(after)) continue;
    assert.equal(patched.split(before).length, 2, `Optional styles export changed in ${name}.`);
    patched = patched.replace(before, after);
  }
  // Use a native break in the editing DOM so WebKit can type after it.
  // The WordprocessingML page-break node and the painter keep their semantics.
  const hardStart = patched.indexOf('const HardBreak = ');
  const hardEnd = patched.indexOf('var NON_BREAKING_HYPHEN', hardStart);
  const softStart = patched.lastIndexOf('const LineBreak = ', hardStart);
  assert(softStart >= 0 && hardStart > softStart && hardEnd > hardStart, `Break node definitions changed in ${name}.`);
  const soft = patched.slice(softStart, hardStart);
  const hard = patched.slice(hardStart, hardEnd);
  const softSelector = 'return [{ tag: "br" }];';
  const hardSelector = String.raw`span[linebreaktype=\"page\"]`;
  const nativeSelector = String.raw`br[linebreaktype=\"page\"], span[linebreaktype=\"page\"]`;
  const softNativeSelector = String.raw`br:not([linebreaktype=\"page\"])`;
  const softUpdated = soft.replace(softSelector, `return [{ tag: "${softNativeSelector}" }];`)
    .replace('br:not([linebreaktype])', softNativeSelector);
  const hardUpdated = hard.includes(nativeSelector) ? hard : hard
    .replace(hardSelector, nativeSelector)
    .replace('\t\t\tcontentEditable: "false",\n', '')
    .replace('return ["span", Attribute.mergeAttributes', 'return ["br", Attribute.mergeAttributes');
  assert(softUpdated.includes(softNativeSelector) && hardUpdated.includes(nativeSelector) &&
    hardUpdated.includes('return ["br", Attribute.mergeAttributes'), `Break DOM definitions changed in ${name}.`);
  patched = patched.slice(0, softStart) + softUpdated + hardUpdated + patched.slice(hardEnd);
  if (patched !== source) await writeFile(path, patched);
}
