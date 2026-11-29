import JSZip from 'jszip';
import { takePackageAttachments } from './attachment-package';
import { DOCX, mainType, type OpenedWord, validateDocx } from './docx';
import {
  addRelationship, contentNamespace, documentPath, manifestPath, overrides, parsePart, readManifest, readRelationships,
  relationshipNamespace, relationshipPath, setContentType, targetPath, writeXml,
} from './package-xml';

export const DOCM = 'application/vnd.ms-word.document.macroEnabled.12';
const macroMain = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const projectType = 'application/vnd.ms-office.vbaProject';
const supplementalType = 'application/vnd.ms-word.vbaData+xml';
const projectRelationship = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const supplementalRelationship = 'http://schemas.microsoft.com/office/2006/relationships/wordVbaData';
const supplementalNamespace = 'http://schemas.microsoft.com/office/word/2006/wordml';
const projectPath = 'word/vbaProject.bin';
const supplementalPath = 'word/vbaData.xml';

export type VbaSignature = 'Legacy' | 'Agile' | 'V3';
type RelatedPart = { path: string; bytes: ArrayBuffer; contentType: string; signature?: VbaSignature };
type ProjectBundle = { path: string; target: string; relationships?: ArrayBuffer; parts: RelatedPart[] };
export type VbaProject = { project: ArrayBuffer; bundle?: ProjectBundle; supplemental?: string };

const signatureParts = [
  { signature: 'Legacy', name: 'vbaProjectSignature', years: ['2006'] },
  { signature: 'Agile', name: 'vbaProjectSignatureAgile', years: ['2006', '2014'] },
  { signature: 'V3', name: 'vbaProjectSignatureV3', years: ['2020/07'] },
] as const;
const relatedTypes = new Map<string, { contentType: string; signature?: VbaSignature }>([
  [supplementalRelationship, { contentType: supplementalType }],
  ...signatureParts.flatMap(({ signature, name, years }) => years.map((year) => [
    `http://schemas.microsoft.com/office/${year}/relationships/${name}`,
    { contentType: 'application/vnd.ms-office.' + name, signature },
  ] as const)),
]);
const macroTypes = new Set([projectType, ...Array.from(relatedTypes.values(), (part) => part.contentType)]);

function encodePartPath(path: string): string {
  return path.split('/').map((segment) => encodeURIComponent(segment)).join('/');
}

function namesPart(entry: Element, path: string): boolean {
  const name = entry.getAttribute('PartName');
  return name === '/' + path || name === '/' + encodePartPath(path);
}

function contentTypes(manifest: Document): (path: string) => string | undefined {
  const byPath = new Map(overrides(manifest).map((entry) => [entry.getAttribute('PartName'), entry.getAttribute('ContentType')]));
  const defaults = new Map([...manifest.getElementsByTagNameNS(contentNamespace, 'Default')].map((entry) => [
    entry.getAttribute('Extension')?.toLowerCase(), entry.getAttribute('ContentType'),
  ]));
  return (path) => byPath.get('/' + encodePartPath(path)) ?? byPath.get('/' + path) ??
    defaults.get(path.split('.').at(-1)?.toLowerCase()) ?? undefined;
}

function decodeVbaXml(bytes: ArrayBuffer): string {
  const [first, second] = new Uint8Array(bytes, 0, Math.min(bytes.byteLength, 2));
  const encoding = first === 0xff && second === 0xfe || first === 0x3c && second === 0 ? 'utf-16le'
    : first === 0xfe && second === 0xff || first === 0 && second === 0x3c ? 'utf-16be' : 'utf-8';
  return new TextDecoder(encoding, { fatal: true }).decode(bytes);
}

function internalTarget(link: Element, owner: string): string {
  const mode = link.getAttribute('TargetMode');
  if (mode && mode !== 'Internal') throw new Error('VBA parts must be stored inside the Word document.');
  const path = targetPath(link, owner);
  if (!path || path.split('/').some((segment) => !segment || segment === '.' || segment === '..') || /[\\\0]/u.test(path)) {
    throw new Error('The Word document has an invalid VBA part path.');
  }
  return path;
}

async function takeProjectBundle(
  zip: JSZip, manifest: Document, link: Element, path: string, contentType: (path: string) => string | undefined,
): Promise<ProjectBundle> {
  const relationshipsPath = relationshipPath(path);
  const relationships = await zip.file(relationshipsPath)?.async('arraybuffer');
  const parts: RelatedPart[] = [];
  const usedTypes = new Set<string>();
  const usedPaths = new Set([path]);
  const elements = relationships ? parsePart(decodeVbaXml(relationships), relationshipNamespace, 'Relationships').documentElement.children : [];
  for (const relation of elements) {
    const definition = relatedTypes.get(relation.getAttribute('Type') ?? '');
    if (!definition) throw new Error('This VBA project has an attachment that Quire cannot preserve.');
    const attached = internalTarget(relation, path);
    const part = zip.file(attached);
    if (usedPaths.has(attached) || usedTypes.has(definition.contentType) || !part || contentType(attached) !== definition.contentType) {
      throw new Error('The Word document has a missing or conflicting VBA attachment.');
    }
    if (zip.file(relationshipPath(attached))) throw new Error('This VBA attachment has relationships that Quire cannot preserve.');
    usedPaths.add(attached);
    usedTypes.add(definition.contentType);
    const bytes = await part.async('arraybuffer');
    if (!definition.signature) parsePart(decodeVbaXml(bytes), supplementalNamespace, 'vbaSuppData');
    parts.push({ path: attached, bytes, ...definition });
  }
  for (const part of usedPaths) zip.remove(part);
  zip.remove(relationshipsPath);
  for (const entry of overrides(manifest)) if ([...usedPaths].some((part) => namesPart(entry, part))) entry.remove();
  return { path, target: link.getAttribute('Target')!, relationships, parts };
}

function removeUnusedVbaTypes(zip: JSZip, manifest: Document, contentType: (path: string) => string | undefined): void {
  for (const entry of zip.file(/./)) {
    if (macroTypes.has(contentType(entry.name) ?? '')) {
      throw new Error('The document contains an additional VBA part without a supported relationship.');
    }
  }
  for (const entry of [...manifest.documentElement.children]) {
    if (entry.localName === 'Default' && macroTypes.has(entry.getAttribute('ContentType') ?? '')) entry.remove();
  }
}

export async function openMacroDocument(file: File): Promise<OpenedWord & { macros?: VbaProject }> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer()).catch(() => {
    throw new Error('The file is not a readable DOCM package.');
  });
  const manifest = await readManifest(zip);
  const contentType = contentTypes(manifest);
  if (contentType(documentPath) !== macroMain) throw new Error('Choose a macro-enabled Word document (.docm).');
  const relationships = await readRelationships(zip, documentPath);
  const links = [...relationships.documentElement.children].filter((part) => part.getAttribute('Type') === projectRelationship);
  if (links.length > 1) throw new Error('The document contains more than one VBA project.');

  let macros: VbaProject | undefined;
  const link = links[0];
  if (link) {
    const path = internalTarget(link, documentPath);
    const project = zip.file(path);
    if (!project || contentType(path) !== projectType) throw new Error('The document is missing its VBA project.');
    const data = await project.async('arraybuffer');
    const header = new Uint8Array(data, 0, Math.min(8, data.byteLength));
    if ([...header].map((byte) => byte.toString(16).padStart(2, '0')).join('') !== 'd0cf11e0a1b11ae1') {
      throw new Error('The VBA project is not a readable Office compound file.');
    }
    macros = { project: data, bundle: await takeProjectBundle(zip, manifest, link, path, contentType) };
    link.remove();
  }
  removeUnusedVbaTypes(zip, manifest, contentType);

  setContentType(manifest, documentPath, mainType);
  writeXml(zip, manifestPath, manifest);
  writeXml(zip, relationshipPath(documentPath), relationships);
  await validateDocx(zip);
  const payloads = await takePackageAttachments(zip);
  const editable = await zip.generateAsync({ type: 'blob', mimeType: DOCX, compression: 'DEFLATE' });
  return { file: editable, macros, payloads };
}

export async function saveMacroDocument(file: Blob, macros: VbaProject): Promise<Blob> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const manifest = await readManifest(zip);
  const mainRels = await readRelationships(zip, documentPath);
  setContentType(manifest, documentPath, macroMain);
  const bundle = macros.bundle;
  const path = bundle?.path ?? projectPath;
  const vbaParts = [path, relationshipPath(path), ...(bundle?.parts.map((part) => part.path) ??
    (macros.supplemental ? [supplementalPath] : []))];
  if (vbaParts.some((part) => zip.file(part) || zip.files[part]?.dir)) {
    throw new Error('An exported Word part conflicts with the stored VBA project.');
  }
  setContentType(manifest, encodePartPath(path), projectType);
  zip.file(path, macros.project);
  addRelationship(mainRels, projectRelationship, bundle?.target ?? 'vbaProject.bin');
  if (bundle) {
    if (bundle.relationships) zip.file(relationshipPath(path), bundle.relationships);
    for (const part of bundle.parts) {
      zip.file(part.path, part.bytes);
      setContentType(manifest, encodePartPath(part.path), part.contentType);
    }
  } else if (macros.supplemental) {
    const projectRels = await readRelationships(zip, projectPath);
    zip.file(supplementalPath, macros.supplemental);
    setContentType(manifest, supplementalPath, supplementalType);
    addRelationship(projectRels, supplementalRelationship, 'vbaData.xml');
    writeXml(zip, relationshipPath(projectPath), projectRels);
  }
  writeXml(zip, manifestPath, manifest);
  writeXml(zip, relationshipPath(documentPath), mainRels);
  return zip.generateAsync({ type: 'blob', mimeType: DOCM, compression: 'DEFLATE' });
}
