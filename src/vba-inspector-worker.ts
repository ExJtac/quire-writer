/// <reference lib="webworker" />
import { CFB } from 'xlsx';
import { compressVba, decompressVba, vbaProjectLimit } from './vba-compression';
import { readVbaDirectory, vbaModuleBytes, vbaNameMap, vbaNewDirectory } from './vba-directory';
import type { VbaAdd, VbaChange, VbaModule, VbaRequest, VbaResponse, VbaResult } from './vba-inspector';

declare const self: DedicatedWorkerGlobalScope;

type CfbEntry = { name: string; type: number; content?: Uint8Array | number[]; size: number; L: number; R: number; C: number };
type Stream = CfbEntry & { content: Uint8Array };
type Storage = { FullPaths: string[]; FileIndex: CfbEntry[] };

function foldStorageName(name: string): string {
  return name.replace(/[^\uD800-\uDFFF]/g, (unit) => {
    const upper = unit.toUpperCase();
    if (upper.length === 1) return upper;
    // Greek letters with prosgegrammeni have single-unit uppercase forms as well as full mappings.
    const code = unit.charCodeAt(0);
    if (code >= 0x1f80 && code <= 0x1fa7 && (code & 8) === 0) return String.fromCharCode(code + 8);
    if (code === 0x1fb3 || code === 0x1fc3 || code === 0x1ff3) return String.fromCharCode(code + 9);
    return unit;
  });
}

function openStorage(bytes: Uint8Array) {
  const signature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  if (bytes.length < 512 || !signature.every((byte, i) => bytes[i] === byte)) {
    throw new Error('The VBA project is not a readable compound file.');
  }
  const storage = CFB.read(bytes, { type: 'array' }) as Storage;
  const { FullPaths, FileIndex } = storage;
  const root = FullPaths[0];
  if (!root?.endsWith('/') || FileIndex[0]?.type !== 5) throw new Error('The VBA project has an invalid storage directory.');
  const streams = new Map<string, Stream>();
  const relativeName = (path: string) => foldStorageName(path.slice(root.length));
  for (const [index, entry] of FileIndex.entries()) {
    if (entry.type !== 2) continue;
    if (!entry.content && entry.size === 0) entry.content = new Uint8Array(0);
    if (!entry.content || entry.content.length !== entry.size) {
      throw new Error('The VBA project has a damaged compound-file stream.');
    }
    if (!(entry.content instanceof Uint8Array)) entry.content = Uint8Array.from(entry.content);
    const path = FullPaths[index];
    if (!path?.startsWith(root)) throw new Error('The VBA project has an invalid stream path.');
    const key = relativeName(path);
    if (streams.has(key)) throw new Error('The VBA project has conflicting stream names.');
    streams.set(key, entry as Stream);
  }
  return { storage, streams, relativeName };
}

function orderStorageChildren({ FullPaths, FileIndex }: Storage): void {
  // SheetJS rebuilds pointers after deletion but compares same-length names case-sensitively.
  // MS-CFB orders them using single UTF-16 unit uppercase mappings.
  const folded = FileIndex.map(({ name }) => foldStorageName(name));
  const children = new Map<string, number[]>();
  for (let index = 1; index < FullPaths.length; index += 1) {
    const path = FullPaths[index];
    const parent = path.slice(0, path.lastIndexOf('/', path.length - (path.endsWith('/') ? 2 : 1)) + 1);
    const group = children.get(parent);
    if (group) group.push(index);
    else children.set(parent, [index]);
  }
  for (const [index, path] of FullPaths.entries()) {
    if (FileIndex[index].type === 2) continue;
    const group = children.get(path) ?? [];
    group.sort((a, b) => folded[a].length - folded[b].length || (folded[a] < folded[b] ? -1 : folded[a] > folded[b] ? 1 : 0));
    function branch(start: number, end: number): number {
      if (start === end) return -1;
      const middle = start + ((end - start) >>> 1);
      const id = group[middle];
      FileIndex[id].L = branch(start, middle);
      FileIndex[id].R = branch(middle + 1, end);
      return id;
    }
    FileIndex[index].C = branch(0, group.length);
  }
}

// Read the access flags from PROJECT. The password record is outside the inspector's scope.
function matchesProjectState(value: string | undefined, expected: readonly number[]): boolean | undefined {
  if (!value || !/^(?:[a-f\d]{2}){8,14}$/i.test(value)) return;
  const bytes = Array.from(value.matchAll(/../g), ([pair]) => Number.parseInt(pair, 16));
  const [seed, version, key] = bytes;
  const ignored = (seed & 6) >>> 1;
  if ((seed ^ version) !== 2 || bytes.length !== 7 + ignored + expected.length) return;
  let earlier = version;
  let previous = key;
  let plain = seed ^ key;
  const decoded = bytes.slice(3).map((byte) => {
    plain = byte ^ ((earlier + plain) & 0xff);
    earlier = previous;
    previous = byte;
    return plain;
  });
  if (decoded[ignored] !== expected.length || decoded.slice(ignored + 1, ignored + 4).some(Boolean)) return;
  return expected.every((byte, index) => decoded[ignored + 4 + index] === byte);
}

function projectMetadata(text: string) {
  const flags = new Map<string, string>();
  const kinds = new Map<string, string>();
  const types: Record<string, string> = { Document: 'Document module', Module: 'Standard module', Class: 'Class module', BaseClass: 'Form module' };
  for (const line of text.split(/\r\n|\r|\n/)) {
    if (line.startsWith('[')) break;
    const access = /^(CMG|GC)="([a-f\d]+)"$/i.exec(line);
    if (access) {
      const key = access[1].toUpperCase();
      flags.set(key, flags.has(key) ? '' : access[2]);
    }
    const module = /^(Document|Module|Class|BaseClass)=([^/\0]+)/u.exec(line);
    if (module) kinds.set(module[2].toUpperCase(), types[module[1]]);
  }
  const unrestricted = matchesProjectState(flags.get('CMG'), [0, 0, 0, 0]);
  const visible = matchesProjectState(flags.get('GC'), [0xff]);
  const access = unrestricted === false || visible === false ? 'protected' : unrestricted && visible ? 'visible' : 'unknown';
  return { access, kinds } as const;
}

const moduleLimit = 1024 * 1024;
const sourceLimit = 8 * moduleLimit;
const moduleStream = (name: string) => 'VBA/' + foldStorageName(name);
const projectCache = 'VBA/_VBA_PROJECT';
const directoryStream = 'VBA/DIR';
const performanceStream = /^VBA\/__SRP_[\dA-F]{1,25}$/;
const newline = (text: string) => text.replace(/\r\n|\r|\n/g, '\r\n');
const attributes = (text: string) => text.split('\r\n').filter((line) => /^\s*Attribute\s/i.test(line));
const projectName = 'QuireProject';
const documentName = 'ThisDocument';
const encoder = new TextEncoder();
// MS-VBAL 3.3.5.2, plus the implicit Word project references.
const reservedNames = new Set((
  'abs addressof and any array as attribute boolean byref byte byval call case cbool cbyte ccur cdate cdbl cdecl cdec ' +
  'cint circle clng clnglng clngptr close const csng cstr currency cvar cverr date debug decimal declare defbool defbyte ' +
  'defcur defdate defdbl defdec defint deflng deflnglng deflngptr defobj defsng defstr defvar dim do doevents double each ' +
  'else elseif empty end endif enum eqv erase event exit false fix for friend function get global gosub goto if implements ' +
  'imp in input inputb int integer is lbound len lenb let like lineinput lock long longlong longptr loop lset me mod new ' +
  'next normal not nothing null office on open option optional or paramarray preserve print private pset public put raiseevent ' +
  'redim rem resume return rset scale seek select set sgn shared single spc static stdole stop string sub tab then to true ' +
  'type typeof ubound unlock until variant vba wend while with withevents word write xor ' +
  'vb_base vb_control vb_creatable vb_customizable vb_description vb_exposed vb_ext_key vb_globalnamespace vb_helpid ' +
  'vb_invoke_func vb_invoke_property vb_invoke_propertyput vb_invoke_propertyputref vb_memberflags vb_name vb_predeclaredid ' +
  'vb_procdata vb_templatederived vb_usermemid vb_vardescription vb_varhelpid vb_varmemberflags vb_varprocdata vb_varusermemid'
).split(' '));

function replaceContent(stream: Stream, content: Uint8Array): void {
  stream.content = content;
  stream.size = content.length;
}

function writeStorage(storage: Storage): ArrayBuffer {
  CFB.utils.cfb_gc(storage);
  orderStorageChildren(storage);
  const result = Uint8Array.from(CFB.write(storage, { type: 'array' })).buffer;
  if (result.byteLength > vbaProjectLimit) throw new Error('The VBA project exceeds the 16 MB editing limit.');
  return result;
}

function addModuleSource({ name, source }: VbaAdd): string {
  if (!/^[A-Za-z][A-Za-z0-9_]{0,30}$/.test(name)) {
    throw new Error('The VBA module name must start with a letter and use up to 31 ASCII letters, numbers, and underscores.');
  }
  if (reservedNames.has(name.toLowerCase())) {
    throw new Error('The VBA module name conflicts with a reserved name.');
  }
  const normalized = newline(source);
  if (attributes(normalized).length) throw new Error('The VBA editor writes the new module’s Attribute line. Enter the source without Attribute lines.');
  return 'Attribute VB_Name = "' + name + '"\r\n' + (normalized && !normalized.endsWith('\r\n') ? normalized + '\r\n' : normalized);
}

function sourceBytes(source: string, encode: (text: string) => Uint8Array, available: number) {
  if (source.length > moduleLimit) throw new Error('The VBA module exceeds the 1 MB source limit.');
  if (source.includes('\0')) throw new Error('The VBA source cannot contain NUL characters.');
  const encoded = encode(source);
  if (encoded.length > available) throw new Error('The expanded VBA stream exceeds the inspection limit.');
  const compressed = compressVba(encoded);
  // Count possible padding in a final raw chunk against the expanded byte limits.
  decompressVba(compressed, available);
  return compressed;
}

function projectFlags(id: string, data: number[]) {
  // MS-OVBA project visibility fields for a new project without a password.
  let plain = [...id].reduce((sum, value) => (sum + value.charCodeAt(0)) & 255, 0);
  const seed = crypto.getRandomValues(new Uint8Array(1))[0] & 0xf9;
  let earlier = seed ^ 2;
  let previous = seed ^ plain;
  const encoded = [seed, earlier, previous];
  for (const byte of [data.length, 0, 0, 0, ...data]) {
    const value = byte ^ ((earlier + plain) & 255);
    encoded.push(value);
    earlier = previous;
    previous = value;
    plain = byte;
  }
  return encoded.map((byte) => byte.toString(16).padStart(2, '0')).join('').toUpperCase();
}

function createProject(change: VbaAdd): VbaResult {
  const { name } = change;
  const source = addModuleSource(change);
  if ([projectName, documentName, 'dir'].some((reserved) => foldStorageName(name) === foldStorageName(reserved))) {
    throw new Error('The VBA project already uses that module or stream name.');
  }
  const storage = CFB.utils.cfb_new() as Storage;
  const names = [documentName, name].map((module) => ({ name: module, encodedName: encoder.encode(module) }));
  const directory = vbaNewDirectory(encoder.encode(projectName), names.map((module, index) =>
    vbaModuleBytes(module.name, module.encodedName, index === 1)));
  const { encode } = readVbaDirectory(directory);
  const id = '{' + crypto.randomUUID().toUpperCase() + '}';
  const documentSource = [
    'Attribute VB_Name = "ThisDocument"', 'Attribute VB_Base = "1Normal.ThisDocument"',
    'Attribute VB_GlobalNameSpace = False', 'Attribute VB_Creatable = False', 'Attribute VB_PredeclaredId = True',
    'Attribute VB_Exposed = True', 'Attribute VB_TemplateDerived = True', 'Attribute VB_Customizable = True', '',
  ].join('\r\n');
  CFB.utils.cfb_add(storage, 'PROJECT', encode([
    'ID="' + id + '"', 'Document=ThisDocument/&H00000000', 'Module=' + name,
    'Name="' + projectName + '"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
    'CMG="' + projectFlags(id, [0, 0, 0, 0]) + '"', 'DPB="' + projectFlags(id, [0]) + '"',
    'GC="' + projectFlags(id, [255]) + '"', '', '[Host Extender Info]',
    '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '',
  ].join('\r\n')));
  CFB.utils.cfb_add(storage, 'PROJECTwm', vbaNameMap(names));
  CFB.utils.cfb_add(storage, 'VBA/dir', compressVba(directory));
  CFB.utils.cfb_add(storage, 'VBA/_VBA_PROJECT', Uint8Array.of(0xcc, 0x61, 0xff, 0xff, 0, 1, 0));
  CFB.utils.cfb_add(storage, 'VBA/ThisDocument', compressVba(encode(documentSource)));
  CFB.utils.cfb_add(storage, 'VBA/' + name, sourceBytes(source, encode, moduleLimit));
  const project = writeStorage(storage);
  return { ...readProject(project), project };
}

function readProject(project: ArrayBuffer, change?: VbaChange): VbaResult {
  const { storage, streams, relativeName } = openStorage(new Uint8Array(project));
  const directory = streams.get(directoryStream);
  if (!directory) throw new Error('The VBA project is missing its module directory.');
  const directoryBytes = decompressVba(directory.content, 2 * moduleLimit);
  const { name, decode, encode, modules, length: directoryLength, appendModule } = readVbaDirectory(directoryBytes);
  const projectStream = streams.get('PROJECT');
  const { access, kinds } = projectMetadata(projectStream ? decode(projectStream.content) : '');
  if (access !== 'visible') {
    if (change) throw new Error('The VBA project does not allow editing.');
    return { inventory: { name, access, modules: [] } };
  }

  let remaining = sourceLimit;
  const sourceSizes: number[] = [];
  const shown = modules.map((module, index): VbaModule => {
    const info = { name: module.name, kind: kinds.get(module.name.toUpperCase()) ?? (module.standard ? 'Standard module' : 'Object module'),
      readOnly: module.readOnly, private: module.private };
    const bytes = streams.get(moduleStream(module.stream))?.content;
    if (!bytes || module.offset > bytes.length) return { ...info, error: 'The source stream for this module is missing or damaged.' };
    try {
      const source = module.offset === bytes.length ? new Uint8Array(0)
        : decompressVba(bytes.subarray(module.offset), Math.min(remaining, moduleLimit));
      remaining -= source.length;
      sourceSizes[index] = source.length;
      return { ...info, source: decode(source).replace(/\0+$/u, '') };
    } catch (error) {
      return { ...info, error: error instanceof Error ? error.message : 'This module could not be read.' };
    }
  });

  const inventory = { name, access, modules: shown };
  if (!change) return { inventory };
  const editing = change.kind === 'edit';
  const indexToEdit = editing ? change.moduleIndex : -1;
  let source: string;
  if (editing) {
    const selected = shown[indexToEdit];
    if (!selected || selected.readOnly || selected.source === undefined) throw new Error('The VBA module is unavailable for editing.');
    const before = newline(selected.source);
    source = newline(change.source);
    if (source === before) return { inventory };
    if (JSON.stringify(attributes(source)) !== JSON.stringify(attributes(before))) {
      throw new Error('The VBA Attribute lines describe module and procedure metadata. Keep them unchanged.');
    }
  } else {
    source = addModuleSource(change);
  }
  const keys = modules.map(({ stream }) => moduleStream(stream));
  if (shown.some((module) => module.source === undefined) || new Set(keys).size !== keys.length ||
      keys.some((key) => key === directoryStream || key === projectCache || performanceStream.test(key))) {
    throw new Error('The VBA project has unreadable or conflicting module streams and cannot be edited safely.');
  }
  const cache = streams.get(projectCache);
  if (!cache || cache.content.length < 7) throw new Error('The VBA project header is missing or damaged.');
  const available = Math.min(moduleLimit, remaining + (sourceSizes[indexToEdit] ?? 0));
  const compressed = sourceBytes(source, encode, available);
  for (const [index, module] of modules.entries()) {
    const stream = streams.get(keys[index])!;
    replaceContent(stream, index === indexToEdit ? compressed : stream.content.subarray(module.offset));
    module.offsetField.fill(0);
  }
  let rewrittenDirectory = directoryBytes.subarray(0, directoryLength);
  if (!editing) {
    const moduleKey = moduleStream(change.name);
    const folded = foldStorageName(change.name);
    if (foldStorageName(name) === folded || foldStorageName('ThisDocument') === folded || streams.has(moduleKey) ||
        storage.FullPaths.some((path) => relativeName(path.replace(/\/$/, '')) === moduleKey) ||
        modules.some((module) => foldStorageName(module.name) === folded)) {
      throw new Error('The VBA project already uses that module or stream name.');
    }
    const originalProject = projectStream!.content;
    const projectText = decode(originalProject);
    const roundTrip = encode(projectText);
    const header = /^ID="\{[0-9A-F-]+\}"\r\n(?:(?:Document|Module|Class|BaseClass)=[^\r\n]+\r\n)*/i.exec(projectText)?.[0];
    if (!header || roundTrip.length !== originalProject.length || roundTrip.some((byte, index) => byte !== originalProject[index])) {
      throw new Error('The VBA project has a module list Quire cannot update safely.');
    }
    const encodedName = encode(change.name);
    replaceContent(projectStream!, encode(header + 'Module=' + change.name + '\r\n' + projectText.slice(header.length)));
    const map = vbaNameMap([...modules, { name: change.name, encodedName }]);
    const existingMap = streams.get('PROJECTWM');
    if (existingMap) {
      const original = vbaNameMap(modules);
      if (existingMap.size !== original.length || original.some((byte, index) => byte !== existingMap.content[index])) {
        throw new Error('The VBA project has a module name map Quire cannot update safely.');
      }
      replaceContent(existingMap, map);
    } else CFB.utils.cfb_add(storage, 'PROJECTwm', map);
    CFB.utils.cfb_add(storage, 'VBA/' + change.name, compressed);
    rewrittenDirectory = appendModule(vbaModuleBytes(change.name, encodedName, true));
  }
  replaceContent(directory, compressVba(rewrittenDirectory));
  replaceContent(cache, Uint8Array.of(0xcc, 0x61, 0xff, 0xff, 0, cache.content[5], cache.content[6]));
  for (let index = storage.FullPaths.length - 1; index > 0; index -= 1) {
    if (storage.FileIndex[index].type === 2 && performanceStream.test(relativeName(storage.FullPaths[index]))) {
      storage.FullPaths.splice(index, 1);
      storage.FileIndex.splice(index, 1);
    }
  }
  const result = writeStorage(storage);
  return { ...readProject(result), project: result };
}

self.addEventListener('message', ({ data }: MessageEvent<VbaRequest>) => {
  try {
    if (!data.project && data.change?.kind !== 'add') throw new Error('The VBA project is missing.');
    const result = data.project ? readProject(data.project, data.change) : createProject(data.change as VbaAdd);
    self.postMessage(result, result.project ? [result.project] : []);
  } catch (error) {
    const detail = error instanceof Error ? error.message : '';
    self.postMessage({ error: detail.startsWith('The VBA') || detail.startsWith('VBA code page') ? detail
      : 'The VBA project could not be read. Its original bytes are still available in macro-enabled Word exports.' } satisfies VbaResponse);
  }
});
