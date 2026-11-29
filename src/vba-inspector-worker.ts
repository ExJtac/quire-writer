/// <reference lib="webworker" />
import { CFB } from 'xlsx';
import { compressVba, decompressVba, vbaProjectLimit } from './vba-compression';
import { readVbaDirectory } from './vba-directory';
import type { VbaEdit, VbaModule, VbaRequest, VbaResponse, VbaResult } from './vba-inspector';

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

function replaceContent(stream: Stream, content: Uint8Array): void {
  stream.content = content;
  stream.size = content.length;
}

function readProject(project: ArrayBuffer, edit?: VbaEdit): VbaResult {
  const { storage, streams, relativeName } = openStorage(new Uint8Array(project));
  const directory = streams.get(directoryStream);
  if (!directory) throw new Error('The VBA project is missing its module directory.');
  const directoryBytes = decompressVba(directory.content, 2 * moduleLimit);
  const { name, decode, encode, modules, length: directoryLength } = readVbaDirectory(directoryBytes);
  const projectStream = streams.get('PROJECT');
  const { access, kinds } = projectMetadata(projectStream ? decode(projectStream.content) : '');
  if (access !== 'visible') {
    if (edit) throw new Error('The VBA project does not allow editing.');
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
  if (!edit) return { inventory };
  const selected = shown[edit.moduleIndex];
  if (!selected || selected.readOnly || selected.source === undefined) throw new Error('The VBA module is unavailable for editing.');
  if (edit.source.length > moduleLimit) throw new Error('The VBA module exceeds the 1 MB source limit.');
  const source = newline(edit.source);
  const before = newline(selected.source);
  if (source === before) return { inventory };
  const attributes = (text: string) => text.split('\r\n').filter((line) => /^\s*Attribute\s/i.test(line));
  if (JSON.stringify(attributes(source)) !== JSON.stringify(attributes(before))) {
    throw new Error('The VBA Attribute lines describe module and procedure metadata. Keep them unchanged.');
  }
  if (source.includes('\0')) throw new Error('The VBA source cannot contain NUL characters.');
  const keys = modules.map(({ stream }) => moduleStream(stream));
  if (shown.some((module) => module.source === undefined) || new Set(keys).size !== keys.length ||
      keys.some((key) => key === directoryStream || key === projectCache || performanceStream.test(key))) {
    throw new Error('The VBA project has unreadable or conflicting module streams and cannot be edited safely.');
  }
  const cache = streams.get(projectCache);
  if (!cache || cache.content.length < 7) throw new Error('The VBA project header is missing or damaged.');
  const encoded = encode(source);
  const available = Math.min(moduleLimit, remaining + sourceSizes[edit.moduleIndex]);
  if (encoded.length > available) throw new Error('The expanded VBA stream exceeds the inspection limit.');
  // Count possible padding in a final raw chunk against the expanded byte limits.
  const compressed = compressVba(encoded);
  decompressVba(compressed, available);
  for (const [index, module] of modules.entries()) {
    const stream = streams.get(keys[index])!;
    replaceContent(stream, index === edit.moduleIndex ? compressed : stream.content.subarray(module.offset));
    module.offsetField.fill(0);
  }
  replaceContent(directory, compressVba(directoryBytes.subarray(0, directoryLength)));
  replaceContent(cache, Uint8Array.of(0xcc, 0x61, 0xff, 0xff, 0, cache.content[5], cache.content[6]));
  for (let index = storage.FullPaths.length - 1; index > 0; index -= 1) {
    if (storage.FileIndex[index].type === 2 && performanceStream.test(relativeName(storage.FullPaths[index]))) {
      storage.FullPaths.splice(index, 1);
      storage.FileIndex.splice(index, 1);
    }
  }
  CFB.utils.cfb_gc(storage);
  orderStorageChildren(storage);
  const result = Uint8Array.from(CFB.write(storage, { type: 'array' })).buffer;
  if (result.byteLength > vbaProjectLimit) throw new Error('The VBA project exceeds the 16 MB editing limit.');
  shown[edit.moduleIndex] = { ...selected, source };
  return { inventory, project: result };
}

self.addEventListener('message', ({ data }: MessageEvent<VbaRequest>) => {
  try {
    const result = readProject(data.project, data.edit);
    self.postMessage(result, result.project ? [result.project] : []);
  } catch (error) {
    const detail = error instanceof Error ? error.message : '';
    self.postMessage({ error: detail.startsWith('The VBA') || detail.startsWith('VBA code page') ? detail
      : 'The VBA project could not be read. Its original bytes are still available in macro-enabled Word exports.' } satisfies VbaResponse);
  }
});
