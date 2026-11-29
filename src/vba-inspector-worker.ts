/// <reference lib="webworker" />
import { CFB } from 'xlsx';
import { decompressVba } from './vba-compression';
import { readVbaDirectory } from './vba-directory';
import type { VbaInventory, VbaModule, VbaResponse } from './vba-inspector';

declare const self: DedicatedWorkerGlobalScope;

function projectStreams(bytes: Uint8Array): Map<string, Uint8Array> {
  const signature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  if (bytes.length < 512 || !signature.every((byte, i) => bytes[i] === byte)) {
    throw new Error('The VBA project is not a readable compound file.');
  }
  const { FullPaths, FileIndex } = CFB.read(bytes, { type: 'array' }) as {
    FullPaths: string[];
    FileIndex: { type: number; content?: Uint8Array }[];
  };
  const root = FullPaths[0];
  if (!root?.endsWith('/') || FileIndex[0]?.type !== 5) throw new Error('The VBA project has an invalid storage directory.');
  const streams = new Map<string, Uint8Array>();
  for (const [index, entry] of FileIndex.entries()) {
    if (entry.type !== 2 || !entry.content) continue;
    const path = FullPaths[index];
    if (!path?.startsWith(root)) throw new Error('The VBA project has an invalid stream path.');
    const key = path.slice(root.length).toUpperCase();
    if (streams.has(key)) throw new Error('The VBA project has conflicting stream names.');
    streams.set(key, entry.content);
  }
  return streams;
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

function inspect(project: ArrayBuffer): VbaInventory {
  const streams = projectStreams(new Uint8Array(project));
  const directory = streams.get('VBA/DIR');
  if (!directory) throw new Error('The VBA project is missing its module directory.');
  const { name, decode, modules } = readVbaDirectory(decompressVba(directory, 2 * 1024 * 1024));
  const projectStream = streams.get('PROJECT');
  const { access, kinds } = projectMetadata(projectStream ? decode(projectStream) : '');
  if (access !== 'visible') return { name, access, modules: [] };

  let remaining = 8 * 1024 * 1024;
  const shown = modules.map((module): VbaModule => {
    const info = { name: module.name, kind: kinds.get(module.name.toUpperCase()) ?? (module.standard ? 'Standard module' : 'Object module'),
      readOnly: module.readOnly, private: module.private };
    const bytes = streams.get('VBA/' + module.stream.toUpperCase());
    if (!bytes || module.offset > bytes.length) return { ...info, error: 'The source stream for this module is missing or damaged.' };
    if (module.offset === bytes.length) return { ...info, source: '' };
    try {
      const source = decompressVba(bytes.subarray(module.offset), Math.min(remaining, 1024 * 1024));
      remaining -= source.length;
      return { ...info, source: decode(source) };
    } catch (error) {
      return { ...info, error: error instanceof Error ? error.message : 'This module could not be read.' };
    }
  });

  return { name, modules: shown, access };
}

self.addEventListener('message', ({ data }: MessageEvent<ArrayBuffer>) => {
  try {
    self.postMessage({ inventory: inspect(data) } satisfies VbaResponse);
  } catch (error) {
    const detail = error instanceof Error ? error.message : '';
    self.postMessage({ error: detail.startsWith('The VBA') || detail.startsWith('VBA code page') ? detail
      : 'The VBA project could not be read. Its original bytes are still available in macro-enabled Word exports.' } satisfies VbaResponse);
  }
});
