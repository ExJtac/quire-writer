import * as codepages from 'xlsx/dist/cpexcel';

// The SheetJS browser build exports the decoder at module level.
const { utils } = codepages as unknown as { utils: typeof codepages.cptable.utils };

type Decoder = (data: Uint8Array) => string;
export type VbaModuleRecord = {
  name: string; stream: string; offset: number; offsetField: Uint8Array;
  standard: boolean; readOnly: boolean; private: boolean;
};

const directoryError = () => new Error('The VBA project directory contains an unsupported or damaged record.');

class RecordReader {
  private readonly view: DataView;
  private offset = 0;

  constructor(private readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  get remainder(): Uint8Array { return this.bytes.subarray(this.offset); }
  peek(): number {
    if (this.offset + 2 > this.bytes.length) throw directoryError();
    return this.view.getUint16(this.offset, true);
  }
  word(): number {
    const result = this.peek();
    this.offset += 2;
    return result;
  }
  number(): number {
    if (this.offset + 4 > this.bytes.length) throw directoryError();
    const result = this.view.getUint32(this.offset, true);
    this.offset += 4;
    return result;
  }
  take(size: number): Uint8Array {
    if (size > this.bytes.length - this.offset) throw directoryError();
    const result = this.bytes.subarray(this.offset, this.offset + size);
    this.offset += size;
    return result;
  }
  val(): Uint8Array { return this.take(this.number()); }
  record(id: number, size?: number): Uint8Array {
    if (this.word() !== id) throw directoryError();
    const value = this.val();
    if (size !== undefined && value.length !== size) throw directoryError();
    return value;
  }
}

function decodeWord(bytes: Uint8Array): number { return new DataView(bytes.buffer, bytes.byteOffset, bytes.length).getUint16(0, true); }
function decodeNumber(bytes: Uint8Array): number { return new DataView(bytes.buffer, bytes.byteOffset, bytes.length).getUint32(0, true); }

function skipReferenceName(reader: RecordReader): void {
  reader.record(0x16);
  if (reader.peek() === 0x3e) reader.record(0x3e);
}

function skipReferences(reader: RecordReader): void {
  while (reader.peek() !== 0x0f) {
    if (reader.peek() === 0x16) skipReferenceName(reader);
    if (reader.peek() === 0x33) reader.record(0x33);
    const type = reader.word();
    // The reference's outer size is advisory. The constituent fields have their own lengths.
    reader.number();
    reader.val();
    if (type === 0x0d) {
      reader.take(6);
    } else if (type === 0x0e) {
      reader.val();
      reader.take(6);
    } else if (type === 0x2f) {
      reader.take(6);
      if (reader.peek() === 0x16) skipReferenceName(reader);
      if (reader.word() !== 0x30) throw directoryError();
      reader.number();
      reader.val();
      reader.take(26);
    } else throw directoryError();
  }
}

const unicode = new TextDecoder('utf-16le', { fatal: true });
function readModule(reader: RecordReader, decode: Decoder): VbaModuleRecord {
  const fallbackName = decode(reader.record(0x19));
  const name = reader.peek() === 0x47 ? unicode.decode(reader.record(0x47)) || fallbackName : fallbackName;
  const fallbackStream = decode(reader.record(0x1a));
  const stream = unicode.decode(reader.record(0x32)) || fallbackStream;
  reader.record(0x1c);
  reader.record(0x48);
  const offsetField = reader.record(0x31, 4);
  const offset = decodeNumber(offsetField);
  reader.record(0x1e, 4);
  reader.record(0x2c, 2);
  const type = reader.peek();
  if (type !== 0x21 && type !== 0x22) throw directoryError();
  reader.record(type, 0);
  const readOnly = reader.peek() === 0x25;
  if (readOnly) reader.record(0x25, 0);
  const isPrivate = reader.peek() === 0x28;
  if (isPrivate) reader.record(0x28, 0);
  reader.record(0x2b, 0);
  if (!name || !stream || /[\/\\\0]/u.test(stream) || stream === '.' || stream === '..') throw directoryError();
  return { name, stream, offset, offsetField, standard: type === 0x21, readOnly, private: isPrivate };
}

export function readVbaDirectory(bytes: Uint8Array) {
  const reader = new RecordReader(bytes);
  reader.record(0x01, 4);
  if (reader.peek() === 0x4a) reader.record(0x4a, 4);
  reader.record(0x02, 4);
  reader.record(0x14, 4);
  const codePage = decodeWord(reader.record(0x03, 2));
  if (!utils.hascp(codePage)) throw new Error('VBA code page ' + codePage + ' is unavailable for inspection.');
  const decode: Decoder = (data) => utils.decode(codePage, data);
  const encode = (source: string): Uint8Array => {
    try {
      const encoded = utils.encode(codePage, source, 'arr');
      if (typeof encoded !== 'string') {
        const data = Uint8Array.from(encoded);
        if (decode(data) === source) return data;
      }
    } catch {
      // Report a failed round trip consistently across the supported code pages.
    }
    throw new Error('VBA code page ' + codePage + ' cannot represent some characters in this source.');
  };
  const name = decode(reader.record(0x04));
  reader.record(0x05);
  reader.record(0x40);
  reader.record(0x06);
  reader.record(0x3d);
  reader.record(0x07, 4);
  reader.record(0x08, 4);
  reader.record(0x09, 4);
  reader.take(2); // PROJECTVERSION includes the minor version after its four-byte major version.
  if (reader.peek() === 0x0c) {
    reader.record(0x0c);
    reader.record(0x3c);
  }
  skipReferences(reader);
  const count = decodeWord(reader.record(0x0f, 2));
  reader.record(0x13, 2);
  const modules = Array.from({ length: count }, () => readModule(reader, decode));
  reader.record(0x10, 0);
  if (reader.remainder.length >= 4096 || reader.remainder.some(Boolean)) throw directoryError();
  return { name, decode, encode, modules, length: bytes.length - reader.remainder.length };
}
