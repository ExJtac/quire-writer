const chunkCapacity = 4096;
export const vbaProjectLimit = 16 * 1024 * 1024;
const copyLengthBits = (written: number) => 16 - Math.max(4, Math.ceil(Math.log2(written)));

/** Reads the compressed container used by VBA directory and source streams. */
export function decompressVba(bytes: Uint8Array, maximum: number): Uint8Array {
  const invalid = () => new Error('The VBA compressed stream is damaged.');
  if (bytes[0] !== 1) throw invalid();
  const pieces: Uint8Array[] = [];
  let cursor = 1;
  let total = 0;
  while (cursor < bytes.length) {
    const start = cursor;
    if (start + 2 > bytes.length) throw invalid();
    const header = bytes[cursor++] | (bytes[cursor++] << 8);
    const end = start + (header & 0x0fff) + 3;
    if ((header & 0x7000) !== 0x3000 || end > bytes.length) throw invalid();
    let part: Uint8Array;
    if (!(header & 0x8000)) {
      if (end - cursor !== chunkCapacity) throw invalid();
      part = bytes.subarray(cursor, end);
    } else {
      const chunk = new Uint8Array(chunkCapacity);
      let count = 0;
      while (cursor < end) {
        const flags = bytes[cursor++];
        if (cursor === end) {
          // Some Word projects append an unused zero flag after a complete final sequence.
          if (flags !== 0 || !count || end !== bytes.length) throw invalid();
          break;
        }
        for (let bit = 0; bit < 8 && cursor < end; bit += 1) {
          if (count >= chunkCapacity) throw invalid();
          if (!(flags & (1 << bit))) {
            chunk[count++] = bytes[cursor++];
            continue;
          }
          if (!count || cursor + 2 > end) throw invalid();
          const token = bytes[cursor++] | (bytes[cursor++] << 8);
          const lengthBits = copyLengthBits(count);
          const length = (token & ((1 << lengthBits) - 1)) + 3;
          const distance = (token >>> lengthBits) + 1;
          if (distance > count || count + length > chunkCapacity) throw invalid();
          for (let i = 0; i < length; i += 1) {
            chunk[count] = chunk[count - distance];
            count += 1;
          }
        }
      }
      part = chunk.subarray(0, count);
    }
    cursor = end;
    total += part.length;
    if (total > maximum) throw new Error('The expanded VBA stream exceeds the inspection limit.');
    pieces.push(part);
  }
  const output = new Uint8Array(total);
  let at = 0;
  for (const part of pieces) {
    output.set(part, at);
    at += part.length;
  }
  return output;
}

function compressChunk(raw: Uint8Array): Uint8Array {
  const tokens = new Uint8Array(chunkCapacity);
  const previous = new Map<number, number>();
  const keyAt = (at: number) => (raw[at] << 16) | (raw[at + 1] << 8) | raw[at + 2];
  let at = 0;
  let size = 0;
  while (at < raw.length && size < chunkCapacity) {
    const flags = size++;
    for (let bit = 0; bit < 8 && at < raw.length; bit += 1) {
      const match = at + 2 < raw.length ? previous.get(keyAt(at)) : undefined;
      let length = 0;
      if (match !== undefined) {
        const bits = copyLengthBits(at);
        const limit = Math.min(raw.length - at, (1 << bits) + 2);
        length = 3;
        while (length < limit && raw[match + length] === raw[at + length]) length += 1;
        if (size + 2 > chunkCapacity) break;
        const token = ((at - match - 1) << bits) | (length - 3);
        tokens[flags] |= 1 << bit;
        tokens[size++] = token & 255;
        tokens[size++] = token >>> 8;
      } else {
        if (size === chunkCapacity) break;
        tokens[size++] = raw[at];
      }
      const end = at + (length || 1);
      for (; at < end && at + 2 < raw.length; at += 1) previous.set(keyAt(at), at);
      at = end;
    }
  }
  if (at === raw.length) {
    const chunk = new Uint8Array(size + 2);
    new DataView(chunk.buffer).setUint16(0, 0xb000 | (size - 1), true);
    chunk.set(tokens.subarray(0, size), 2);
    return chunk;
  }
  // MS-OVBA raw chunks always contain 4096 bytes, including padding in the final chunk.
  const chunk = new Uint8Array(chunkCapacity + 2);
  new DataView(chunk.buffer).setUint16(0, 0x3fff, true);
  chunk.set(raw, 2);
  return chunk;
}

export function compressVba(bytes: Uint8Array): Uint8Array {
  const chunks: Uint8Array[] = [];
  let size = 1;
  for (let start = 0; start < bytes.length; start += chunkCapacity) {
    const chunk = compressChunk(bytes.subarray(start, start + chunkCapacity));
    chunks.push(chunk);
    size += chunk.length;
  }
  const result = new Uint8Array(size);
  result[0] = 1;
  let start = 1;
  for (const chunk of chunks) {
    result.set(chunk, start);
    start += chunk.length;
  }
  return result;
}
