const chunkCapacity = 4096;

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
        if (cursor === end) throw invalid();
        for (let bit = 0; bit < 8 && cursor < end; bit += 1) {
          if (count >= chunkCapacity) throw invalid();
          if (!(flags & (1 << bit))) {
            chunk[count++] = bytes[cursor++];
            continue;
          }
          if (!count || cursor + 2 > end) throw invalid();
          const token = bytes[cursor++] | (bytes[cursor++] << 8);
          const lengthBits = 16 - Math.max(4, Math.ceil(Math.log2(count)));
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
