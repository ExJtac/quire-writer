type ElementBounds = { id: number; start: number; end: number };

const codecs = new Map([
  ['V_VP8', 'vp8'], ['V_VP9', 'vp9'], ['V_AV1', 'av01'], ['A_OPUS', 'opus'], ['A_VORBIS', 'vorbis'],
]);

function readElement(bytes: Uint8Array, offset: number, limit: number): ElementBounds | undefined {
  if (offset >= limit || !bytes[offset]) return;
  const idSize = Math.clz32(bytes[offset]) - 23;
  if (idSize > 4 || offset + idSize >= limit) return;
  let id = 0;
  for (let i = 0; i < idSize; i++) id = id * 256 + bytes[offset + i];

  const sizeOffset = offset + idSize;
  if (!bytes[sizeOffset]) return;
  const width = Math.clz32(bytes[sizeOffset]) - 23;
  const start = sizeOffset + width;
  if (start > limit) return;
  const mask = 0xff >>> width;
  let size = bytes[sizeOffset] & mask;
  let unknownSize = size === mask;
  for (let i = sizeOffset + 1; i < start; i++) {
    size = size * 256 + bytes[i];
    unknownSize &&= bytes[i] === 0xff;
  }
  if (unknownSize) return { id, start, end: limit };
  if (size > limit - start) return;
  return { id, start, end: start + size };
}

function* children(bytes: Uint8Array, start: number, end: number): Generator<ElementBounds> {
  for (let offset = start; offset < end;) {
    const element = readElement(bytes, offset, end);
    if (!element) return;
    yield element;
    offset = element.end;
  }
}

function findChild(bytes: Uint8Array, start: number, end: number, id: number): ElementBounds | undefined {
  for (const child of children(bytes, start, end)) {
    if (child.id === id) return child;
  }
}

export function webmSourceType(buffer: ArrayBuffer): string | undefined {
  const bytes = new Uint8Array(buffer);
  const segment = findChild(bytes, 0, bytes.length, 0x18538067);
  if (!segment) return;
  const tracks = findChild(bytes, segment.start, segment.end, 0x1654ae6b);
  if (!tracks) return;
  const supported = new Set<string>();
  const decode = new TextDecoder();
  for (const track of children(bytes, tracks.start, tracks.end)) {
    if (track.id !== 0xae) continue;
    const entry = findChild(bytes, track.start, track.end, 0x86);
    if (!entry || entry.end - entry.start > 32) return;
    const codec = decode.decode(bytes.subarray(entry.start, entry.end));
    const name = codecs.get(codec);
    if (name) supported.add(name);
    else if (codec.startsWith('A_') || codec.startsWith('V_')) return;
  }
  if (supported.size) return `video/webm; codecs="${[...supported].join(',')}"`;
}
