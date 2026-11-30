import { CFB } from 'xlsx';

type Bytes = Uint8Array<ArrayBuffer>;
export type ProtectWordRequest = { file: Blob; password: string };
export type ProtectWordResult = { kind: 'protected'; bytes: ArrayBuffer } | { kind: 'failed' };

const blockSize = 16;
const digestSize = 64;
const keySize = 32;
const spinCount = 100_000;
const segmentSize = 4096;
const sha512 = 'SHA-512';
const aes = 'AES-CBC';

// MS-OFFCRYPTO Agile password and data integrity block keys.
const verifierBlock = new Uint8Array([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
const verifierHashBlock = new Uint8Array([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
const packageKeyBlock = new Uint8Array([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);
const hmacKeyBlock = new Uint8Array([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]);
const hmacValueBlock = new Uint8Array([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]);

function join(...parts: Bytes[]): Bytes {
  const bytes = new Uint8Array(parts.reduce((sum, part) => sum + part.byteLength, 0));
  let offset = 0;
  for (const part of parts) {
    bytes.set(part, offset);
    offset += part.byteLength;
  }
  return bytes;
}

function words(...values: number[]): Bytes {
  const bytes = new Uint8Array(4 * values.length);
  const view = new DataView(bytes.buffer);
  values.forEach((value, index) => view.setUint32(index * 4, value, true));
  return bytes;
}

function utf16(value: string): Bytes {
  const bytes = new Uint8Array(value.length * 2);
  const view = new DataView(bytes.buffer);
  for (let i = 0; i < value.length; i += 1) view.setUint16(i * 2, value.charCodeAt(i), true);
  return bytes;
}

function lpUnicode(value: string): Bytes {
  const bytes = utf16(value);
  return join(words(bytes.length), bytes, new Uint8Array((4 - bytes.length % 4) % 4));
}

async function hash(bytes: Bytes): Promise<Bytes> {
  return new Uint8Array(await crypto.subtle.digest(sha512, bytes));
}

async function importAesKey(bytes: Bytes): Promise<CryptoKey> {
  return crypto.subtle.importKey('raw', bytes, aes, false, ['encrypt']);
}

async function iv(salt: Bytes, derivation: Bytes): Promise<Bytes> {
  return (await hash(join(salt, derivation))).subarray(0, blockSize);
}

async function encrypt(bytes: Bytes, cipher: CryptoKey, vector: Bytes): Promise<Bytes> {
  // Office uses block-aligned zero padding. Web Crypto adds a PKCS#7 block
  // after that aligned input. CBC leaves the preceding ciphertext intact.
  const padding = (blockSize - bytes.length % blockSize) % blockSize;
  const input = padding ? join(bytes, new Uint8Array(padding)) : bytes;
  const encrypted = await crypto.subtle.encrypt({ name: aes, iv: vector }, cipher, input);
  return new Uint8Array(encrypted, 0, input.byteLength);
}

async function passwordSeed(password: string, salt: Bytes): Promise<Bytes> {
  let seed = await hash(join(salt, utf16(password)));
  const buffer = new Uint8Array(4 + digestSize);
  const count = new DataView(buffer.buffer);
  for (let i = 0; i < spinCount; i += 1) {
    count.setUint32(0, i, true);
    buffer.set(seed, 4);
    seed = await hash(buffer);
  }
  return seed;
}

function base64(bytes: Bytes): string {
  return btoa(String.fromCharCode(...bytes));
}

function dataSpaces(storage: ReturnType<typeof CFB.utils.cfb_new>): void {
  const root = '\u0006DataSpaces/';
  const space = 'StrongEncryptionDataSpace';
  const transform = 'StrongEncryptionTransform';
  const version = words(1, 1, 1);
  const map = join(words(1, 0), lpUnicode('EncryptedPackage'), lpUnicode(space));
  const transformId = lpUnicode('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}');
  CFB.utils.cfb_add(storage, root + 'Version', join(lpUnicode('Microsoft.Container.DataSpaces'), version));
  CFB.utils.cfb_add(storage, root + 'DataSpaceMap', join(words(8, 1, 4 + map.length), map));
  CFB.utils.cfb_add(storage, root + 'DataSpaceInfo/' + space, join(words(8, 1), lpUnicode(transform)));
  // Word fills the Agile transform's legacy encryption descriptor with zeros
  // and declares the active cipher in EncryptionInfo instead.
  CFB.utils.cfb_add(storage, root + 'TransformInfo/' + transform + '/\u0006Primary', join(
    words(8 + transformId.length, 1), transformId, lpUnicode('Microsoft.Container.EncryptionTransform'), version,
    words(0, 0, 0, 4),
  ));
}

async function protect(file: Blob, password: string): Promise<ArrayBuffer> {
  const source = new Uint8Array(await file.arrayBuffer());
  const packageSalt = crypto.getRandomValues(new Uint8Array(blockSize));
  const passwordSalt = crypto.getRandomValues(new Uint8Array(blockSize));
  const packageKey = crypto.getRandomValues(new Uint8Array(keySize));
  const verifier = crypto.getRandomValues(new Uint8Array(blockSize));
  const authenticationKey = crypto.getRandomValues(new Uint8Array(digestSize));
  const packageCipher = await importAesKey(packageKey);
  const seed = await passwordSeed(password, passwordSalt);
  const wrap = async (block: Bytes, value: Bytes): Promise<string> => {
    const derived = (await hash(join(seed, block))).subarray(0, keySize);
    return base64(await encrypt(value, await importAesKey(derived), passwordSalt));
  };

  const ciphertext = new Uint8Array(8 + Math.ceil(source.length / blockSize) * blockSize);
  new DataView(ciphertext.buffer).setBigUint64(0, BigInt(source.length), true);
  for (let offset = 0; offset < source.length; offset += segmentSize) {
    const vector = await iv(packageSalt, words(offset / segmentSize));
    ciphertext.set(await encrypt(source.subarray(offset, offset + segmentSize), packageCipher, vector), 8 + offset);
  }
  const hmac = await crypto.subtle.importKey('raw', authenticationKey, { name: 'HMAC', hash: sha512 }, false, ['sign']);
  const code = new Uint8Array(await crypto.subtle.sign('HMAC', hmac, ciphertext));
  const [verifierInput, verifierHash, encryptedKey] = await Promise.all([
    wrap(verifierBlock, verifier), wrap(verifierHashBlock, await hash(verifier)), wrap(packageKeyBlock, packageKey),
  ]);
  const encryptedHmacKey = base64(await encrypt(authenticationKey, packageCipher, await iv(packageSalt, hmacKeyBlock)));
  const encryptedHmacValue = base64(await encrypt(code, packageCipher, await iv(packageSalt, hmacValueBlock)));
  const schema = 'http://schemas.microsoft.com/office/2006/encryption';
  const passwordSchema = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password';
  const settings = 'saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<encryption xmlns="${schema}" xmlns:p="${passwordSchema}">` +
    `<keyData ${settings} saltValue="${base64(packageSalt)}"/>` +
    `<dataIntegrity encryptedHmacKey="${encryptedHmacKey}" encryptedHmacValue="${encryptedHmacValue}"/>` +
    `<keyEncryptors><keyEncryptor uri="${passwordSchema}"><p:encryptedKey ${settings} spinCount="${spinCount}" ` +
    `saltValue="${base64(passwordSalt)}" encryptedVerifierHashInput="${verifierInput}" encryptedVerifierHashValue="${verifierHash}" ` +
    `encryptedKeyValue="${encryptedKey}"/></keyEncryptor></keyEncryptors></encryption>`;
  const storage = CFB.utils.cfb_new();
  dataSpaces(storage);
  CFB.utils.cfb_add(storage, 'EncryptionInfo', join(words(0x00040004, 0x40), new TextEncoder().encode(xml)));
  CFB.utils.cfb_add(storage, 'EncryptedPackage', ciphertext);
  return Uint8Array.from(CFB.write(storage, { type: 'array' })).buffer;
}

const worker = self as unknown as {
  onmessage: ((event: MessageEvent<ProtectWordRequest>) => void) | null;
  postMessage: (response: ProtectWordResult, transfers?: Transferable[]) => void;
};

worker.onmessage = async ({ data: { file, password } }) => {
  try {
    const bytes = await protect(file, password);
    worker.postMessage({ kind: 'protected', bytes }, [bytes]);
  } catch {
    worker.postMessage({ kind: 'failed' });
  }
};
