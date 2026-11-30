import assert from 'node:assert/strict';
import { readFile, writeFile } from 'node:fs/promises';

const root = new URL('../node_modules/@bwip-js/browser/', import.meta.url);
const { version } = JSON.parse(await readFile(new URL('package.json', root), 'utf8'));
assert.equal(version, '4.11.4', 'Recheck the Japan Post checksum fix when upgrading BWIP-JS.');

const path = new URL('dist/bwipp.mjs', root);
const source = await readFile(path, 'utf8');
const start = source.indexOf('function bwipp_japanpost() {');
const end = source.indexOf('} //bwipp_japanpost', start);
assert(start >= 0 && end > start, 'The Japan Post encoder could not be located.');
const japanPost = source.slice(start, end);
// Check values range from 0 through 18. At a sum divisible by 19, the
// generator otherwise puts the two-bar start code in the check digit slot.
const original = '$_.checksum = 19 - ($_.checksum % 19);';
const replacement = '$_.checksum = (19 - ($_.checksum % 19)) % 19;';
if (!japanPost.includes(replacement)) {
  assert.equal(japanPost.split(original).length, 2, 'The Japan Post checksum calculation changed.');
  await writeFile(path, source.slice(0, start) + japanPost.replace(original, replacement) + source.slice(end));
}
