import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { basename, join, resolve } from 'node:path';

const inputs = process.argv.slice(2);
assert(inputs.length, 'Pass one or more exported .docx or .docm paths after --.');
const output = resolve(process.env.QUIRE_EVIDENCE_DIR ?? 'test-results/rea');
await mkdir(output, { recursive: true });
const rea = process.env.REA_EXECUTABLE ?? 'rea';

for (const file of inputs) {
  const input = resolve(file);
  const args = ['inspect-artifact', input, '--json'];
  const command = /\.[cm]?js$/i.test(rea) ? process.execPath : rea;
  if (command === process.execPath) args.unshift(rea);
  const result = spawnSync(command, args, { encoding: 'utf8', timeout: 60_000, maxBuffer: 32 * 1024 * 1024 });
  if (result.error) throw result.error;
  assert.equal(result.status, 0, result.stderr);

  const evidence = JSON.parse(result.stdout);
  const sha256 = createHash('sha256').update(await readFile(input)).digest('hex');
  const destination = join(output, `${basename(input)}-${sha256.slice(0, 12)}.json`);
  await writeFile(destination, result.stdout);
  assert.equal(evidence.subject.identity.sha256, sha256);
  assert.equal(evidence.subject.identity.format, 'zip');
  const step = evidence.normalized_result.substeps.find(({ operation }) => operation === 'inventory_artifact');
  assert.equal(step?.status, 'completed', 'REA did not complete the artifact inventory.');
  const parts = new Map(step.evidence.normalized_result.occurrences.map((entry) => [entry.logical_path, entry]));
  for (const part of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml']) {
    assert.equal(parts.get(part)?.hash_status, 'verified', `Required Word part was missing or unverified: ${part}`);
  }
  const attachmentIndex = 'customXml/quire-attachments.xml';
  const media = [...parts.values()].filter(({ logical_path }) => /^customXml\/quire-media\/[^/]+\.bin$/.test(logical_path));
  if (parts.has(attachmentIndex) || media.length) {
    assert(media.length > 0, 'The Quire attachment index has no payloads.');
    for (const part of [attachmentIndex, 'customXml/_rels/quire-attachments.xml.rels']) {
      assert.equal(parts.get(part)?.hash_status, 'verified', `Quire attachment part was missing or unverified: ${part}`);
    }
    for (const entry of media) {
      assert.equal(entry.hash_status, 'verified', `Quire attachment payload was unverified: ${entry.logical_path}`);
    }
  }
  console.log(`Verified Word package ${input}\n  SHA-256 ${sha256}\n  Evidence ${destination}`);
}
