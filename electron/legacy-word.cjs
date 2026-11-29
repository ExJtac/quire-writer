const { execFile } = require('node:child_process');
const { mkdir, mkdtemp, readFile, rm, stat, writeFile } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { isAbsolute, join } = require('node:path');
const { pathToFileURL } = require('node:url');
const { promisify } = require('node:util');

const execute = promisify(execFile);
const maxSize = 128 * 1024 * 1024;
const compoundFile = Buffer.from('d0cf11e0a1b11ae1', 'hex');
const zip = Buffer.from('504b0304', 'hex');
const formats = {
  doc: { signature: compoundFile, filter: 'MS Word 97', target: 'docx' },
  docx: { signature: zip, filter: 'Office Open XML Text', target: 'doc' },
  dot: { signature: compoundFile, filter: 'MS Word 97 Vorlage', target: 'dotx' },
  dotx: { signature: zip, filter: 'Office Open XML Text Template', target: 'dot' },
};
const conversionProfile = `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
  <item oor:path="/org.openoffice.Office.Common/Security/Scripting">
    <prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop>
    <prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>
    <prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop>
  </item>
</oor:items>
`;

function officeCandidates() {
  const configured = process.env.QUIRE_LIBREOFFICE_EXE;
  if (configured) {
    if (!isAbsolute(configured)) throw new Error('QUIRE_LIBREOFFICE_EXE must be an absolute executable path.');
    return [configured];
  }
  if (process.platform === 'win32') {
    const roots = [process.env.ProgramW6432, process.env.ProgramFiles, process.env['ProgramFiles(x86)']];
    return [...new Set(roots.filter(Boolean))].map((root) => join(root, 'LibreOffice', 'program', 'soffice.com'));
  }
  if (process.platform === 'darwin') return ['/Applications/LibreOffice.app/Contents/MacOS/soffice', 'soffice'];
  return ['libreoffice', 'soffice'];
}

async function runOffice(args) {
  for (const command of officeCandidates()) {
    try {
      await execute(command, args, { timeout: 45_000, killSignal: 'SIGKILL', maxBuffer: 256 * 1024, windowsHide: true });
      return;
    } catch (error) {
      if (error.code === 'ENOENT') continue;
      if (error.killed) throw new Error('LibreOffice did not finish converting the Word document in time.');
      throw new Error('LibreOffice could not convert this Word document.');
    }
  }
  throw new Error('Word 97–2003 conversion needs LibreOffice. Install LibreOffice or set QUIRE_LIBREOFFICE_EXE to its executable.');
}

async function convertLegacyWord(bytes, from) {
  const source = formats[from];
  const to = source.target;
  if (!(bytes instanceof ArrayBuffer) || bytes.byteLength > maxSize ||
      !Buffer.from(bytes).subarray(0, source.signature.length).equals(source.signature)) {
    throw new Error(`Legacy conversion requires a readable .${from} file of 128 MB or less.`);
  }

  const directory = await mkdtemp(join(tmpdir(), 'quire-word-'));
  try {
    const profile = join(directory, 'profile');
    const outputDirectory = join(directory, 'output');
    await mkdir(join(profile, 'user'), { recursive: true });
    await mkdir(outputDirectory);
    await writeFile(join(profile, 'user', 'registrymodifications.xcu'), conversionProfile, { flag: 'wx' });
    const input = join(directory, 'document.' + from);
    await writeFile(input, Buffer.from(bytes), { flag: 'wx' });

    await runOffice([
      '-env:UserInstallation=' + pathToFileURL(profile).href,
      '--headless', '--nologo', '--nodefault', '--nofirststartwizard', '--norestore',
      '--infilter=' + source.filter,
      '--convert-to', to + ':' + formats[to].filter, '--outdir', outputDirectory, input,
    ]);
    const output = join(outputDirectory, 'document.' + to);
    const info = await stat(output).catch(() => undefined);
    if (!info?.isFile() || info.size > maxSize) {
      throw new Error('LibreOffice did not produce a readable Word file within the 128 MB limit.');
    }
    const result = await readFile(output);
    if (!result.subarray(0, formats[to].signature.length).equals(formats[to].signature)) {
      throw new Error('LibreOffice returned an unexpected file format.');
    }
    return Uint8Array.from(result).buffer;
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}

module.exports = { convertLegacyWord };
