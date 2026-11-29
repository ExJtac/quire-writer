import { randomUUID } from 'node:crypto';
import { rename, rm, writeFile } from 'node:fs/promises';

export async function replaceFile(destination, data) {
  const temporary = destination + '.' + randomUUID() + '.tmp';
  try {
    await writeFile(temporary, data, { mode: 0o600, flag: 'wx', flush: true });
    await rename(temporary, destination);
  } catch (error) {
    await rm(temporary, { force: true }).catch(console.error);
    throw error;
  }
}
