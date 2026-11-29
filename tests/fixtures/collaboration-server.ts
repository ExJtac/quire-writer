import { spawn, type ChildProcess } from 'node:child_process';
import { once } from 'node:events';

export type Server = { child: ChildProcess; address: string; diagnostics: () => string };

export function startServer(storage: string, port = 0): Promise<Server> {
  const child = spawn(process.execPath, ['scripts/serve-collaboration.mjs'], {
    env: { ...process.env, QUIRE_COLLAB_PORT: String(port), QUIRE_COLLAB_HOST: '127.0.0.1', QUIRE_COLLAB_STORAGE: storage },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  return new Promise((resolve, reject) => {
    let stdout = '';
    let stderr = '';
    const timeout = setTimeout(() => {
      child.kill();
      reject(new Error('Collaboration server could not start.\n' + stderr));
    }, 10_000);
    child.stderr!.on('data', (data) => { stderr += String(data); });
    child.stdout!.on('data', (data) => {
      stdout += String(data);
      const address = /Quire collaboration listening on (ws:\/\/127\.0\.0\.1:\d+)\r?\n/.exec(stdout)?.[1];
      if (!address) return;
      clearTimeout(timeout);
      resolve({ child, address, diagnostics: () => stderr });
    });
    child.once('error', (error) => {
      clearTimeout(timeout);
      reject(error);
    });
    child.once('exit', (code) => {
      clearTimeout(timeout);
      reject(new Error('Collaboration server exited with code ' + code + '.\n' + stderr));
    });
  });
}

export async function stopServer(server?: Server): Promise<void> {
  if (!server || server.child.exitCode !== null || server.child.signalCode !== null) return;
  const exit = once(server.child, 'exit');
  server.child.kill();
  await exit;
}
