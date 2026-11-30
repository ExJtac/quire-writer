import { spawn, type ChildProcess } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { once } from 'node:events';
import { createServer, type AddressInfo, type Socket } from 'node:net';

type Mail = { recipients: string[]; raw: string };

export async function startEmailFixture(receipts: string, origin: string) {
  const received: Mail[] = [];
  const sockets = new Set<Socket>();
  const smtp = createServer((socket) => {
    sockets.add(socket);
    socket.once('close', () => sockets.delete(socket));
    socket.on('error', () => {});
    socket.setEncoding('utf8');
    socket.write('220 quire.test ESMTP\r\n');
    let buffer = '';
    let content: string[] | undefined;
    let recipients: string[] = [];
    socket.on('data', (chunk: string) => {
      buffer += chunk;
      for (let end = buffer.indexOf('\r\n'); end >= 0; end = buffer.indexOf('\r\n')) {
        const line = buffer.slice(0, end);
        buffer = buffer.slice(end + 2);
        if (content) {
          if (line === '.') {
            received.push({ recipients, raw: content.join('\r\n') });
            content = undefined;
            socket.write('250 Message accepted\r\n');
          } else content.push(line.startsWith('..') ? line.slice(1) : line);
        } else if (/^(EHLO|HELO)\s/.test(line)) {
          socket.write('250 quire.test\r\n');
        } else if (/^MAIL FROM:/i.test(line)) {
          recipients = [];
          socket.write('250 Sender accepted\r\n');
        } else if (/^RCPT TO:/i.test(line)) {
          const address = /<([^>]+)>/.exec(line)?.[1] ?? '';
          if (address === 'refused@example.test') socket.write('550 Recipient rejected\r\n');
          else {
            recipients.push(address);
            socket.write('250 Recipient accepted\r\n');
          }
        } else if (line === 'DATA') {
          content = [];
          socket.write('354 End with period\r\n');
        } else if (line === 'QUIT') socket.end('221 Bye\r\n');
        else socket.write('250 OK\r\n');
      }
    });
  });
  smtp.listen(0, '127.0.0.1');
  await once(smtp, 'listening');
  const token = randomBytes(32).toString('hex');
  let child: ChildProcess | undefined;
  let endpoint = '';
  async function stopRelay() {
    if (!child || child.exitCode !== null || child.signalCode !== null) return;
    const exited = once(child, 'exit');
    child.kill();
    await exited;
  }
  async function restart() {
    await stopRelay();
    endpoint = await new Promise((ready, failed) => {
      const worker = child = spawn(process.execPath, ['scripts/email-relay.mjs'], {
        env: { ...process.env, QUIRE_MAIL_TOKEN: token, QUIRE_MAIL_PORT: '0', QUIRE_MAIL_ORIGINS: origin,
          QUIRE_MAIL_RECEIPTS: receipts, QUIRE_SMTP_HOST: '127.0.0.1', QUIRE_SMTP_PORT: String((smtp.address() as AddressInfo).port),
          QUIRE_SMTP_FROM: 'sender@example.test', QUIRE_SMTP_USER: '', QUIRE_SMTP_PASSWORD: '' },
        stdio: ['ignore', 'pipe', 'pipe'],
      });
      let stdout = '';
      let stderr = '';
      const timeout = setTimeout(() => {
        worker.kill();
        failed(new Error('Email fixture relay could not start.\n' + stderr));
      }, 10_000);
      worker.stderr!.on('data', (chunk) => { stderr += String(chunk); });
      worker.stdout!.on('data', (chunk) => {
        stdout += String(chunk);
        const url = /Quire email relay listening on (http:\/\/127\.0\.0\.1:\d+\/send)\r?\n/.exec(stdout)?.[1];
        if (url) { clearTimeout(timeout); ready(url); }
      });
      worker.once('error', (error) => { clearTimeout(timeout); failed(error); });
      worker.once('exit', (code) => { clearTimeout(timeout); failed(new Error('Email relay exited with code ' + code + '.\n' + stderr)); });
    });
    return endpoint;
  }
  async function close() {
    try { await stopRelay(); } finally {
      for (const socket of sockets) socket.destroy();
      await new Promise<void>((done) => smtp.close(() => done()));
    }
  }
  try {
    await restart();
    return { get endpoint() { return endpoint; }, token, received, restart, close };
  } catch (error) {
    await close();
    throw error;
  }
}
