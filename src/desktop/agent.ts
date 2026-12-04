/**
 * The way in for AI agents on this computer.
 *
 * Each time DATUM Desktop starts it writes a new random key to agent.json in
 * its folder, which only this user can read. `datum mcp` (the MCP server that
 * Copilot, Claude and other agents start) reads the key and asks DATUM
 * Desktop to run requests in a presentation open in PowerPoint, where the
 * DATUM pane carries them out. Web pages can't do the same: they can't read
 * the file, and requests that carry an Origin header are refused.
 */
import { randomBytes, timingSafeEqual, X509Certificate } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { request } from 'node:https';
import { join } from 'node:path';
import { appDir } from './paths.ts';
import type { AgentOp, OpenDeck } from './protocol.ts';

/** What agent.json holds. */
interface AgentKey {
  port: number;
  key: string;
  pid: number;
}

const keyFile = () => join(appDir(), 'agent.json');
const certFile = () => join(appDir(), 'cert', 'localhost.crt');

/** A new random agent key. */
export function newAgentKey(): string {
  return randomBytes(32).toString('hex');
}

/**
 * Publishes the agent key of this run of DATUM Desktop.
 *
 * Args:
 *   port: The port DATUM Desktop listens on.
 *   key: From `newAgentKey`.
 */
export function writeAgentKey(port: number, key: string): void {
  mkdirSync(appDir(), { recursive: true });
  writeFileSync(keyFile(), JSON.stringify({ port, key, pid: process.pid } satisfies AgentKey), { mode: 0o600 });
}

/** Removes the agent key, if this process wrote it. */
export function removeAgentKey(): void {
  try {
    if (readKey()?.pid === process.pid) rmSync(keyFile());
  } catch {
    // Already gone.
  }
}

/** Whether an Authorization header carries the key (compared in constant time). */
export function hasKey(header: string | undefined, key: string): boolean {
  const given = Buffer.from(header ?? '');
  const wanted = Buffer.from(`Bearer ${key}`);
  return given.length === wanted.length && timingSafeEqual(given, wanted);
}

function readKey(): AgentKey | null {
  try {
    return existsSync(keyFile()) ? (JSON.parse(readFileSync(keyFile(), 'utf8')) as AgentKey) : null;
  } catch {
    return null;
  }
}

/** DATUM Desktop isn't running (or isn't installed), so nothing is open to work on. */
export class NoDesktop extends Error {}

/**
 * Asks DATUM Desktop to run an agent request in PowerPoint.
 *
 * Args:
 *   op: The operation, or `decks` for the open presentations.
 *   args: Its arguments.
 *   deck: The presentation (path, URL or file name); default: the one used last.
 *
 * Returns:
 *   The answer.
 *
 * Raises:
 *   NoDesktop: DATUM Desktop isn't running.
 *   Error: The request failed; the message says why.
 */
export function askDesktop(op: AgentOp, args: Record<string, unknown>, deck?: string): Promise<unknown>;
export function askDesktop(op: 'decks'): Promise<OpenDeck[]>;
export function askDesktop(op: AgentOp | 'decks', args: Record<string, unknown> = {}, deck?: string): Promise<unknown> {
  const k = readKey();
  if (!k || !existsSync(certFile())) return Promise.reject(new NoDesktop('DATUM Desktop is not running.'));
  // Only DATUM Desktop's own certificate is accepted, checked before the key is sent.
  const pem = readFileSync(certFile());
  const pinned = new X509Certificate(pem).fingerprint256;
  const body = JSON.stringify({ op, args, deck });
  return new Promise((resolve, reject) => {
    const req = request(
      {
        host: '127.0.0.1',
        port: k.port,
        method: 'POST',
        path: '/api/agent',
        headers: { host: `localhost:${k.port}`, authorization: `Bearer ${k.key}`, 'content-type': 'application/json', 'content-length': Buffer.byteLength(body) },
        servername: 'localhost',
        ca: pem,
        checkServerIdentity: (_host, cert) => (cert.fingerprint256 === pinned ? undefined : new Error('Another program answered in place of DATUM Desktop.')),
        timeout: 90_000,
      },
      (res) => {
        let text = '';
        res.setEncoding('utf8');
        res.on('data', (c) => (text += c));
        res.on('end', () => {
          let data: { result?: unknown; error?: string } = {};
          try {
            data = JSON.parse(text);
          } catch {
            // Reported below.
          }
          if (res.statusCode === 200) resolve(data.result);
          else if (res.statusCode === 403) reject(new NoDesktop('DATUM Desktop refused the request: restart it (datum install) to get a new agent key.'));
          else reject(new Error(data.error ?? `DATUM Desktop answered ${res.statusCode}`));
        });
      },
    );
    req.on('timeout', () => req.destroy(new Error('DATUM Desktop did not answer in time.')));
    req.on('error', (e: NodeJS.ErrnoException) => reject(e.code === 'ECONNREFUSED' ? new NoDesktop('DATUM Desktop is not running.') : e));
    req.end(body);
  });
}
