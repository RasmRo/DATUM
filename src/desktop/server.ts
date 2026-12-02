/**
 * DATUM Desktop: a small HTTPS server on this computer (127.0.0.1 only) that
 * serves the task pane and connects DATUM in Excel with DATUM in PowerPoint.
 *
 * Office add-ins run in separate, sandboxed web views: they can't talk to each
 * other or open files by path. This server is the go-between, doing what
 * think-cell does with in-process add-ins:
 *   - Excel sends linked cells as you type; PowerPoint redraws the charts.
 *   - Linked workbooks are found by path and watched, so saving a workbook
 *     updates PowerPoint even when DATUM isn't open in Excel. No file picker.
 *   - "Send to PowerPoint" in Excel inserts a chart into the deck in use.
 *
 * It only answers same-origin requests from its own pages (checked with the
 * Host, Origin and Sec-Fetch-Site headers) and never listens on the network.
 */
import { spawn } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { createServer, type Server } from 'node:https';
import { homedir } from 'node:os';
import { dirname, extname, join, normalize, sep } from 'node:path';
import type { ChartSpec } from '../core/types.ts';
import type { LinkRef } from '../data/links.ts';
import type { Table } from '../data/table.ts';
import type { CertPair } from './cert.ts';
import { Hub, safeLocal } from './hub.ts';
import { DESKTOP_ID, renderManifest } from './manifest.ts';
import { resolveSource } from './paths.ts';
import type { DesktopEvent } from './protocol.ts';

/** Default port ("DATUM" on a phone keypad). */
export const DEFAULT_PORT = 32886;

/** Files DATUM reads and opens: spreadsheets only. */
const SHEETS = /\.(xlsx|xlsm|csv|tsv|txt)$/i;

/** Options for `startServer`. */
export interface ServerOptions {
  port: number;
  /** Folder with the task pane files (taskpane.html, ...). */
  root: string;
  tls: CertPair;
  version: string;
  /** Manifest template (src/addin/manifest.xml), served as /manifest.xml. */
  manifest?: string;
  /** Opens a file in its default app; replaceable for tests. */
  open?: (path: string) => void;
  log?: (line: string) => void;
}

/** A running DATUM Desktop. */
export interface Running {
  hub: Hub;
  close(): Promise<void>;
}

class HttpError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

const TYPES: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.xml': 'application/xml',
  '.map': 'application/json',
};

/**
 * Starts DATUM Desktop on 127.0.0.1 (and ::1 where available).
 *
 * Args:
 *   opts: Port, files, certificate and version.
 *
 * Returns:
 *   The hub and a function that stops the server.
 */
export async function startServer(opts: ServerOptions): Promise<Running> {
  const hub = new Hub(opts.log);
  const open = opts.open ?? openFile;
  const hosts = new Set([`localhost:${opts.port}`, `127.0.0.1:${opts.port}`, `[::1]:${opts.port}`]);

  const handler = (req: IncomingMessage, res: ServerResponse) => {
    handle(req, res).catch((e: Error) => {
      if (!res.headersSent) json(res, e instanceof HttpError ? e.status : 500, { error: e.message });
      else res.end();
    });
  };

  async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const url = new URL(req.url ?? '/', 'https://localhost');
    if (!url.pathname.startsWith('/api/')) return serveFile(res, url.pathname);
    if (!trusted(req)) throw new HttpError(403, 'Forbidden');
    const route = `${req.method} ${url.pathname}`;
    if (route === 'GET /api/status') {
      return json(res, 200, { app: 'DATUM Desktop', version: opts.version, pid: process.pid, platform: process.platform, excel: hub.count('excel'), powerpoint: hub.count('powerpoint') });
    }
    if (route === 'GET /api/events') return events(req, res, url);
    if (req.method !== 'POST') throw new HttpError(404, 'Not found');
    const b = await readBody(req);
    switch (url.pathname) {
      case '/api/interest':
        hub.interest(String(b.client), Array.isArray(b.links) ? (b.links as LinkRef[]) : []);
        return json(res, 200, { ok: true });
      case '/api/data':
        hub.data(String(b.client), Array.isArray(b.items) ? (b.items as Array<{ key: string; table: Table }>) : []);
        return json(res, 200, { ok: true });
      case '/api/active':
        hub.active(String(b.client));
        return json(res, 200, { ok: true });
      case '/api/send':
        if (!b.spec || typeof b.spec !== 'object') throw new HttpError(400, 'spec missing');
        if (!hub.send(b.spec as ChartSpec)) throw new HttpError(409, 'Open DATUM in PowerPoint first (Home › DATUM › Charts).');
        return json(res, 200, { ok: true });
      case '/api/open': {
        const path = resolveSource(String(b.source ?? ''), String(b.doc ?? ''));
        if (!path || !SHEETS.test(path)) throw new HttpError(404, `Can't find ${String(b.source)} on this computer.`);
        open(path);
        return json(res, 200, { path });
      }
      case '/api/export': {
        const path = exportPath(String(b.doc ?? ''), String(b.name ?? 'chart.xlsx'));
        writeFileSync(path, Buffer.from(String(b.data ?? ''), 'base64'));
        if (b.open) open(path);
        return json(res, 200, { path });
      }
      default:
        throw new HttpError(404, 'Not found');
    }
  }

  /** Same-origin requests from DATUM's own pages only. */
  function trusted(req: IncomingMessage): boolean {
    if (!hosts.has(req.headers.host ?? '')) return false;
    const origin = req.headers.origin;
    if (origin && ![...hosts].some((h) => origin === `https://${h}`)) return false;
    const site = req.headers['sec-fetch-site'];
    return !site || site === 'same-origin' || site === 'none';
  }

  function events(req: IncomingMessage, res: ServerResponse, url: URL): void {
    const role = url.searchParams.get('role');
    if (role !== 'excel' && role !== 'powerpoint') throw new HttpError(400, 'role must be excel or powerpoint');
    const id = url.searchParams.get('client') || randomUUID();
    res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache', Connection: 'keep-alive' });
    res.write(': connected\n\n');
    const send = (e: DesktopEvent) => res.write(`data: ${JSON.stringify(e)}\n\n`);
    hub.connect(id, role, url.searchParams.get('doc') ?? '', send);
    const ping = setInterval(() => res.write(': ping\n\n'), 25_000);
    req.on('close', () => {
      clearInterval(ping);
      hub.disconnect(id, send);
    });
  }

  function serveFile(res: ServerResponse, pathname: string): void {
    if (pathname === '/manifest.xml' && opts.manifest) {
      res.writeHead(200, { 'Content-Type': TYPES['.xml'], 'Content-Disposition': 'attachment; filename="datum-desktop-manifest.xml"' });
      res.end(renderManifest(opts.manifest, `https://localhost:${opts.port}/`, opts.version, DESKTOP_ID));
      return;
    }
    const root = normalize(opts.root);
    const file = normalize(join(root, decodeURIComponent(pathname).replace(/^[/\\]+/, '') || 'index.html'));
    if (!file.startsWith(root.endsWith(sep) ? root : root + sep) || !isFile(file)) {
      res.writeHead(404, { 'Content-Type': 'text/plain' }).end('Not found');
      return;
    }
    res.writeHead(200, { 'Content-Type': TYPES[extname(file)] ?? 'application/octet-stream', 'Cache-Control': 'no-cache', 'X-Content-Type-Options': 'nosniff' });
    res.end(readFileSync(file));
  }

  const servers: Server[] = [];
  const listen = (host: string) =>
    new Promise<void>((resolve, reject) => {
      const s = createServer({ key: opts.tls.key, cert: opts.tls.cert }, handler);
      s.once('error', reject);
      s.listen(opts.port, host, () => {
        servers.push(s);
        resolve();
      });
    });
  await listen('127.0.0.1');
  // "localhost" may resolve to ::1 first; serve it too where IPv6 exists.
  await listen('::1').catch(() => undefined);
  opts.log?.(`DATUM Desktop ${opts.version} on https://localhost:${opts.port}/`);
  return {
    hub,
    close: async () => {
      hub.close();
      await Promise.all(
        servers.map(
          (s) =>
            new Promise<void>((resolve) => {
              s.close(() => resolve());
              s.closeAllConnections();
            }),
        ),
      );
    },
  };
}

async function readBody(req: IncomingMessage): Promise<Record<string, unknown>> {
  if (!/^application\/json/i.test(req.headers['content-type'] ?? '')) throw new HttpError(415, 'Expected JSON');
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of req as AsyncIterable<Buffer>) {
    size += chunk.length;
    if (size > 16 * 1024 * 1024) throw new HttpError(413, 'Request too large');
    chunks.push(chunk);
  }
  try {
    return JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}');
  } catch {
    throw new HttpError(400, 'Invalid JSON');
  }
}

function json(res: ServerResponse, status: number, body: unknown): void {
  res.writeHead(status, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
  res.end(JSON.stringify(body));
}

function isFile(path: string): boolean {
  try {
    return statSync(path).isFile();
  } catch {
    return false;
  }
}

/**
 * Where "Edit in Excel" saves a chart's data: next to the deck when it is on
 * this computer, else in Documents/DATUM. Never overwrites a file.
 */
function exportPath(doc: string, name: string): string {
  const deck = safeLocal(doc);
  const dir = deck && existsSync(dirname(deck)) ? dirname(deck) : join(homedir(), 'Documents', 'DATUM');
  mkdirSync(dir, { recursive: true });
  const clean = name.replace(/[<>:"/\\|?*\u0000-\u001f]/g, '').trim().slice(0, 120) || 'chart.xlsx';
  const ext = /\.(xlsx|csv)$/i.test(clean) ? extname(clean) : '.xlsx';
  const stem = clean.slice(0, clean.length - (extname(clean) === ext ? ext.length : 0));
  let path = join(dir, stem + ext);
  for (let i = 2; existsSync(path); i++) path = join(dir, `${stem} (${i})${ext}`);
  return path;
}

/** Opens a file in its default app (Excel for workbooks). */
export function openFile(path: string): void {
  const [cmd, args] = process.platform === 'win32' ? ['explorer.exe', [path]] : process.platform === 'darwin' ? ['open', [path]] : ['xdg-open', [path]];
  spawn(cmd, args, { detached: true, stdio: 'ignore', windowsHide: true })
    .on('error', () => undefined)
    .unref();
}
