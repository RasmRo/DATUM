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
import { existsSync, mkdirSync, readFileSync, statSync, unwatchFile, watchFile, writeFileSync } from 'node:fs';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { createServer, type Server } from 'node:https';
import { homedir } from 'node:os';
import { dirname, extname, join, normalize, sep } from 'node:path';
import type { ChartSpec } from '../core/types.ts';
import { linkKey, type LinkRef, sameBook } from '../data/links.ts';
import { readTable } from '../data/source.ts';
import type { Table } from '../data/table.ts';
import type { CertPair } from './cert.ts';
import { DESKTOP_ID, renderManifest } from './manifest.ts';
import { localPath, resolveSource } from './paths.ts';
import type { CellRequest, DesktopEvent, LinkStatus } from './protocol.ts';

/** Default port ("DATUM" on a phone keypad). */
export const DEFAULT_PORT = 32886;

/** Files DATUM reads and opens: spreadsheets only. */
const SHEETS = /\.(xlsx|xlsm|csv|tsv|txt)$/i;

type Role = 'excel' | 'powerpoint';

interface Link extends LinkRef {
  key: string;
  /** Local file, when found. */
  path: string | null;
  error?: string;
}

interface Client {
  id: string;
  role: Role;
  /** The document as Office reports it (path or URL). */
  doc: string;
  /** The document's local path, when known. */
  local: string | null;
  send: (event: DesktopEvent) => void;
  /** PowerPoint: links in the deck. */
  links: Link[];
  /** Excel: last values received, by link key. */
  cells: Map<string, Table>;
  /** When the user last worked in this window. */
  used: number;
}

const samePath = (a: string, b: string) => {
  const norm = (p: string) => normalize(p).replace(/\\/g, '/');
  return process.platform === 'linux' ? norm(a) === norm(b) : norm(a).toLowerCase() === norm(b).toLowerCase();
};

/**
 * The link registry: which decks need which cells, which workbooks are open
 * in Excel, and which files to watch. Independent of HTTP for testing.
 */
export class Hub {
  readonly clients = new Map<string, Client>();
  private readonly watched = new Set<string>();
  private readonly timers = new Map<string, ReturnType<typeof setTimeout>>();
  private readonly log: (line: string) => void;

  constructor(log: (line: string) => void = () => {}) {
    this.log = log;
  }

  /**
   * Registers a task pane.
   *
   * Args:
   *   id: Client id chosen by the pane (kept across reconnects).
   *   role: Which Office app the pane runs in.
   *   doc: The document's path or URL.
   *   send: Delivers events to the pane.
   */
  connect(id: string, role: Role, doc: string, send: (e: DesktopEvent) => void): void {
    const old = this.clients.get(id);
    this.clients.set(id, { id, role, doc, local: safeLocal(doc), send, links: old?.links ?? [], cells: old?.cells ?? new Map(), used: Date.now() });
    this.log(`${role} connected: ${doc || '(unsaved)'}`);
    if (role === 'excel') {
      this.sendInterest(this.clients.get(id)!);
      this.sendStatus();
    }
  }

  /** Removes a pane, unless it has reconnected in the meantime (`send` differs). */
  disconnect(id: string, send?: (e: DesktopEvent) => void): void {
    const c = this.clients.get(id);
    if (!c || (send && c.send !== send)) return;
    this.clients.delete(id);
    if (c.role === 'excel') this.sendStatus();
    else {
      this.rewatch();
      this.list('excel').forEach((e) => this.sendInterest(e));
    }
  }

  /**
   * PowerPoint registered the links in its deck: sends their current values
   * (from Excel if the workbook is open there, else from the saved file).
   */
  interest(id: string, refs: LinkRef[]): void {
    const pp = this.get(id, 'powerpoint');
    if (!pp) return;
    pp.links = refs
      .filter((r) => typeof r?.source === 'string')
      .map((r) => ({ source: r.source, name: r.name, sheet: r.sheet, range: r.range, key: linkKey(r), path: resolveSource(r.source, pp.doc) }));
    this.rewatch();
    for (const link of pp.links) {
      const excel = this.excelFor(link);
      const table = excel?.cells.get(link.key);
      if (table) pp.send({ type: 'data', source: link.source, key: link.key, table, live: true });
      else if (!excel && link.path) this.readFile(pp, link);
    }
    this.sendStatus(pp);
    this.list('excel').forEach((e) => this.sendInterest(e));
  }

  /** Excel sent cell values: forwards them to every deck linked to those cells. */
  data(id: string, items: Array<{ key: string; table: Table }>): void {
    const excel = this.get(id, 'excel');
    if (!excel) return;
    for (const { key, table } of items) {
      excel.cells.set(key, table);
      for (const pp of this.list('powerpoint')) {
        for (const link of pp.links) {
          if (link.key === key && this.excelFor(link) === excel) pp.send({ type: 'data', source: link.source, key, table, live: true });
        }
      }
    }
  }

  /** Marks a window as the one used last (target for "Send to PowerPoint"). */
  active(id: string): void {
    const c = this.clients.get(id);
    if (c) c.used = Date.now();
  }

  /**
   * Inserts a chart in the PowerPoint window used last.
   *
   * Returns:
   *   False when no PowerPoint window with DATUM is open.
   */
  send(spec: ChartSpec): boolean {
    const target = this.list('powerpoint').sort((a, b) => b.used - a.used)[0];
    target?.send({ type: 'insert', spec });
    return Boolean(target);
  }

  /** Stops watching files. */
  close(): void {
    this.watched.forEach((p) => unwatchFile(p));
    this.watched.clear();
    this.timers.forEach((t) => clearTimeout(t));
  }

  count(role: Role): number {
    return this.list(role).length;
  }

  private get(id: string, role: Role): Client | undefined {
    const c = this.clients.get(id);
    return c?.role === role ? c : undefined;
  }

  private list(role: Role): Client[] {
    return [...this.clients.values()].filter((c) => c.role === role);
  }

  /** The Excel window that has a link's workbook open. */
  private excelFor(link: Link): Client | undefined {
    return this.list('excel').find((e) => e.doc && (link.path && e.local ? samePath(link.path, e.local) : sameBook(link.source, e.doc)));
  }

  /** Tells an Excel window which of its cells PowerPoint needs. */
  private sendInterest(excel: Client): void {
    const cells = new Map<string, CellRequest>();
    for (const pp of this.list('powerpoint')) {
      for (const l of pp.links) if (this.excelFor(l) === excel) cells.set(l.key, { key: l.key, name: l.name, sheet: l.sheet, range: l.range });
    }
    excel.send({ type: 'interest', cells: [...cells.values()] });
  }

  private sendStatus(only?: Client): void {
    for (const pp of only ? [only] : this.list('powerpoint')) {
      const links: LinkStatus[] = pp.links.map((l) => ({ source: l.source, key: l.key, path: l.path, live: Boolean(this.excelFor(l)), error: l.error }));
      pp.send({ type: 'links', links });
    }
  }

  private readFile(pp: Client, link: Link): void {
    try {
      const table = readTable(readFileSync(link.path!), link.path!, link);
      link.error = undefined;
      pp.send({ type: 'data', source: link.source, key: link.key, table, live: false });
    } catch (e) {
      link.error = (e as Error).message;
    }
  }

  /** Watches the files of all registered links (polling works on network and cloud folders too). */
  private rewatch(): void {
    const wanted = new Set(this.list('powerpoint').flatMap((pp) => pp.links.map((l) => l.path).filter((p): p is string => Boolean(p))));
    for (const p of this.watched) {
      if (!wanted.has(p)) {
        unwatchFile(p);
        this.watched.delete(p);
      }
    }
    for (const p of wanted) {
      if (this.watched.has(p)) continue;
      this.watched.add(p);
      watchFile(p, { interval: 1000, persistent: false }, (now, before) => {
        if (now.mtimeMs !== before.mtimeMs) this.changed(p);
      });
    }
  }

  /** A watched file was saved: re-reads it for links whose workbook isn't open in Excel. */
  private changed(path: string): void {
    clearTimeout(this.timers.get(path));
    // Wait for Excel to finish writing; retry once if the file is still incomplete.
    const run = (retry: boolean) => {
      let failed = false;
      for (const pp of this.list('powerpoint')) {
        for (const link of pp.links) {
          if (link.path !== path || this.excelFor(link)) continue;
          this.readFile(pp, link);
          failed ||= Boolean(link.error);
        }
        this.sendStatus(pp);
      }
      if (failed && retry) this.timers.set(path, setTimeout(() => run(false), 1500));
    };
    this.timers.set(path, setTimeout(() => run(true), 400));
    this.log(`changed: ${path}`);
  }
}

function safeLocal(doc: string): string | null {
  try {
    return localPath(doc);
  } catch {
    return null;
  }
}

// ------------------------------------------------------------------- HTTP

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
