/**
 * The link registry of DATUM Desktop: which decks need which cells, which
 * workbooks are open in Excel, and which saved files to watch. It relays
 * cell values from Excel (live) or from saved files to PowerPoint. No HTTP
 * here (see server.ts), so it is tested directly.
 */
import { readFileSync, unwatchFile, watchFile } from 'node:fs';
import { normalize } from 'node:path';
import type { ChartSpec } from '../core/types.ts';
import { linkKey, type LinkRef, sameBook } from '../data/links.ts';
import { readTable } from '../data/source.ts';
import type { Table } from '../data/table.ts';
import { localPath, resolveSource } from './paths.ts';
import type { CellRequest, DesktopEvent, LinkStatus } from './protocol.ts';

/** Which Office app a task pane runs in. */
export type Role = 'excel' | 'powerpoint';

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

/** The local path of a document Office reports (path or URL), or null. */
export function safeLocal(doc: string): string | null {
  try {
    return localPath(doc);
  } catch {
    return null;
  }
}
