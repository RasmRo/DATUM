/**
 * The link registry of DATUM Desktop: which decks need which cells, which
 * workbooks are open in Excel, and which saved files to watch. It relays
 * cell values from Excel (live) or from saved files to PowerPoint. No HTTP
 * here (see server.ts), so it is tested directly.
 */
import { randomUUID } from 'node:crypto';
import { readFileSync, unwatchFile, watchFile } from 'node:fs';
import { isAbsolute, normalize } from 'node:path';
import type { ChartSpec } from '../core/types.ts';
import { linkKey, type LinkRef, sameBook } from '../data/links.ts';
import { readTable } from '../data/source.ts';
import type { Table } from '../data/table.ts';
import { localPath, resolveSource } from './paths.ts';
import { AGENT_OPS, type AgentOp, type CellRequest, type DesktopEvent, type LinkStatus, type OpenDeck } from './protocol.ts';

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
  /** Excel: where those cells are (`Sheet1!B2:F6`), by link key. */
  where: Map<string, string>;
  /** When the user last worked in this window. */
  used: number;
}

/** A presentation's links as last registered, kept across restarts (see `Hub.connections`). */
export interface KnownDeck {
  /** The presentation's path or URL. */
  deck: string;
  links: LinkRef[];
  /** When it was last open with DATUM (ISO time). */
  seen: string;
}

/** Where the hub keeps the presentations' links between runs. */
export interface DeckMemory {
  read(): KnownDeck[];
  write(decks: KnownDeck[]): void;
}

/** One chart in a presentation fed by a workbook's cells. */
export interface Connection {
  /** The presentation's path or URL. */
  deck: string;
  /** Whether it is open in PowerPoint with DATUM now. */
  open: boolean;
  /** When it was last open with DATUM (ISO time). */
  seen: string;
  name?: string;
  sheet?: string;
  range?: string;
  chart?: LinkRef['chart'];
}

/** How long a chart sent from Excel waits for PowerPoint to open. */
const SEND_WAIT = 15 * 60_000;

/** How long an agent request may take in PowerPoint (redrawing many charts is slow). */
const AGENT_TIMEOUT = 60_000;

/** An agent request that failed; `status` is the HTTP status to answer with. */
export class AgentError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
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
  /** Data waiting for its workbook to open in Excel with DATUM, by workbook path. */
  private readonly places = new Map<string, Array<Extract<DesktopEvent, { type: 'place' }>>>();
  /** A chart sent from Excel while no PowerPoint window had DATUM open. */
  private waiting: { spec: ChartSpec; at: number } | null = null;
  /** Agent requests waiting for PowerPoint's answer, by request id. */
  private readonly pending = new Map<string, { client: string; done: (error: string | null, result?: unknown) => void }>();
  private readonly log: (line: string) => void;
  /** Presentations' links, by presentation (open or not). */
  private readonly known = new Map<string, KnownDeck>();
  private readonly memory?: DeckMemory;

  constructor(log: (line: string) => void = () => {}, memory?: DeckMemory) {
    this.log = log;
    this.memory = memory;
    try {
      for (const d of memory?.read() ?? []) if (d?.deck && Array.isArray(d.links)) this.known.set(d.deck, d);
    } catch {
      // A damaged file: start over.
    }
  }

  /**
   * The charts that use a workbook's cells, in every presentation DATUM has
   * seen (open or not), for Excel's list of connections.
   *
   * Args:
   *   book: The workbook's path or URL.
   */
  connections(book: string): Connection[] {
    const local = safeLocal(book);
    const open = new Set(this.list('powerpoint').map((c) => c.doc));
    return [...this.known.values()].flatMap((d) =>
      d.links
        .filter((l) => {
          const path = resolveSource(l.source, d.deck);
          return (local && path && samePath(path, local)) || sameBook(l.source, book);
        })
        .map((l) => ({ deck: d.deck, open: open.has(d.deck), seen: d.seen, name: l.name, sheet: l.sheet, range: l.range, chart: l.chart })),
    );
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
    this.clients.set(id, { id, role, doc, local: safeLocal(doc), send, links: old?.links ?? [], cells: old?.cells ?? new Map(), where: old?.where ?? new Map(), used: Date.now() });
    this.log(`${role} connected: ${doc || '(unsaved)'}`);
    if (role === 'powerpoint' && this.waiting) {
      if (Date.now() - this.waiting.at < SEND_WAIT) send({ type: 'insert', spec: this.waiting.spec });
      this.waiting = null;
    }
    if (role === 'excel') {
      const excel = this.clients.get(id)!;
      this.sendInterest(excel);
      this.sendStatus();
      for (const [path, waiting] of this.places) {
        if (!excel.local || !samePath(path, excel.local)) continue;
        waiting.forEach((e) => excel.send(e));
        this.places.delete(path);
      }
    }
  }

  /** Removes a pane, unless it has reconnected in the meantime (`send` differs). */
  disconnect(id: string, send?: (e: DesktopEvent) => void): void {
    const c = this.clients.get(id);
    if (!c || (send && c.send !== send)) return;
    this.clients.delete(id);
    for (const p of this.pending.values()) if (p.client === id) p.done('PowerPoint closed the presentation before answering.');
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
    this.remember(pp.doc, refs);
    this.rewatch();
    for (const link of pp.links) {
      const excel = this.excelFor(link);
      const table = excel?.cells.get(link.key);
      if (table) pp.send({ type: 'data', source: link.source, key: link.key, table, live: true, ...at(excel!, link.key) });
      else if (!excel && link.path) this.readFile(pp, link);
    }
    this.sendStatus(pp);
    this.list('excel').forEach((e) => this.sendInterest(e));
  }

  /** Excel sent cell values: forwards them to every deck linked to those cells. */
  data(id: string, items: Array<{ key: string; table: Table; address?: string }>): void {
    const excel = this.get(id, 'excel');
    if (!excel) return;
    for (const { key, table, address } of items) {
      excel.cells.set(key, table);
      if (typeof address === 'string') excel.where.set(key, address);
      for (const pp of this.list('powerpoint')) {
        for (const link of pp.links) {
          if (link.key === key && this.excelFor(link) === excel) pp.send({ type: 'data', source: link.source, key, table, live: true, ...at(excel, key) });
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
   * Hands a chart to the PowerPoint window used last, where the user clicks
   * where it goes (or updates the chart already linked to the same cells).
   *
   * Returns:
   *   `queued` when no PowerPoint window has DATUM open: the chart goes to
   *   the first one that opens within 15 minutes.
   */
  send(spec: ChartSpec): 'sent' | 'queued' {
    const target = this.byUse()[0];
    if (!target) {
      this.waiting = { spec, at: Date.now() };
      return 'queued';
    }
    target.send({ type: 'insert', spec });
    return 'sent';
  }

  /**
   * Puts a chart's data into a workbook: right away if the workbook is open
   * in Excel with DATUM, else as soon as it is.
   *
   * Args:
   *   path: The workbook's local path.
   *   name: Name for the new cells, e.g. `DATUM_c_1a2b`.
   *   table: The data.
   *   title: Chart title, written above the cells.
   *
   * Returns:
   *   True when Excel got the data now.
   */
  place(path: string, name: string, table: Table, title?: string): boolean {
    const event = { type: 'place' as const, name, table, title };
    const excel = this.list('excel').find((e) => e.local && samePath(path, e.local));
    if (excel) excel.send(event);
    else this.places.set(path, [...(this.places.get(path) ?? []).filter((e) => e.name !== name), event]);
    return Boolean(excel);
  }

  /** Tells every PowerPoint window that a chart was copied in Excel (it adopts it when pasted). */
  copied(id: string): void {
    for (const pp of this.list('powerpoint')) pp.send({ type: 'copied', id });
  }

  /**
   * Puts new values into linked cells, when their workbook is open in Excel
   * with DATUM. The change comes back to PowerPoint like any edit in Excel.
   *
   * Args:
   *   source: The workbook, as the link names it.
   *   name: The cells' name.
   *   table: The values.
   *
   * Returns:
   *   False when the workbook isn't open in Excel with DATUM.
   */
  write(source: string, name: string, table: Table): boolean {
    const excel = this.list('excel').find((e) => e.doc && sameBook(source, e.doc));
    excel?.send({ type: 'write', name, table });
    return Boolean(excel);
  }

  /** Tells every PowerPoint window that linked cells no longer feed charts (or do again: `relink`). */
  unlink(source: string, name: string, relink = false): void {
    for (const pp of this.list('powerpoint')) pp.send({ type: 'unlink', source, name, ...(relink && { relink }) });
  }

  /** The presentations open in PowerPoint with DATUM, the one used last first. */
  decks(): OpenDeck[] {
    return this.byUse().map((c, i) => ({ doc: c.doc, path: c.local, current: i === 0 }));
  }

  /**
   * Runs an AI agent's request in PowerPoint and waits for the answer.
   *
   * Args:
   *   op: What to do (see `AgentOp`).
   *   args: Its arguments.
   *   deck: The presentation: a path, URL or file name. Default: the one used last.
   *
   * Returns:
   *   PowerPoint's answer.
   *
   * Raises:
   *   AgentError: No such presentation is open, PowerPoint failed or took too long.
   */
  agent(op: string, args: Record<string, unknown>, deck?: string): Promise<unknown> {
    if (!AGENT_OPS.includes(op as AgentOp)) return Promise.reject(new AgentError(400, `Unknown operation: ${op}`));
    const target = this.deckFor(deck);
    if (!target) {
      const open = this.decks().map((d) => d.doc || '(unsaved)');
      const why = deck ? `${deck} is not open in PowerPoint with DATUM.` : 'No presentation is open in PowerPoint with DATUM.';
      return Promise.reject(new AgentError(404, open.length ? `${why} Open: ${open.join(', ')}.` : `${why} Open it and click DATUM once.`));
    }
    const id = randomUUID();
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => done('PowerPoint did not answer in time. Is a dialog open in PowerPoint?'), AGENT_TIMEOUT);
      const done = (error: string | null, result?: unknown) => {
        clearTimeout(timer);
        this.pending.delete(id);
        if (error === null) resolve(result);
        else reject(new AgentError(error.startsWith('PowerPoint did not') ? 504 : 422, error));
      };
      this.pending.set(id, { client: target.id, done });
      this.log(`agent: ${op} in ${target.doc || '(unsaved)'}`);
      target.send({ type: 'agent', id, op: op as AgentOp, args });
    });
  }

  /** PowerPoint answered an agent request (from the pane that got it only). */
  reply(client: string, id: string, result: unknown, error?: string): void {
    const p = this.pending.get(id);
    if (p?.client === client) p.done(error ?? null, result);
  }

  /** Stops watching files. */
  close(): void {
    for (const p of this.pending.values()) p.done('DATUM Desktop is shutting down.');
    this.watched.forEach((p) => unwatchFile(p));
    this.watched.clear();
    this.timers.forEach((t) => clearTimeout(t));
  }

  /** Keeps a saved presentation's links for `connections`. */
  private remember(deck: string, refs: LinkRef[]): void {
    if (!deck) return;
    const links = refs
      .filter((r) => typeof r?.source === 'string')
      .map((r) => ({ source: r.source, name: r.name, sheet: r.sheet, range: r.range, ...(r.chart && { chart: r.chart }) }));
    if (!links.length && !this.known.has(deck)) return;
    if (links.length) this.known.set(deck, { deck, links, seen: new Date().toISOString() });
    else this.known.delete(deck);
    try {
      this.memory?.write([...this.known.values()]);
    } catch (e) {
      this.log(`could not save the list of links: ${(e as Error).message}`);
    }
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

  /** PowerPoint windows, the one used last first. */
  private byUse(): Client[] {
    return this.list('powerpoint').sort((a, b) => b.used - a.used);
  }

  /** The PowerPoint window with a presentation: by path, else by file name; the one used last without. */
  private deckFor(deck?: string): Client | undefined {
    const all = this.byUse();
    if (!deck) return all[0];
    const name = (p: string) => {
      const last = p.split(/[\\/]/).pop() ?? '';
      try {
        return decodeURIComponent(last).toLowerCase();
      } catch {
        return last.toLowerCase();
      }
    };
    return all.find((c) => c.local && isAbsolute(deck) && samePath(c.local, deck)) ?? all.find((c) => c.doc && name(c.doc) === name(deck));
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

/** Where Excel last said a link's cells are, as an event field. */
function at(excel: Client, key: string): { address?: string } {
  const address = excel.where.get(key);
  return address ? { address } : {};
}

/** The local path of a document Office reports (path or URL), or null. */
export function safeLocal(doc: string): string | null {
  try {
    return localPath(doc);
  } catch {
    return null;
  }
}
