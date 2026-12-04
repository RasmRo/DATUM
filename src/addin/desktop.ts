/**
 * Connection to DATUM Desktop (src/desktop/server.ts) when it serves this
 * task pane. Without it (hosted add-in, playground) `connectDesktop` returns
 * null and the pane falls back to file pickers and the clipboard.
 */
import type { ChartSpec, DataLink, DeepPartial, Theme } from '../core/types.ts';
import type { LinkRef } from '../data/links.ts';
import type { Table } from '../data/table.ts';
import type { Connection } from '../desktop/hub.ts';
import type { DesktopEvent } from '../desktop/protocol.ts';
import { toBase64 } from './office.ts';

/** A live connection to DATUM Desktop. */
export interface Desktop {
  version: string;
  /** The computer's number format (Windows' regional settings), when DATUM Desktop could read it. */
  region: { locale?: string; decimal?: string; thousands?: string };
  /** Receives events (cells requested, new data, link status, charts sent from Excel), including any that arrived before the first listener. */
  on(fn: (e: DesktopEvent) => void): void;
  /** Runs after every (re)connection, e.g. to register links again. */
  onOpen(fn: () => void): void;
  /** PowerPoint: the links in this deck. */
  interest(links: LinkRef[]): Promise<void>;
  /** Excel: current values (and address, `Sheet1!B2:F6`) of requested cells. */
  push(items: Array<{ key: string; table: Table; address?: string }>): Promise<void>;
  /** PowerPoint: the user is working in this window. */
  active(): void;
  /** Excel: a chart for the PowerPoint window used last; `queued` while PowerPoint has no DATUM open. */
  send(spec: ChartSpec): Promise<{ queued: boolean }>;
  /** Opens a linked workbook in Excel. */
  open(source: string, doc: string): Promise<void>;
  /** Saves a new workbook next to the deck (optionally opening it); returns its path. */
  exportBook(doc: string, name: string, bytes: Uint8Array, open: boolean): Promise<string>;
  /**
   * PowerPoint: puts a chart's data into the deck's workbook `book` as its own
   * block of cells named `name`, creating the workbook from `bytes` if it
   * doesn't exist yet (`created`). `placed` is false while the workbook is
   * still opening.
   */
  place(req: { doc: string; book: string; name: string; table: Table; bytes: Uint8Array; title?: string }): Promise<{ path: string; placed: boolean; created?: boolean }>;
  /** PowerPoint: the answer to an AI agent's request (`error` when it failed). */
  reply(id: string, result: unknown, error?: string): Promise<void>;
  /** Excel: puts a chart on the clipboard as PowerPoint shapes, ready for Ctrl+V in PowerPoint. */
  copy(spec: ChartSpec, theme: DeepPartial<Theme>): Promise<void>;
  /** PowerPoint: new values for a chart's linked cells; false when the workbook isn't open in Excel with DATUM. */
  write(link: DataLink, table: Table): Promise<boolean>;
  /** Excel: charts made from the cells named `name` drop their link (or get it back: `relink`). */
  unlink(name: string, relink?: boolean): Promise<void>;
  /** Excel: the charts in presentations (open or not) that use this workbook's cells. */
  connections(): Promise<Connection[]>;
  /**
   * PowerPoint on Windows: selects shapes inside a chart (Office.js can't),
   * e.g. all bars of a series; no names gets DATUM Desktop ready for it.
   * False when it couldn't.
   */
  select(req: { slide?: string; chart: string; names: string[] }): Promise<boolean>;
  /** The computer's fonts: installed in Windows, and Office's cloud fonts (Aptos, ...). */
  fonts(): Promise<{ installed: string[]; office: string[] }>;
}

/**
 * Connects to DATUM Desktop if it serves this page.
 *
 * Args:
 *   role: The Office app this pane runs in.
 *   doc: This document's path or URL (`Office.context.document.url`).
 *
 * Returns:
 *   The connection, or null when DATUM Desktop isn't there.
 */
export async function connectDesktop(role: 'excel' | 'powerpoint', doc: string): Promise<Desktop | null> {
  const status = await fetch('/api/status', { cache: 'no-store', signal: AbortSignal.timeout(2000) })
    .then((r) => (r.ok ? r.json() : null))
    .catch(() => null);
  if (status?.app !== 'DATUM Desktop') return null;

  const client = crypto.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(36).slice(2)}`;
  const listeners: Array<(e: DesktopEvent) => void> = [];
  const openers: Array<() => void> = [];
  // DATUM Desktop sends Excel its list of linked cells as soon as it connects,
  // usually before the pane has registered a listener: hold events until then.
  let held: DesktopEvent[] | null = [];
  const events = new EventSource(`/api/events?${new URLSearchParams({ role, client, doc })}`);
  events.onmessage = (m) => {
    const e = JSON.parse(m.data) as DesktopEvent;
    if (held) held.push(e);
    else listeners.forEach((fn) => fn(e));
  };
  events.onopen = () => openers.forEach((fn) => fn());

  const post = async (path: string, body: object) => {
    const r = await fetch(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ client, ...body }) });
    const data = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(data.error ?? `DATUM Desktop answered ${r.status}`);
    return data;
  };
  return {
    version: status.version,
    region: status.region ?? {},
    on: (fn) => {
      listeners.push(fn);
      // Deliver held events once the listeners added in this task are all in place.
      if (held)
        setTimeout(() => {
          const backlog = held ?? [];
          held = null;
          backlog.forEach((e) => listeners.forEach((l) => l(e)));
        });
    },
    onOpen: (fn) => void openers.push(fn),
    interest: async (links) => void (await post('/api/interest', { links })),
    push: async (items) => void (await post('/api/data', { items })),
    active: () => void post('/api/active', {}).catch(() => undefined),
    send: async (spec) => ({ queued: Boolean((await post('/api/send', { spec })).queued) }),
    open: async (source, d) => void (await post('/api/open', { source, doc: d })),
    exportBook: async (d, name, bytes, open) => (await post('/api/export', { doc: d, name, data: toBase64(bytes), open })).path,
    place: async ({ bytes, ...rest }) => await post('/api/place', { ...rest, data: toBase64(bytes) }),
    reply: async (id, result, error) => void (await post('/api/agent-reply', { id, result, error })),
    copy: async (spec, theme) => void (await post('/api/copy', { spec, theme })),
    write: async (link, table) => Boolean((await post('/api/write', { source: link.source, name: link.name, table })).written),
    unlink: async (name, relink) => void (await post('/api/unlink', { source: doc, name, relink })),
    select: async (req) =>
      post('/api/select', { doc, ...req }).then(
        () => true,
        () => false,
      ),
    fonts: async () => {
      const r = await fetch('/api/fonts', { cache: 'no-store' });
      const f = r.ok ? await r.json() : {};
      return { installed: f.installed ?? [], office: f.office ?? [] };
    },
    connections: async () => {
      const r = await fetch(`/api/connections?${new URLSearchParams({ book: doc })}`, { cache: 'no-store' });
      return r.ok ? ((await r.json()).connections ?? []) : [];
    },
  };
}

/**
 * Loads DATUM whenever this document opens from now on (shared runtime), so
 * links stay live even while the task pane is closed.
 */
export function autoload(): void {
  if (Office.context.requirements.isSetSupported('SharedRuntime', '1.1')) {
    Office.addin.setStartupBehavior(Office.StartupBehavior.load).catch(() => undefined);
  }
}
