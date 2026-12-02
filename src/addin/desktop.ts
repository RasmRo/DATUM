/**
 * Connection to DATUM Desktop (src/desktop/server.ts) when it serves this
 * task pane. Without it (hosted add-in, playground) `connectDesktop` returns
 * null and the pane falls back to file pickers and the clipboard.
 */
import type { ChartSpec } from '../core/types.ts';
import type { LinkRef } from '../data/links.ts';
import type { Table } from '../data/table.ts';
import type { DesktopEvent } from '../desktop/protocol.ts';
import { toBase64 } from './office.ts';

/** A live connection to DATUM Desktop. */
export interface Desktop {
  version: string;
  /** Receives events (cells requested, new data, link status, charts sent from Excel), including any that arrived before the first listener. */
  on(fn: (e: DesktopEvent) => void): void;
  /** Runs after every (re)connection, e.g. to register links again. */
  onOpen(fn: () => void): void;
  /** PowerPoint: the links in this deck. */
  interest(links: LinkRef[]): Promise<void>;
  /** Excel: current values of requested cells. */
  push(items: Array<{ key: string; table: Table }>): Promise<void>;
  /** PowerPoint: the user is working in this window. */
  active(): void;
  /** Excel: insert a chart in the PowerPoint window used last. */
  send(spec: ChartSpec): Promise<void>;
  /** Opens a linked workbook in Excel. */
  open(source: string, doc: string): Promise<void>;
  /** Saves a new workbook next to the deck (optionally opening it); returns its path. */
  exportBook(doc: string, name: string, bytes: Uint8Array, open: boolean): Promise<string>;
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
    send: async (spec) => void (await post('/api/send', { spec })),
    open: async (source, d) => void (await post('/api/open', { source, doc: d })),
    exportBook: async (d, name, bytes, open) => (await post('/api/export', { doc: d, name, data: toBase64(bytes), open })).path,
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
