/**
 * Live Excel links in PowerPoint (with DATUM Desktop), like think-cell's
 * automatic updates and Data Links dialog.
 *
 * The deck's links are registered with DATUM Desktop, which sends new values
 * whenever the linked cells change in Excel or the workbook is saved. Charts
 * set to update automatically (the default) are redrawn in place at once;
 * the others wait in the link list with an "Update" button.
 */
import type { ChartSpec, DeepPartial, Theme } from '../core/types.ts';
import { type LinkRef, linkKey, sameData } from '../data/links.ts';
import { applyTable } from '../data/source.ts';
import type { Table } from '../data/table.ts';
import type { DesktopEvent, LinkStatus } from '../desktop/protocol.ts';
import { autoload, type Desktop } from './desktop.ts';
import { deckCharts, retagChart, rewriteCharts } from './office.ts';

/** Where a linked chart's data comes from right now. */
export type LinkState = 'live' | 'file' | 'missing' | 'error' | 'unknown';

/** A linked chart in the deck. */
export interface ChartLink {
  /** 1-based slide number. */
  slide: number;
  spec: ChartSpec;
  state: LinkState;
  /** New data waiting for "Update" (charts not updated automatically). */
  pending?: ChartSpec;
  /** The cells behind `pending`, to apply to an edited copy. */
  table?: Table;
  error?: string;
}

/** Hooks into the task pane. */
export interface LiveOptions {
  theme: () => DeepPartial<Theme>;
  /** True while the editor holds unsaved changes to this chart. */
  busy: (id: string) => boolean;
  /** Called after charts were redrawn or their status changed. */
  changed: (redrawn: ChartSpec[]) => void;
  status: (text: string, error?: boolean) => void;
}

const refOf = (s: ChartSpec): LinkRef => ({ source: s.data!.source, name: s.data!.name, sheet: s.data!.sheet, range: s.data!.range });

/** Keeps the deck's linked charts in step with Excel. */
export class LiveLinks {
  charts: ChartLink[] = [];
  private status = new Map<string, LinkStatus>();
  private registered = '';
  private queue: Promise<void> = Promise.resolve();
  private waiting = new Map<string, ChartSpec>();
  private timer = 0;
  private readonly desktop: Desktop;
  private readonly opts: LiveOptions;

  constructor(desktop: Desktop, opts: LiveOptions) {
    this.desktop = desktop;
    this.opts = opts;
    desktop.on((e) => this.handle(e));
    // After a reconnect DATUM Desktop has forgotten this deck's links.
    desktop.onOpen(() => {
      this.registered = '';
      void this.scan();
    });
  }

  /** Re-reads the deck's linked charts and registers new or removed links. */
  async scan(): Promise<void> {
    const linked = (await deckCharts().catch(() => [])).filter((c) => c.spec.data);
    this.charts = linked.map(({ slide, spec }) => {
      const old = this.charts.find((c) => c.spec.id === spec.id);
      return { slide, spec, state: this.stateOf(spec), pending: old?.pending, table: old?.table, error: old?.error };
    });
    const refs = JSON.stringify(linked.map((c) => refOf(c.spec)));
    if (refs !== this.registered) {
      this.registered = refs;
      await this.desktop.interest(JSON.parse(refs)).catch((e: Error) => this.opts.status(e.message, true));
      // Reopening the deck reloads DATUM, so links keep working with the pane closed.
      if (linked.length) autoload();
    }
    this.opts.changed([]);
  }

  /** Applies waiting updates: all of them, or one chart's. */
  update(id?: string): void {
    for (const c of this.charts) if (c.pending && (!id || c.spec.id === id)) this.waiting.set(c.spec.id!, c.pending);
    this.flush();
  }

  /** Switches automatic updates for a chart on or off. */
  async setAuto(id: string, auto: boolean): Promise<void> {
    const c = this.charts.find((x) => x.spec.id === id);
    if (!c) return;
    c.spec = { ...c.spec, data: { ...c.spec.data!, auto } };
    if (c.pending) c.pending = { ...c.pending, data: { ...c.pending.data!, auto } };
    if (auto && c.pending) this.update(id);
    else await retagChart(c.spec).catch((e: Error) => this.opts.status(e.message, true));
    this.opts.changed([]);
  }

  private handle(e: DesktopEvent): void {
    if (e.type === 'links') {
      this.status = new Map(e.links.map((l) => [`${l.source}|${l.key}`, l]));
      for (const c of this.charts) {
        c.state = this.stateOf(c.spec);
        c.error = this.statusOf(c.spec)?.error;
      }
      this.opts.changed([]);
    } else if (e.type === 'data') {
      for (const c of this.charts) {
        const d = c.spec.data!;
        if (d.source !== e.source || linkKey(d) !== e.key) continue;
        let next: ChartSpec;
        try {
          next = applyTable(c.spec, e.table);
          c.error = undefined;
        } catch (err) {
          c.error = (err as Error).message;
          continue;
        }
        if (sameData(next, c.spec)) c.pending = undefined;
        else if (d.auto !== false && !this.opts.busy(c.spec.id!)) this.waiting.set(c.spec.id!, next);
        else [c.pending, c.table] = [next, e.table];
      }
      if (this.waiting.size) {
        // Typing in Excel sends a burst of changes; redraw once it settles.
        clearTimeout(this.timer);
        this.timer = window.setTimeout(() => this.flush(), 300);
      }
      this.opts.changed([]);
    }
  }

  /** Redraws the charts in `waiting`, one batch at a time. */
  private flush(): void {
    if (!this.waiting.size) return;
    const batch = new Map(this.waiting);
    this.waiting.clear();
    this.queue = this.queue
      .then(async () => {
        await rewriteCharts(this.opts.theme(), (s) => batch.get(s.id!) ?? null);
        for (const c of this.charts) {
          const next = batch.get(c.spec.id!);
          if (next) [c.spec, c.pending] = [next, undefined];
        }
        this.opts.changed([...batch.values()]);
      })
      .catch((err: Error) => {
        // PowerPoint refuses edits while you type on a slide: keep them for "Update".
        for (const [id, spec] of batch) {
          const c = this.charts.find((x) => x.spec.id === id);
          if (c) c.pending = spec;
        }
        this.opts.status(`Linked charts not updated yet (${err.message}). Click Update.`, true);
        this.opts.changed([]);
      });
  }

  private statusOf(spec: ChartSpec): LinkStatus | undefined {
    return this.status.get(`${spec.data!.source}|${linkKey(spec.data!)}`);
  }

  private stateOf(spec: ChartSpec): LinkState {
    const s = this.statusOf(spec);
    if (!s) return 'unknown';
    if (s.live) return 'live';
    if (s.error) return 'error';
    return s.path ? 'file' : 'missing';
  }
}
