/**
 * Live Excel links in PowerPoint (with DATUM Desktop), like think-cell's
 * automatic updates and Data Links dialog.
 *
 * The deck's links are registered with DATUM Desktop, which sends new values
 * whenever the linked cells change in Excel or the workbook is saved. Charts
 * set to update automatically (the default) are redrawn in place once the
 * typing settles; the others wait in the link list with an "Update" button.
 * So do charts that can only be redrawn by replacing their slide (area
 * charts): doing that on every keystroke in Excel would be slow and fragile.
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
  /** Where the linked cells are now, as Excel reports them (`Sheet1!B2:F6`). */
  address?: string;
  error?: string;
}

/** Hooks into the task pane. */
export interface LiveOptions {
  theme: () => DeepPartial<Theme>;
  /** True while the editor holds unsaved changes to this chart. */
  busy: (id: string) => boolean;
  /** Called after charts were redrawn or their status changed. */
  changed: (redrawn: ChartSpec[]) => void;
  /** Shows a message; errors about linked charts come with `source: 'links'` and an Update button. */
  status: (text: string, error?: boolean, opts?: { source?: string; action?: { label: string; run: () => void } }) => void;
  /** Every linked chart is up to date again: an error about them can go. */
  resolved?: (source: string) => void;
}

/** A chart's link as registered with DATUM Desktop: the cells, and which chart (listed in Excel). */
const refOf = (s: ChartSpec, slide: number): LinkRef => ({
  source: s.data!.source,
  name: s.data!.name,
  sheet: s.data!.sheet,
  range: s.data!.range,
  chart: { id: s.id!, ...(s.title && { title: s.title }), slide },
});

/** Keeps the deck's linked charts in step with Excel. */
export class LiveLinks {
  charts: ChartLink[] = [];
  private status = new Map<string, LinkStatus>();
  private registered = '';
  private queue: Promise<void> = Promise.resolve();
  private waiting = new Map<string, ChartSpec>();
  /** Whether the waiting charts may replace their slide (only when the user asked). */
  private asked = false;
  /** Charts the user asked to update: new data for them applies even when they don't update automatically. */
  private forced = new Set<string>();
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
      return { slide, spec, state: this.stateOf(spec), pending: old?.pending, table: old?.table, address: old?.address, error: old?.error };
    });
    const refs = JSON.stringify(linked.map((c) => refOf(c.spec, c.slide)));
    if (refs !== this.registered) {
      this.registered = refs;
      await this.desktop.interest(JSON.parse(refs)).catch((e: Error) => this.opts.status(e.message, true));
      // Reopening the deck reloads DATUM, so links keep working with the pane closed.
      if (linked.length) autoload();
    }
    this.opts.changed([]);
  }

  /** Applies waiting updates: all of them, or one chart's (or some). */
  update(id?: string | string[]): void {
    const want = (x: string) => !id || (Array.isArray(id) ? id.includes(x) : x === id);
    for (const c of this.charts) if (c.pending && want(c.spec.id!)) this.waiting.set(c.spec.id!, c.pending);
    this.asked = true;
    this.flush();
  }

  /**
   * Updates linked charts with the newest data from Excel: applies what
   * waits and asks DATUM Desktop for the cells again (from Excel, or the
   * saved workbook), for charts set to update by hand too.
   *
   * Args:
   *   ids: The charts; all linked charts when left out.
   *
   * Returns:
   *   How many charts were asked for, and how many of them changed.
   */
  async refresh(ids?: string[]): Promise<{ asked: number; changed: number }> {
    await this.scan();
    const chosen = this.charts.filter((c) => !ids || ids.includes(c.spec.id!));
    const before = new Map(chosen.map((c) => [c.spec.id!, c.spec]));
    for (const c of chosen) this.forced.add(c.spec.id!);
    this.update(chosen.map((c) => c.spec.id!));
    this.asked = true;
    await this.desktop.interest(JSON.parse(this.registered || '[]'));
    // The cells come back within moments (and are drawn once typing settles).
    await new Promise((r) => setTimeout(r, 1500));
    await this.queue;
    chosen.forEach((c) => this.forced.delete(c.spec.id!));
    const changed = this.charts.filter((c) => before.has(c.spec.id!) && !sameData(c.spec, before.get(c.spec.id!)!)).length;
    return { asked: chosen.length, changed };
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
        if (e.address) c.address = e.address;
        let next: ChartSpec;
        try {
          next = applyTable(c.spec, e.table);
          c.error = undefined;
        } catch (err) {
          c.error = (err as Error).message;
          continue;
        }
        const forced = this.forced.has(c.spec.id!);
        if (sameData(next, c.spec)) c.pending = undefined;
        else if ((d.auto !== false || forced) && !this.opts.busy(c.spec.id!)) {
          this.waiting.set(c.spec.id!, next);
          if (forced) this.asked = true;
        } else [c.pending, c.table] = [next, e.table];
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
    const slides = this.asked;
    this.waiting.clear();
    this.asked = false;
    const wait = (id: string, spec: ChartSpec, error?: string) => {
      const c = this.charts.find((x) => x.spec.id === id);
      if (c) [c.pending, c.error] = [spec, error];
    };
    this.queue = this.queue
      .then(async () => {
        const result = await rewriteCharts(this.opts.theme(), (s) => batch.get(s.id!) ?? null, slides);
        for (const done of result.done) {
          const c = this.charts.find((x) => x.spec.id === done.id);
          if (c) [c.spec, c.pending, c.error] = [done, undefined, undefined];
        }
        for (const s of result.skipped) wait(s.id!, batch.get(s.id!)!);
        // PowerPoint refuses edits while you type on a slide: keep them for "Update".
        for (const f of result.failed) wait(f.spec.id!, batch.get(f.spec.id!)!, f.error);
        const retry = { label: 'Update', run: () => this.update() };
        if (result.failed.length)
          this.opts.status(`${result.failed.length} linked chart${result.failed.length === 1 ? '' : 's'} not updated yet.`, true, { source: 'links', action: retry });
        else if (!this.charts.some((c) => c.pending)) this.opts.resolved?.('links');
        this.opts.changed(result.done);
      })
      .catch((err: Error) => {
        for (const [id, spec] of batch) wait(id, spec);
        this.opts.status(`Linked charts not updated yet (${err.message}).`, true, { source: 'links', action: { label: 'Update', run: () => this.update() } });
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
