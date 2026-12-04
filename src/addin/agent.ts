/**
 * Requests from AI agents (Copilot, Claude and others through `datum mcp`),
 * carried out in the open presentation with the same functions as the pane's
 * own buttons: charts are drawn, kept where the user put them and selected
 * just as if the user had made the change. See `AgentOp` for the operations.
 */
import { layout } from '../charts/index.ts';
import { polish } from '../core/design.ts';
import { normalizeSpec, SpecError, summarize } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, Theme } from '../core/types.ts';
import { specToTable, type Table } from '../data/table.ts';
import type { AgentOp } from '../desktop/protocol.ts';
import { toSvg } from '../render/svg.ts';
import { deckCharts, removeChart, selectedChart, showChart, writeChart } from './office.ts';

/** What agent requests need from the pane. */
export interface AgentEnv {
  /** The deck's theme overrides. */
  theme(): DeepPartial<Theme>;
  /** Stores a new theme in the deck and redraws every chart. */
  setTheme(theme: DeepPartial<Theme>): Promise<void>;
  /** A chart was changed (or removed: `spec` null), so the editor can follow. */
  changed(id: string, spec: ChartSpec | null): void;
  /** Updates linked charts from their workbooks. */
  refresh(): Promise<void>;
  /** A new chart with the saved default design for its kind filled in. */
  design(spec: ChartSpec): ChartSpec;
  /** New values for a linked chart's cells in Excel; false when its workbook isn't open there with DATUM. */
  writeCells(spec: ChartSpec, table: Table): Promise<boolean>;
  /** A picture of the chart as a PNG data URL, when the pane can draw one. */
  png?(svg: string, width: number, height: number): Promise<string | undefined>;
}

/**
 * Runs one agent request.
 *
 * Args:
 *   op: The operation.
 *   args: Its arguments (unchecked JSON).
 *   env: The pane.
 *
 * Returns:
 *   The answer, as JSON.
 *
 * Raises:
 *   Error: With a message for the agent (invalid spec, unknown chart, ...).
 */
export async function runAgent(op: AgentOp, args: Record<string, unknown>, env: AgentEnv): Promise<unknown> {
  const id = typeof args.id === 'string' && args.id ? args.id : undefined;
  switch (op) {
    case 'list': {
      const [charts, selected] = await Promise.all([deckCharts(), selectedChart()]);
      return charts.map(({ slide, spec }) => ({
        id: spec.id,
        slide,
        type: spec.type,
        ...(spec.title && { title: spec.title }),
        summary: summarize(spec),
        ...(spec.data?.source && { linked: spec.data.source }),
        ...(selected?.id === spec.id && { selected: true }),
      }));
    }
    case 'get':
      return (await find(id)).spec;
    case 'preview': {
      const { spec } = await find(id);
      const scene = layout(spec, mergeTheme(DEFAULT_THEME, env.theme()));
      const svg = toSvg(scene, '#FFFFFF');
      const png = await env.png?.(svg, scene.w, scene.h).catch(() => undefined);
      return png ? { svg, png } : svg;
    }
    case 'set': {
      const given = args.spec as ChartSpec | undefined;
      if (!given || typeof given !== 'object') throw new Error('spec is missing.');
      const old = given.id ? (await deckCharts()).find((c) => c.spec.id === given.id)?.spec : undefined;
      let spec: ChartSpec;
      try {
        // A new chart gets the deck's saved design, then sensible looks for what is still open.
        spec = normalizeSpec(old ? given : polish(env.design(given)));
      } catch (e) {
        throw e instanceof SpecError ? new Error(`The spec has problems:\n- ${e.issues.join('\n- ')}`) : e;
      }
      const slide = typeof args.slide === 'number' && args.slide >= 1 ? Math.floor(args.slide) : undefined;
      const stored = await writeChart(spec, env.theme(), { select: false, insert: true, slide: old ? undefined : slide });
      env.changed(stored.id!, stored);
      // A new chart: show it, as if the user had inserted it.
      const at = old ? (await deckCharts()).find((c) => c.spec.id === stored.id)?.slide : await showChart(stored.id!);
      const note = old ? await writeBack(old, stored, env) : undefined;
      return { id: stored.id, slide: at, created: !old, ...(note && { note }) };
    }
    case 'remove': {
      if (!id) throw new Error('id is missing.');
      if (!(await removeChart(id))) throw new Error(`No chart with id "${id}" in this presentation.`);
      env.changed(id, null);
      return { removed: id };
    }
    case 'show': {
      if (!id) throw new Error('id is missing.');
      const slide = await showChart(id);
      if (!slide) throw new Error(`No chart with id "${id}" in this presentation.`);
      return { shown: id, slide };
    }
    case 'theme':
      return mergeTheme(DEFAULT_THEME, env.theme());
    case 'setTheme': {
      if (!args.theme || typeof args.theme !== 'object') throw new Error('theme is missing.');
      const next = merge(env.theme() as Record<string, unknown>, args.theme as Record<string, unknown>) as DeepPartial<Theme>;
      await env.setTheme(next);
      return { charts: (await deckCharts()).length };
    }
    case 'refresh':
      await env.refresh();
      return { charts: (await deckCharts()).filter((c) => c.spec.data?.source).length };
  }
}

/**
 * New values for a linked chart go to its cells in Excel too, so the next
 * update from the workbook doesn't undo them.
 *
 * Returns:
 *   A note for the agent, when the data changed.
 */
async function writeBack(old: ChartSpec, spec: ChartSpec, env: AgentEnv): Promise<string | undefined> {
  const link = spec.data;
  if (!link?.source || !old.data?.source) return undefined;
  const table = specToTable(spec);
  if (JSON.stringify(table) === JSON.stringify(specToTable(old))) return undefined;
  const cells = link.transpose ? table[0].map((_, c) => table.map((row) => row[c] ?? null)) : table;
  const written = link.name ? await env.writeCells(spec, cells).catch(() => false) : false;
  return written
    ? `The new values were also written to the linked cells (${link.name}) in ${link.source}.`
    : `This chart is linked to ${link.source}, which isn't open in Excel with DATUM: the next update from the workbook brings back its values. Change the workbook, or remove data.source to unlink the chart.`;
}

/** A chart by id, or the selected one. */
async function find(id?: string): Promise<{ spec: ChartSpec; slide?: number }> {
  if (!id) {
    const spec = await selectedChart();
    if (!spec) throw new Error('No DATUM chart is selected in PowerPoint. List the charts and pass an id.');
    return { spec };
  }
  const hit = (await deckCharts()).find((c) => c.spec.id === id);
  if (!hit) throw new Error(`No chart with id "${id}" in this presentation.`);
  return hit;
}

/** Deep merge of plain objects; arrays and values in `b` replace those in `a`. */
function merge(a: Record<string, unknown>, b: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = { ...a };
  for (const [k, v] of Object.entries(b)) {
    const old = out[k];
    const plain = (x: unknown): x is Record<string, unknown> => !!x && typeof x === 'object' && !Array.isArray(x);
    out[k] = plain(v) && plain(old) ? merge(old, v) : v;
  }
  return out;
}
