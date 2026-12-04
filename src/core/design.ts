/**
 * Chart designs: a chart's look without its data (labels, legend, axes,
 * colours, element styles), saved as the default for new charts of its kind
 * ("Save as default design") and applied when such a chart is made.
 */
import type { Axes, ChartDesign, ChartSpec, Theme } from './types.ts';

/**
 * The kind of chart a design belongs to: type, layout and orientation.
 *
 * Args:
 *   s: A chart (normalised or not).
 *
 * Returns:
 *   E.g. `bar:stacked`, `bar:clustered:h`, `line`, `pie:doughnut`.
 */
export function designKey(s: Pick<ChartSpec, 'type' | 'variant' | 'orientation'>): string {
  const variant = s.variant ?? (s.type === 'bar' ? 'clustered' : s.type === 'area' ? 'stacked' : s.type === 'mekko' ? 'percent' : s.type === 'pie' ? 'pie' : '');
  return [s.type, variant, s.type === 'bar' && s.orientation === 'horizontal' ? 'h' : ''].filter(Boolean).join(':');
}

/**
 * A chart's design: what "Save as default design" keeps. Data, titles,
 * annotations, the number scale and the unit stay with the chart.
 *
 * Args:
 *   s: A normalised chart.
 *
 * Returns:
 *   The design, without empty parts.
 */
export function designOf(s: ChartSpec): ChartDesign {
  const l = s.labels ?? {};
  const a = (typeof s.axis === 'object' && s.axis ? s.axis : {}) as Axes;
  const d: ChartDesign = {
    labels: clean({ values: l.values, totals: l.totals, decimals: l.decimals, negative: l.negative, percent: l.percent, show: l.show, totalsShow: l.totalsShow }),
    legend: s.legend,
    legendAt: s.legend === 'free' ? s.legendAt : undefined,
    legendColumns: s.legendColumns,
    axis: clean({ value: a.value, gridlines: a.gridlines, categories: a.categories, line: a.line }),
    markers: s.markers,
    colors: s.series?.some((x) => x.color) ? s.series.map((x) => x.color ?? null) : undefined,
    style: s.style && Object.keys(s.style).length ? structuredClone(s.style) : undefined,
  };
  return clean(d);
}

/**
 * Applies the saved design for a chart's kind to a new chart. What the chart
 * sets itself wins, so a chart from an agent or a template keeps its choices.
 *
 * Args:
 *   s: The new chart (not mutated).
 *   theme: Theme with `defaults`.
 *
 * Returns:
 *   The chart with the design filled in.
 */
export function applyDesign(s: ChartSpec, theme: Pick<Theme, 'defaults'> | undefined): ChartSpec {
  const d = theme?.defaults?.[designKey(s)];
  if (!d) return s;
  const out = structuredClone(s);
  if (d.labels) out.labels = { ...d.labels, ...out.labels };
  if (d.legend && out.legend === undefined) {
    out.legend = d.legend;
    if (d.legendAt && out.legendAt === undefined) out.legendAt = d.legendAt;
  }
  if (d.legendColumns && out.legendColumns === undefined) out.legendColumns = d.legendColumns;
  if (d.axis) out.axis = { ...d.axis, ...(typeof out.axis === 'object' && out.axis ? out.axis : out.axis === true ? { value: true } : {}) };
  if (d.markers !== undefined && out.markers === undefined) out.markers = d.markers;
  if (d.colors) out.series = out.series?.map((x, i) => (x.color || !d.colors![i] ? x : { ...x, color: d.colors![i]! }));
  if (d.style) out.style = merge(d.style as Record<string, unknown>, (out.style ?? {}) as Record<string, unknown>) as ChartSpec['style'];
  return out;
}

/**
 * Gives an existing chart a saved design ("Apply to all"): the design's
 * choices replace the chart's, its data, titles and annotations stay.
 *
 * Args:
 *   s: The chart (not mutated).
 *   d: The design.
 *
 * Returns:
 *   The restyled chart.
 */
export function restyle(s: ChartSpec, d: ChartDesign): ChartSpec {
  const out = structuredClone(s);
  if (d.labels) out.labels = { ...out.labels, ...d.labels };
  if (d.legend) {
    out.legend = d.legend;
    out.legendAt = d.legend === 'free' ? d.legendAt : undefined;
  }
  out.legendColumns = d.legendColumns;
  if (d.axis) out.axis = { ...(typeof out.axis === 'object' && out.axis ? out.axis : {}), ...d.axis };
  if (d.markers !== undefined) out.markers = d.markers;
  if (d.colors) out.series = out.series?.map((x, i) => (d.colors![i] ? { ...x, color: d.colors![i]! } : x));
  out.style = d.style ? structuredClone(d.style) : undefined;
  return out;
}

/**
 * Good looks for a new chart where neither the chart nor the saved design
 * chose: large numbers shown in thousands, millions or billions with their
 * unit, and lines and areas named at their ends instead of in a legend.
 * Agents' charts go through this, so they look finished without asking.
 *
 * Args:
 *   s: The new chart, not normalised yet (not mutated).
 *
 * Returns:
 *   The chart with those choices made.
 */
export function polish(s: ChartSpec): ChartSpec {
  const out = structuredClone(s);
  const series = out.series ?? [];
  const values = series.flatMap((x) => x.values ?? []).filter((v): v is number => typeof v === 'number' && Number.isFinite(v));
  const max = Math.max(0, ...values.map(Math.abs));
  const labels = out.labels ?? {};
  if (labels.scale === undefined && labels.suffix === undefined && max >= 10_000 && out.type !== 'gantt') {
    const [scale, suffix, size] = max >= 1e9 ? (['billions', 'bn', 1e9] as const) : max >= 1e6 ? (['millions', 'm', 1e6] as const) : (['thousands', 'k', 1e3] as const);
    out.labels = { ...labels, scale, suffix, ...(labels.decimals === undefined && max / size < 20 && { decimals: 1 }) };
  }
  if (out.legend === undefined && (out.type === 'line' || out.type === 'area') && series.length >= 2 && series.length <= 8) out.legend = 'series';
  return out;
}

/** Drops undefined keys and empty objects. */
function clean<T extends object>(o: T): T {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(o)) {
    if (v === undefined) continue;
    if (typeof v === 'object' && v !== null && !Array.isArray(v) && !Object.keys(v).length) continue;
    out[k] = v;
  }
  return out as T;
}

function merge(a: Record<string, unknown>, b: Record<string, unknown>): Record<string, unknown> {
  const out = { ...a };
  for (const [k, v] of Object.entries(b)) {
    const cur = out[k];
    out[k] = typeof v === 'object' && v && !Array.isArray(v) && typeof cur === 'object' && cur && !Array.isArray(cur) ? merge(cur as Record<string, unknown>, v as Record<string, unknown>) : v;
  }
  return out;
}
