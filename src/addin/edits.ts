/**
 * Small chart edits shared by the ribbon buttons and the preview's element
 * menus: show or hide a chart element, add an annotation. Plain functions on
 * specs, no DOM, so they are tested directly.
 */
import { canBreak, canLog, niceTicks } from '../charts/axes.ts';
import { labelsShow } from '../charts/common.ts';
import { canNameSeries, normalizeAxes } from '../core/spec.ts';
import type { Axes, ChartSpec, Decoration, PointRef } from '../core/types.ts';

export { canBreak, canLog, canNameSeries };

/** Whether the chart has axes (everything but pie and Gantt). */
export function hasAxes(s: ChartSpec): boolean {
  return s.type !== 'pie' && s.type !== 'gantt';
}

/** Whether the chart has a value axis with ticks (Mekko columns are 100% or widths). */
export function hasValueAxis(s: ChartSpec): boolean {
  return hasAxes(s) && s.type !== 'mekko';
}

/** Whether CAGR and difference arrows can be drawn (vertical charts with categories). */
export function canAnnotate(s: ChartSpec): boolean {
  return ['bar', 'line', 'area', 'waterfall'].includes(s.type) && s.orientation !== 'horizontal';
}

/** Whether a value line can be drawn: a value axis in the data's own units (not 100%). */
export function canValueLine(s: ChartSpec): boolean {
  return hasValueAxis(s) && s.variant !== 'percent';
}

/** Whether the chart can show a total per category (stacks, 100% columns, Mekkos) or in a pie's centre. */
export function canTotal(s: ChartSpec): boolean {
  return (s.type === 'bar' && (s.variant === 'stacked' || s.variant === 'percent')) || s.type === 'mekko' || s.type === 'pie';
}

/**
 * Where the chart's legend can go: anywhere, only on or off (Mekko names its
 * series beside the last column), or nowhere (waterfall, Gantt).
 */
export function legendKind(s: ChartSpec): 'placed' | 'none' {
  return s.type === 'waterfall' || s.type === 'gantt' ? 'none' : 'placed';
}

/**
 * What the chart can't show of its data, in words for the pane: negative
 * numbers in Mekkos and pies (they count as zero), a Mekko with nothing left.
 */
export function dataWarnings(s: ChartSpec): string[] {
  if (s.type !== 'mekko' && s.type !== 'pie') return [];
  const series = s.type === 'pie' ? (s.series ?? []).slice(0, 1) : (s.series ?? []);
  const values = series.flatMap((x) => x.values).filter((v): v is number => typeof v === 'number');
  const what = s.type === 'pie' ? 'Pies' : 'Mekko charts';
  if (values.length && values.every((v) => v <= 0)) return [`${what} can't show negative numbers or zeros, and this data has nothing else.`];
  const negative = values.filter((v) => v < 0).length;
  return negative ? [`${what} can't show negative numbers: ${negative === 1 ? 'one counts' : `${negative} count`} as zero.`] : [];
}

/** Whether every number on the chart is a share (so only the decimals of the number format matter). */
export function sharesOnly(s: ChartSpec): boolean {
  const totals = s.labels?.totals && (s.labels.totalsShow ?? 'value') !== 'percent';
  return labelsShow(s) === 'percent' && !totals && (s.type === 'pie' || (s.variant === 'percent' && s.type !== 'mekko'));
}

/** Whether labels can show shares (`labels.show`): every chart with values but waterfalls and Gantt charts. */
export function canShowShares(s: ChartSpec): boolean {
  return s.type !== 'waterfall' && s.type !== 'gantt';
}

/** Whether a series can go on a secondary axis: lines in line charts and over columns. */
export function canSecondary(s: ChartSpec, series: number): boolean {
  const se = s.series?.[series];
  if (!se || (s.series?.length ?? 0) < 2) return false;
  return s.type === 'line' || (s.type === 'bar' && s.orientation !== 'horizontal' && s.variant !== 'percent' && se.type === 'line');
}

/** Whether a step arrow can start at a data point (columns, lines, areas, waterfalls; not one total line). */
export function canStep(s: ChartSpec): boolean {
  return canAnnotate(s) && (s.categories?.length ?? 0) > 0;
}

/**
 * Adds a step arrow (the change from one level to another) between two bars,
 * segments or points.
 *
 * Args:
 *   s: Spec, mutated.
 *   from: Where it starts (series and category).
 *   to: Where it goes.
 *   whole: From whole column to whole column (the series are left out).
 *
 * Returns:
 *   False when the chart can't show it, or both ends are the same.
 */
export function addStep(s: ChartSpec, from: PointRef, to: PointRef, whole = false): boolean {
  if (!canStep(s) || (from.p === to.p && (whole || from.s === to.s)) || from.p < 0 || to.p < 0) return false;
  // A waterfall has one series: its bars are the levels.
  const one = whole || s.type === 'waterfall';
  s.decorations = [...(s.decorations ?? []), { type: 'step', from: from.p, to: to.p, fromSeries: one ? undefined : from.s, toSeries: one ? undefined : to.s }];
  return true;
}

/**
 * Cuts one tall bar short with an axis break, so the others get the room:
 * the break runs from a little above the next tallest bar to a little below
 * this one.
 *
 * Args:
 *   s: Spec, mutated.
 *   ref: The bar.
 *
 * Returns:
 *   False when the chart can't break its axis or the bar isn't much taller than the rest.
 */
export function cutBar(s: ChartSpec, ref: PointRef): boolean {
  if (!canBreak(s)) return false;
  const tops = columnTops(s);
  const own = tops[ref.p];
  const others = tops.filter((_, i) => i !== ref.p);
  const next = Math.max(0, ...others);
  if (!(own > 0) || own < next * 1.5) return false;
  const step = niceTicks(0, own)[1] ?? own / 5;
  const from = Math.ceil((next * 1.15) / (step / 5)) * (step / 5);
  const to = Math.floor((own - (from * 0.6)) / (step / 5)) * (step / 5);
  if (!(from < to)) return false;
  axesOf(s).break = { from: Number(from.toPrecision(6)), to: Number(to.toPrecision(6)) };
  return true;
}

/**
 * Adds an axis break where it helps: across the tallest column when it is
 * much taller than the rest (see `cutBar`); else from near zero to just below
 * the shortest column, so the differences between columns of similar height
 * show.
 *
 * Args:
 *   s: Spec, mutated.
 *
 * Returns:
 *   False when the chart can't break its axis or no break would help (no
 *   positive columns).
 */
export function addBreak(s: ChartSpec): boolean {
  if (!canBreak(s)) return false;
  const tops = columnTops(s);
  const tallest = tops.indexOf(Math.max(...tops));
  if (tallest >= 0 && cutBar(s, { s: 0, p: tallest })) return true;
  const low = Math.min(...tops.filter((t) => t > 0));
  if (!Number.isFinite(low)) return false;
  // Steps of a fifth of a tick: round numbers on the axis.
  const minor = (niceTicks(0, low)[1] ?? low / 5) / 5;
  const from = minor;
  const to = Math.floor((low * 0.8) / minor) * minor;
  if (!(from < to)) return false;
  axesOf(s).break = { from: Number(from.toPrecision(6)), to: Number(to.toPrecision(6)) };
  return true;
}

/** The top of each column: the largest bar (clustered, lines) or the stack's positive sum. */
function columnTops(s: ChartSpec): number[] {
  const n = s.categories?.length ?? 0;
  const num = (v: unknown) => (typeof v === 'number' ? v : 0);
  const series = s.series ?? [];
  if (s.type === 'waterfall') {
    let level = 0;
    return series[0].values.map((v, i) => {
      if (v === '=') return level;
      const before = level;
      level = i === 0 ? num(v) : level + num(v);
      return Math.max(before, level);
    });
  }
  return Array.from({ length: n }, (_, i) =>
    s.variant === 'stacked' ? series.reduce((t, x) => t + (x.type === 'line' ? 0 : Math.max(0, num(x.values[i]))), 0) : Math.max(0, ...series.map((x) => num(x.values[i]))),
  );
}

/**
 * Hides or shows one element, or every element of a kind (`style.elements`).
 *
 * Args:
 *   s: Spec, mutated.
 *   key: A role (`total`) or one element (`total:2`, `label:0:3`).
 *   hidden: Hide (true) or show again.
 */
export function setHidden(s: ChartSpec, key: string, hidden: boolean): void {
  s.style ??= {};
  s.style.elements ??= {};
  const { hidden: _, ...rest } = s.style.elements[key] ?? {};
  if (hidden) s.style.elements[key] = { ...rest, hidden: true };
  else if (Object.keys(rest).length) s.style.elements[key] = rest;
  else delete s.style.elements[key];
}

/** Whether a series can be drawn as a line over the columns. */
export function canCombine(s: ChartSpec): boolean {
  return s.type === 'bar' && s.orientation !== 'horizontal' && s.variant !== 'percent' && (s.series?.length ?? 0) > 1;
}

/**
 * The chart's axis options as an object, created from the shorthand if needed.
 *
 * Args:
 *   s: Spec, mutated: `axis` becomes an object.
 */
export function axesOf(s: ChartSpec): Axes {
  if (typeof s.axis !== 'object' || !s.axis) s.axis = normalizeAxes(s.axis);
  return s.axis;
}

/**
 * Shows or hides the legend (bottom by default, right for pies).
 *
 * Returns:
 *   False when the chart has no legend.
 */
export function toggleLegend(s: ChartSpec): boolean {
  if (legendKind(s) === 'none') return false;
  s.legend = s.legend === 'none' ? (s.type === 'pie' ? 'right' : s.type === 'mekko' ? 'series' : 'bottom') : 'none';
  return true;
}

/** Shows or hides the value axis (tick labels). */
export function toggleValueAxis(s: ChartSpec): void {
  const a = axesOf(s);
  a.value = !a.value;
}

/** Shows or hides the gridlines. */
export function toggleGridlines(s: ChartSpec): void {
  const a = axesOf(s);
  a.gridlines = !a.gridlines;
}

/** Shows or hides the value labels. */
export function toggleLabels(s: ChartSpec): void {
  s.labels = { ...s.labels, values: s.labels?.values === false };
}

/** Shows or hides the totals. */
export function toggleTotals(s: ChartSpec): void {
  s.labels = { ...s.labels, totals: !s.labels?.totals };
}

/**
 * Adds an annotation.
 *
 * Args:
 *   s: Spec, mutated.
 *   type: What to add.
 *   at: Category to start from (CAGR, difference) or to take the value from
 *     (value line). Defaults: first category; the average of the first series.
 *   series: The series a value line takes its value from.
 *
 * Returns:
 *   False when the chart can't show it.
 */
export function addDecoration(s: ChartSpec, type: Decoration['type'], at?: number, series = 0): boolean {
  const n = s.categories?.length ?? 0;
  let d: Decoration;
  if (type === 'valueLine') {
    if (!canValueLine(s)) return false;
    const own = s.series?.[series]?.values ?? [];
    const values = own.filter((v): v is number => typeof v === 'number');
    const value = at !== undefined && typeof own[at] === 'number' ? (own[at] as number) : average(values);
    d = { type, value, label: at === undefined ? 'Average' : undefined };
  } else {
    if (!canAnnotate(s) || n < 2) return false;
    const last = n - 1;
    d = { type, from: at === undefined || at === last ? 0 : at, to: last };
  }
  s.decorations = [...(s.decorations ?? []), d];
  return true;
}

/**
 * Removes all annotations of a type, or adds one when there is none (ribbon
 * buttons work as switches).
 *
 * Returns:
 *   False when the chart can't show it.
 */
export function toggleDecoration(s: ChartSpec, type: Decoration['type']): boolean {
  if (s.decorations?.some((d) => d.type === type)) {
    s.decorations = s.decorations.filter((d) => d.type !== type);
    if (!s.decorations.length) s.decorations = undefined;
    return true;
  }
  return addDecoration(s, type);
}

function average(values: number[]): number {
  if (!values.length) return 0;
  const v = values.reduce((a, b) => a + b, 0) / values.length;
  return Number(v.toPrecision(3));
}
