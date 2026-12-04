/**
 * Scales, axes, category labels and annotations (CAGR, difference and step
 * arrows, value lines) shared by the chart types with a value axis. Value
 * axes can be linear, logarithmic or broken (an axis break leaves out a
 * range of values; bars crossing it are drawn cut).
 */
import { formatPercent } from '../core/format.ts';
import type { ChartSpec } from '../core/types.ts';
import { axes, type Box, type Ctx, fitText, fmt, label, LINE, pct, textWidth } from './common.ts';

/** Whether a chart can use a logarithmic value axis (bars side by side, lines). */
export function canLog(s: ChartSpec): boolean {
  return (s.type === 'bar' && (s.variant ?? 'clustered') === 'clustered') || s.type === 'line';
}

/** Whether a chart can break its value axis (columns, bars, waterfalls, lines; not 100%). */
export function canBreak(s: ChartSpec): boolean {
  return (s.type === 'bar' || s.type === 'waterfall' || s.type === 'line') && s.variant !== 'percent';
}

/** The axis break in force, if the chart can show it. */
function breakOf(ctx: Ctx): { from: number; to: number } | undefined {
  const b = axes(ctx).break;
  return b && canBreak(ctx.spec) && !isLog(ctx) ? b : undefined;
}

/** Whether the value axis is logarithmic. */
export function isLog(ctx: Ctx): boolean {
  return axes(ctx).scale === 'log' && canLog(ctx.spec);
}

/**
 * Computes "nice" axis ticks covering a range.
 *
 * Args:
 *   min: Lowest value to cover.
 *   max: Highest value to cover.
 *   count: Approximate number of intervals.
 *
 * Returns:
 *   Tick values from a nice minimum to a nice maximum, inclusive.
 */
export function niceTicks(min: number, max: number, count = 5): number[] {
  if (min === max) max = min + 1;
  const raw = (max - min) / count;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) ?? 10 * mag;
  const lo = Math.floor(min / step) * step;
  const hi = Math.ceil(max / step) * step;
  const ticks: number[] = [];
  for (let v = lo; v <= hi + step / 2; v += step) ticks.push(Number(v.toPrecision(12)));
  return ticks;
}

/** Maps data values to positions; values outside the range are clamped. */
export interface Scale {
  (v: number): number;
  min: number;
  max: number;
  /** Linear without a break: positions and values in proportion (annotations can be dragged). */
  linear?: boolean;
  /** An axis break: the gap's two edges, in positions. */
  gap?: [number, number];
}

/**
 * Creates a logarithmic scale.
 *
 * Args:
 *   min: Value mapped to `from` (above zero).
 *   max: Value mapped to `to`.
 *   from: Position of `min`.
 *   to: Position of `max`.
 */
export function logScale(min: number, max: number, from: number, to: number): Scale {
  const [l0, l1] = [Math.log10(min), Math.log10(max)];
  const f = ((v: number) => from + ((Math.log10(Math.min(max, Math.max(min, v))) - l0) / (l1 - l0 || 1)) * (to - from)) as Scale;
  f.min = min;
  f.max = max;
  return f;
}

/**
 * Creates a linear scale with a break: the values between `cut.from` and
 * `cut.to` are left out, and a gap of `gap` points marks where.
 */
export function brokenScale(min: number, max: number, from: number, to: number, cut: { from: number; to: number }, gap: number): Scale {
  const sign = Math.sign(to - from) || 1;
  const usable = Math.abs(to - from) - gap;
  const [s1, s2] = [cut.from - min, max - cut.to];
  const p1 = (usable * s1) / (s1 + s2);
  const f = ((raw: number) => {
    const v = Math.min(max, Math.max(min, raw));
    if (v <= cut.from) return from + (sign * (v - min) * p1) / s1;
    if (v >= cut.to) return from + sign * (p1 + gap + ((v - cut.to) * (usable - p1)) / s2);
    return from + sign * (p1 + gap / 2);
  }) as Scale;
  f.min = min;
  f.max = max;
  f.gap = [from + sign * p1, from + sign * (p1 + gap)];
  return f;
}

/**
 * The scale for a chart's value axis: linear, logarithmic or broken.
 *
 * Args:
 *   ctx: Layout context.
 *   lo: Lowest value on the axis.
 *   hi: Highest value.
 *   from: Position of `lo`.
 *   to: Position of `hi`.
 */
export function scaleFor(ctx: Ctx, lo: number, hi: number, from: number, to: number): Scale {
  if (isLog(ctx)) return logScale(lo, hi, from, to);
  const cut = breakOf(ctx);
  if (cut && lo < cut.from && cut.to < hi) return brokenScale(lo, hi, from, to, cut, ctx.fs * 0.9);
  const f = linear(lo, hi, from, to);
  f.linear = true;
  return f;
}

/**
 * Creates a linear scale.
 *
 * Args:
 *   min: Value mapped to `from`.
 *   max: Value mapped to `to`.
 *   from: Position of `min` (e.g. the bottom of the plot).
 *   to: Position of `max`.
 *
 * Returns:
 *   The scale function, with `min` and `max` attached.
 */
export function linear(min: number, max: number, from: number, to: number): Scale {
  const span = max - min || 1;
  const f = ((v: number) => from + ((Math.min(max, Math.max(min, v)) - min) / span) * (to - from)) as Scale;
  f.min = min;
  f.max = max;
  return f;
}

/**
 * Resolves the value range from data and the manual axis min/max.
 *
 * Args:
 *   ctx: Layout context.
 *   min: Data minimum.
 *   max: Data maximum.
 *
 * Returns:
 *   `[min, max, ticks]`; ticks are nice values within the range.
 */
export function valueRange(ctx: Ctx, min: number, max: number): [number, number, number[]] {
  const a = axes(ctx);
  if (isLog(ctx)) return logRange(ctx, max);
  const cut = breakOf(ctx);
  if (cut && (a.min ?? min) < cut.from && cut.to < (a.max ?? max)) {
    const lo = a.min ?? min;
    const hi = a.max ?? max;
    // Ticks on both sides of the break, each in its own steps; the ones
    // right at the break would crowd it.
    const below = niceTicks(lo, cut.from, 3).filter((t) => t >= lo - 1e-9 && t < cut.from - (cut.from - lo) * 0.15);
    const above = niceTicks(cut.to, hi, 3).filter((t) => t > cut.to + (hi - cut.to) * 0.15 && t <= hi + 1e-9);
    return [lo, hi, [...below, ...above]];
  }
  const manual = a.min !== undefined || a.max !== undefined;
  const lo = a.min ?? min;
  const hi = a.max ?? max;
  const ticks = niceTicks(lo, hi);
  if (manual) return [lo, hi, ticks.filter((t) => t >= lo - 1e-9 && t <= hi + 1e-9)];
  // Show ticks/gridlines only if the axis is visible; then extend to nice ends.
  return a.value || a.gridlines ? [ticks[0], ticks[ticks.length - 1], ticks] : [lo, hi, ticks];
}

/**
 * The range and ticks of a logarithmic axis: whole powers of ten around the
 * data (and 2 and 5 times them when the data spans less than two).
 */
function logRange(ctx: Ctx, max: number): [number, number, number[]] {
  const a = axes(ctx);
  const positive = positives(ctx);
  const smallest = positive.length ? Math.min(...positive) : 1;
  const lo = a.min && a.min > 0 ? a.min : 10 ** Math.floor(Math.log10(smallest));
  let hi = a.max && a.max > lo ? a.max : 10 ** Math.ceil(Math.log10(Math.max(max, lo * 10)));
  if (hi <= lo) hi = lo * 10;
  const ticks: number[] = [];
  const few = Math.log10(hi / lo) < 2;
  for (let p = 10 ** Math.floor(Math.log10(lo)); p <= hi * 1.0001; p *= 10) {
    for (const m of few ? [1, 2, 5] : [1]) {
      const t = Number((p * m).toPrecision(12));
      if (t >= lo * 0.9999 && t <= hi * 1.0001) ticks.push(t);
    }
  }
  return [lo, hi, ticks];
}

/** Every positive number of the chart's series. */
function positives(ctx: Ctx): number[] {
  return (ctx.spec.series ?? []).flatMap((s) => s.values).filter((v): v is number => typeof v === 'number' && v > 0);
}

/**
 * Builds the vertical value scale, drawing the value axis and gridlines when
 * enabled. Shrinks `box` to make room for tick labels.
 *
 * Args:
 *   ctx: Layout context.
 *   box: Plot area; modified in place.
 *   min: Data minimum.
 *   max: Data maximum.
 *   percent: Format tick labels as percentages of 1.
 *
 * Returns:
 *   The y scale.
 */
export function valueScale(ctx: Ctx, box: Box, min: number, max: number, percent = false): Scale {
  const a = axes(ctx);
  const [lo, hi, ticks] = valueRange(ctx, min, max);
  const text = (v: number) => (percent ? pct(ctx, v) : tickText(ctx, v, ticks));
  if (a.value) {
    const gutter = Math.max(...ticks.map((t) => textWidth(text(t), ctx.fs))) + ctx.fs * 0.6;
    box.x += gutter;
    box.w -= gutter;
  }
  const y = scaleFor(ctx, lo, hi, box.y + box.h, box.y);
  for (const t of ticks) {
    if (a.gridlines) ctx.nodes.push({ kind: 'line', x1: box.x, y1: y(t), x2: box.x + box.w, y2: y(t), stroke: ctx.theme.colors.grid, width: 0.5, role: 'gridline' });
    if (a.value) label(ctx, text(t), box.x - ctx.fs * 0.4, y(t), { align: 'r', color: ctx.theme.colors.muted, role: 'value-axis' });
  }
  return y;
}

/**
 * Builds the secondary value scale at the right for series with `axis:
 * "secondary"`, with its tick labels when the value axis is shown. Shrinks
 * `box` to make room for them.
 *
 * Args:
 *   ctx: Layout context.
 *   box: Plot area; modified in place.
 *   values: The secondary series' numbers.
 *
 * Returns:
 *   The scale, or null when no series uses it.
 */
export function secondaryScale(ctx: Ctx, box: Box, values: number[]): Scale | null {
  if (!values.length) return null;
  const a = axes(ctx);
  const ticks = niceTicks(Math.min(0, ...values), Math.max(0, ...values));
  const [lo, hi] = [ticks[0], ticks[ticks.length - 1]];
  const y = linear(lo, hi, box.y + box.h, box.y);
  if (!a.value && !a.secondaryTitle) return y;
  const text = (t: number) => tickText(ctx, t, ticks);
  const gutter = Math.max(...ticks.map((t) => textWidth(text(t), ctx.fs)), a.secondaryTitle ? textWidth(a.secondaryTitle, ctx.fs) / 2 : 0) + ctx.fs * 0.6;
  box.w -= gutter;
  const right = linear(lo, hi, box.y + box.h, box.y);
  const x = box.x + box.w + ctx.fs * 0.4;
  if (a.value) for (const t of ticks) label(ctx, text(t), x, right(t), { align: 'l', color: ctx.theme.colors.muted, role: 'value-axis', index: 1 });
  if (a.secondaryTitle) label(ctx, a.secondaryTitle, box.x + box.w + gutter, box.y - ctx.fs * 0.3, { align: 'r', valign: 'b', color: ctx.theme.colors.muted, role: 'axis-title', index: 2 });
  return right;
}

/**
 * Cuts the bars that cross an axis break: a gap in the background colour
 * across each, so the bar reads as shortened.
 *
 * Args:
 *   ctx: Layout context (bars are its `rect` nodes with a data point).
 *   y: The value scale.
 *   vertical: Columns (the gap runs across); false for horizontal bars.
 */
export function cutBars(ctx: Ctx, y: Scale, vertical = true): void {
  if (!y.gap) return;
  const [g0, g1] = [Math.min(...y.gap), Math.max(...y.gap)];
  // A little narrower than the gap on the axis, so the cut ends look clean.
  const [c0, c1] = [g0 + (g1 - g0) * 0.2, g1 - (g1 - g0) * 0.2];
  const bg = ctx.theme.colors.background;
  const cuts = ctx.nodes.flatMap((n) => {
    if (n.kind !== 'rect' || !n.ref) return [];
    const [a, b] = vertical ? [n.y, n.y + n.h] : [n.x, n.x + n.w];
    if (a > c0 || b < c1) return [];
    const box = vertical ? { x: n.x - 1, y: c0, w: n.w + 2, h: c1 - c0 } : { x: c0, y: n.y - 1, w: c1 - c0, h: n.h + 2 };
    return [{ kind: 'rect' as const, ...box, fill: bg }];
  });
  ctx.nodes.push(...cuts);
}

/**
 * A tick label: the chart's number format, with as many decimals as the
 * steps between ticks need (2.5 stays 2.5 when labels show whole numbers).
 */
export function tickText(ctx: Ctx, t: number, ticks: number[]): string {
  const step = Math.min(...ticks.slice(1).map((v, i) => Math.abs(v - ticks[i])).filter((d) => d > 0));
  const need = Number.isFinite(step) ? Math.max(0, ...[step, ...ticks].map((v) => (String(Number(v.toPrecision(12))).split('.')[1] ?? '').length)) : 0;
  const own = ctx.spec.labels?.decimals ?? ctx.theme.number.decimals;
  if (need <= own) return fmt(ctx, t);
  return fmt({ ...ctx, spec: { ...ctx.spec, labels: { ...ctx.spec.labels, decimals: Math.min(need, 6) } } }, t);
}

/** Draws a baseline (if enabled) from `x1` to `x2` at height `y`. */
export function baseline(ctx: Ctx, x1: number, x2: number, y: number): void {
  if (axes(ctx).line) ctx.nodes.push({ kind: 'line', x1, y1: y, x2, y2: y, stroke: ctx.theme.colors.axis, width: ctx.theme.chart.axisWidth, role: 'baseline' });
}

/** Font size and wrapped text for every category label. */
function fitCategories(ctx: Ctx, band: number | number[]): Array<{ text: string; size: number }> {
  const cats = ctx.spec.categories ?? [];
  const width = (i: number) => (typeof band === 'number' ? band : band[i]) * 0.95;
  const fits = cats.map((c, i) => fitText(c, ctx.fs, width(i)));
  if (typeof band !== 'number') return fits;
  // Uniform size across a regular axis looks calmer.
  const size = Math.min(...fits.map((f) => f.size));
  return cats.map((c, i) => (textWidth(c, size) <= width(i) ? { text: c, size } : { text: fitText(c, size, width(i)).text, size }));
}

/**
 * Height needed below the plot for category labels (0 when hidden).
 *
 * Args:
 *   ctx: Layout context.
 *   band: Band width(s), as for `categoryLabels`.
 */
export function categorySpace(ctx: Ctx, band: number | number[]): number {
  if (!axes(ctx).categories) return ctx.fs * 0.4;
  const fits = fitCategories(ctx, band);
  return Math.max(ctx.fs * LINE, ...fits.map((f) => f.size * LINE * f.text.split('\n').length)) + ctx.fs * 0.5;
}

/**
 * Draws category labels centred under each band, wrapping or shrinking long
 * labels.
 *
 * Args:
 *   ctx: Layout context.
 *   centers: Band centre x positions.
 *   band: Band width shared by all labels (uniform size), or one width per
 *     label (each label fits on its own, e.g. Mekko columns).
 *   y: Top of the label row.
 */
export function categoryLabels(ctx: Ctx, centers: number[], band: number | number[], y: number): void {
  if (!axes(ctx).categories) return;
  fitCategories(ctx, band).forEach((f, i) => label(ctx, f.text, centers[i], y, { valign: 't', size: f.size, role: 'category-axis', index: i }));
}

/** Vertical space reserved above the plot for each CAGR/difference bracket. */
export function decorationSpace(ctx: Ctx): number {
  const n = (ctx.spec.decorations ?? []).filter((d) => d.type === 'cagr' || d.type === 'difference').length;
  return n * ctx.fs * 2.6;
}

/** The level of one bar, segment or point, for step arrows: where it is and its value. */
export interface Level {
  /** Centre of the bar or point across the categories. */
  x: number;
  /** Its top (the level), in positions. */
  y: number;
  value: number;
  /** Half the bar's width (0 for points). */
  half: number;
  /** Middle of a segment (for naming its series). */
  mid?: number;
}

/** Finds the level of a category's bar or segment; `series` left out means the whole column. */
export type LevelOf = (category: number, series?: number) => Level | null;

/**
 * Draws CAGR / difference brackets and value lines.
 *
 * Args:
 *   ctx: Layout context.
 *   plot: Plot area.
 *   centers: Category centre x positions.
 *   tops: Highest drawn y (top of bar/point) per category, in points.
 *   values: Reference value per category used for CAGR and differences.
 *   y: Value scale, for value lines.
 */
export function decorations(ctx: Ctx, plot: Box, centers: number[], tops: number[], values: number[], y: Scale, levelOf?: LevelOf): void {
  const { theme, fs } = ctx;
  const color = theme.font.color;
  ctx.guides = { ...ctx.guides, centers, ...(y.linear && { value: { axis: 'y' as const, at: [y(y.min), y(y.max)] as [number, number], is: [y.min, y.max] as [number, number] } }) };
  let level = 0;
  (ctx.spec.decorations ?? []).forEach((d, index) => {
    const role = 'decoration' as const;
    if (d.type === 'step') {
      const a = levelOf?.(d.from, d.fromSeries);
      const b = levelOf?.(d.to, d.toSeries);
      if (a && b) stepArrow(ctx, a, b, d.to >= d.from ? 1 : -1, index, d.at === undefined ? undefined : xAt(centers, d.at));
      return;
    }
    if (d.type === 'valueLine') {
      const yy = y(d.value);
      ctx.nodes.push({ kind: 'line', x1: plot.x, y1: yy, x2: plot.x + plot.w, y2: yy, stroke: theme.colors.muted, width: theme.chart.axisWidth, dash: true, role, index });
      if (d.label) label(ctx, d.label, plot.x + plot.w, yy - fs * 0.2, { align: 'r', valign: 'b', color: theme.colors.muted, size: fs * 0.9, role, index });
      return;
    }
    const a = values[d.from];
    const b = values[d.to];
    let text: string;
    if (d.type === 'cagr') {
      const years = Math.abs(d.to - d.from);
      text = a > 0 && b > 0 ? `CAGR ${formatPercent((b / a) ** (1 / years) - 1, theme, 1, true)}` : 'CAGR n/a';
    } else {
      text = `${fmt(ctx, b - a, true)}${a !== 0 ? ` (${formatPercent((b - a) / Math.abs(a), theme, 0, true)})` : ''}`;
    }
    const lo = Math.min(d.from, d.to);
    const hi = Math.max(d.from, d.to);
    const peak = Math.min(...tops.slice(lo, hi + 1));
    const by = Math.min(peak, plot.y) - fs * 1.2 - level * fs * 2.6;
    const [x1, x2] = [centers[d.from], centers[d.to]];
    const gap = fs * 0.4;
    ctx.nodes.push({ kind: 'path', points: [[x1, tops[d.from] - gap], [x1, by], [x2, by]], closed: false, stroke: color, width: theme.chart.axisWidth, role, index });
    ctx.nodes.push({ kind: 'line', x1: x2, y1: by, x2, y2: tops[d.to] - gap, stroke: color, width: theme.chart.axisWidth, end: 'arrow', role, index });
    label(ctx, text, (x1 + x2) / 2, by, { fill: theme.colors.background, stroke: color, size: fs * 0.95, role, index });
    level++;
  });
}

/**
 * The position of a point across the categories, in category steps (0 = the
 * first category's middle), for annotations placed between categories.
 *
 * Args:
 *   centers: Category centres.
 *   at: Category steps; may be fractional or outside the categories.
 */
export function xAt(centers: number[], at: number): number {
  if (!centers.length) return 0;
  if (centers.length === 1) return centers[0];
  const band = (centers[centers.length - 1] - centers[0]) / (centers.length - 1);
  return centers[0] + at * band;
}

/**
 * The category steps of a position across the categories (inverse of `xAt`),
 * rounded to tenths.
 */
export function atOf(centers: number[], x: number): number {
  if (centers.length < 2) return 0;
  const band = (centers[centers.length - 1] - centers[0]) / (centers.length - 1);
  return Math.round(((x - centers[0]) / band) * 10) / 10;
}

/**
 * Draws a step arrow (the change between two levels): a thin line out from
 * each level to the arrow, the arrow from one level to the other and the
 * difference on it.
 *
 * Args:
 *   ctx: Layout context.
 *   a: Level it starts from.
 *   b: Level it goes to.
 *   dir: 1 when the target is right of (or in) the source's column, else -1.
 *   index: The decoration's index.
 *   x: Where the arrow stands (`at`); default just beside the target, on
 *     the side facing the source (within one column: to its right).
 */
function stepArrow(ctx: Ctx, a: Level, b: Level, dir: number, index: number, x?: number): void {
  const { theme, fs } = ctx;
  const color = theme.font.color;
  const w = theme.chart.axisWidth;
  const role = 'decoration' as const;
  const same = Math.abs(a.x - b.x) < 0.5;
  const side = same ? 1 : -dir;
  const ax = x ?? b.x + side * (b.half + fs * 0.6);
  // Level lines run from the bar's edge nearest the arrow and end exactly at it.
  const edge = (l: Level) => (Math.abs(ax - l.x) <= l.half ? ax : l.x + Math.sign(ax - l.x) * l.half);
  for (const l of [a, b]) {
    const from = edge(l);
    if (Math.abs(from - ax) > 0.5) ctx.nodes.push({ kind: 'line', x1: from, y1: l.y, x2: ax, y2: l.y, stroke: color, width: w * 0.75, role, index });
  }
  if (Math.abs(b.y - a.y) > 1) ctx.nodes.push({ kind: 'line', x1: ax, y1: a.y, x2: ax, y2: b.y, stroke: color, width: w, end: 'arrow', role, index });
  const diff = b.value - a.value;
  // 100% charts: the levels are shares, so the step is in percentage points.
  const shares = ctx.spec.variant === 'percent';
  const text = shares
    ? `${formatPercent(diff, theme, ctx.spec.labels?.decimals ?? 0, true)}`
    : `${fmt(ctx, diff, true)}${a.value !== 0 ? ` (${formatPercent(diff / Math.abs(a.value), theme, 0, true)})` : ''}`;
  label(ctx, text, ax, (a.y + b.y) / 2, { fill: theme.colors.background, stroke: color, size: fs * 0.9, role, index });
}
