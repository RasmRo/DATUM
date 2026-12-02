/**
 * Scales, axes, category labels and annotations (CAGR, difference arrows,
 * value lines) shared by the chart types with a value axis.
 */
import { formatPercent } from '../core/format.ts';
import { axes, type Box, type Ctx, fitText, fmt, label, LINE, pct, textWidth } from './common.ts';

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
  const manual = a.min !== undefined || a.max !== undefined;
  const lo = a.min ?? min;
  const hi = a.max ?? max;
  const ticks = niceTicks(lo, hi);
  if (manual) return [lo, hi, ticks.filter((t) => t >= lo - 1e-9 && t <= hi + 1e-9)];
  // Show ticks/gridlines only if the axis is visible; then extend to nice ends.
  return a.value || a.gridlines ? [ticks[0], ticks[ticks.length - 1], ticks] : [lo, hi, ticks];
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
  const text = (v: number) => (percent ? pct(ctx, v) : fmt(ctx, v));
  if (a.value) {
    const gutter = Math.max(...ticks.map((t) => textWidth(text(t), ctx.fs))) + ctx.fs * 0.6;
    box.x += gutter;
    box.w -= gutter;
  }
  const y = linear(lo, hi, box.y + box.h, box.y);
  for (const t of ticks) {
    if (a.gridlines) ctx.nodes.push({ kind: 'line', x1: box.x, y1: y(t), x2: box.x + box.w, y2: y(t), stroke: ctx.theme.colors.grid, width: 0.5 });
    if (a.value) label(ctx, text(t), box.x - ctx.fs * 0.4, y(t), { align: 'r', color: ctx.theme.colors.muted });
  }
  return y;
}

/** Draws a baseline (if enabled) from `x1` to `x2` at height `y`. */
export function baseline(ctx: Ctx, x1: number, x2: number, y: number): void {
  if (axes(ctx).line) ctx.nodes.push({ kind: 'line', x1, y1: y, x2, y2: y, stroke: ctx.theme.colors.axis, width: ctx.theme.chart.axisWidth });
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
  fitCategories(ctx, band).forEach((f, i) => label(ctx, f.text, centers[i], y, { valign: 't', size: f.size }));
}

/** Vertical space reserved above the plot for each CAGR/difference bracket. */
export function decorationSpace(ctx: Ctx): number {
  const n = (ctx.spec.decorations ?? []).filter((d) => d.type !== 'valueLine').length;
  return n * ctx.fs * 2.6;
}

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
export function decorations(ctx: Ctx, plot: Box, centers: number[], tops: number[], values: number[], y: Scale): void {
  const { theme, fs } = ctx;
  const color = theme.font.color;
  let level = 0;
  for (const d of ctx.spec.decorations ?? []) {
    if (d.type === 'valueLine') {
      const yy = y(d.value);
      ctx.nodes.push({ kind: 'line', x1: plot.x, y1: yy, x2: plot.x + plot.w, y2: yy, stroke: theme.colors.muted, width: theme.chart.axisWidth, dash: true });
      if (d.label) label(ctx, d.label, plot.x + plot.w, yy - fs * 0.2, { align: 'r', valign: 'b', color: theme.colors.muted, size: fs * 0.9 });
      continue;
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
    ctx.nodes.push({ kind: 'path', points: [[x1, tops[d.from] - gap], [x1, by], [x2, by]], closed: false, stroke: color, width: theme.chart.axisWidth });
    ctx.nodes.push({ kind: 'line', x1: x2, y1: by, x2, y2: tops[d.to] - gap, stroke: color, width: theme.chart.axisWidth, end: 'arrow' });
    label(ctx, text, (x1 + x2) / 2, by, { fill: theme.colors.background, stroke: color, size: fs * 0.95 });
    level++;
  }
}
