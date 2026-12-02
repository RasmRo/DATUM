/**
 * Layout helpers shared by all chart types: text metrics, titles, legends,
 * labels, axes and decorations.
 */
import { formatNumber, formatPercent } from '../core/format.ts';
import { contrastText, resolveColor } from '../core/theme.ts';
import type { Align, Axes, ChartSpec, Node, Theme, VAlign } from '../core/types.ts';

/** A rectangle in points. */
export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Mutable state passed through a layout. */
export interface Ctx {
  spec: ChartSpec;
  theme: Theme;
  nodes: Node[];
  /** Base font size in points. */
  fs: number;
}

/** Average glyph width relative to font size; good enough for sans-serif. */
const GLYPH = 0.55;
/** Line height relative to font size. */
const LINE = 1.3;

/**
 * Estimates the rendered width of a (possibly multi-line) string.
 *
 * Args:
 *   text: The string; lines are separated by `\n`.
 *   size: Font size in points.
 *
 * Returns:
 *   Approximate width of the longest line in points.
 */
export function textWidth(text: string, size: number): number {
  return Math.max(...text.split('\n').map((l) => l.length)) * size * GLYPH;
}

/** Text options for `label`. */
export interface LabelOptions {
  size?: number;
  color?: string;
  bold?: boolean;
  align?: Align;
  valign?: VAlign;
  fill?: string;
  stroke?: string;
}

/**
 * Adds a text node.
 *
 * Args:
 *   ctx: Layout context.
 *   text: Label text; may contain `\n`.
 *   cx: Anchor x; meaning depends on `align` (left edge, centre or right edge).
 *   cy: Anchor y; meaning depends on `valign` (top, middle or bottom).
 *   opts: Optional size, colour, bold, alignment and bubble fill.
 */
export function label(ctx: Ctx, text: string, cx: number, cy: number, opts: LabelOptions = {}): void {
  const size = opts.size ?? ctx.fs;
  const align = opts.align ?? 'c';
  const valign = opts.valign ?? 'm';
  const pad = opts.fill ? size * 0.5 : 0;
  const lines = text.split('\n').length;
  const w = textWidth(text, size) + size * 0.4 + 2 * pad;
  const h = size * LINE * lines + (opts.fill ? size * 0.3 : 0);
  const x = align === 'l' ? cx : align === 'r' ? cx - w : cx - w / 2;
  const y = valign === 't' ? cy : valign === 'b' ? cy - h : cy - h / 2;
  ctx.nodes.push({
    kind: 'text',
    x,
    y,
    w,
    h,
    text,
    size,
    color: opts.color ?? ctx.theme.font.color,
    bold: opts.bold,
    align,
    valign: 'm',
    fill: opts.fill,
    stroke: opts.stroke,
  });
}

/**
 * Fits text into a width by wrapping onto two lines and/or shrinking.
 *
 * Args:
 *   text: Single-line text.
 *   size: Preferred font size.
 *   width: Available width in points.
 *
 * Returns:
 *   The (possibly wrapped) text and the font size to use.
 */
export function fitText(text: string, size: number, width: number): { text: string; size: number } {
  const min = size * 0.7;
  const split = twoLines(text);
  for (let s = size; s >= min; s -= size * 0.05) {
    if (textWidth(text, s) <= width) return { text, size: s };
    if (split && textWidth(split, s) <= width) return { text: split, size: s };
  }
  return { text: split ?? text, size: min };
}

/** Splits text at the space closest to its middle, or returns null. */
function twoLines(text: string): string | null {
  const mid = text.length / 2;
  let best = -1;
  for (let i = 0; i < text.length; i++) if (text[i] === ' ' && (best < 0 || Math.abs(i - mid) < Math.abs(best - mid))) best = i;
  return best > 0 ? `${text.slice(0, best)}\n${text.slice(best + 1)}` : null;
}

/**
 * Formats a value with the chart's label settings.
 *
 * Args:
 *   ctx: Layout context.
 *   v: Value to format.
 *   signed: Prefix positives with `+`.
 *
 * Returns:
 *   The label text.
 */
export function fmt(ctx: Ctx, v: number, signed = false): string {
  return formatNumber(v, ctx.theme, ctx.spec.labels, signed);
}

/** Formats a share (0..1) as a percentage with the chart's decimals. */
export function pct(ctx: Ctx, share: number): string {
  return formatPercent(share, ctx.theme, ctx.spec.labels?.decimals ?? 0);
}

/**
 * Places a value label inside a segment when it fits; skips it otherwise.
 *
 * Args:
 *   ctx: Layout context.
 *   text: Label text.
 *   box: Segment rectangle.
 *   fill: Segment fill, used to choose a legible text colour.
 */
export function insideLabel(ctx: Ctx, text: string, box: Box, fill: string): void {
  if (box.h < ctx.fs * 1.25 || box.w < textWidth(text, ctx.fs) + 2) return;
  label(ctx, text, box.x + box.w / 2, box.y + box.h / 2, { color: contrastText(fill, ctx.theme.font.color) });
}

/** Returns the resolved colour for every series. */
export function seriesColors(ctx: Ctx): string[] {
  return (ctx.spec.series ?? []).map((s, i) => resolveColor(ctx.theme, s.color, i));
}

/**
 * Colour of one data point: its override, else the series colour.
 *
 * Args:
 *   ctx: Layout context.
 *   series: Series index.
 *   point: Value index.
 *   fallback: Series colour.
 */
export function pointColor(ctx: Ctx, series: number, point: number, fallback: string): string {
  const own = ctx.spec.series?.[series]?.pointColors?.[point];
  return own ? resolveColor(ctx.theme, own) : fallback;
}

/** The chart's axis options (normalised by `normalizeSpec`). */
export function axes(ctx: Ctx): Axes {
  return ctx.spec.axis as Axes;
}

/**
 * Draws title, subtitle and note and returns the area left for the chart.
 *
 * Args:
 *   ctx: Layout context.
 *   area: Full chart frame.
 *
 * Returns:
 *   The inner area.
 */
export function chrome(ctx: Ctx, area: Box): Box {
  const { spec, fs, theme } = ctx;
  const out = { ...area };
  if (spec.title) {
    const t = fitText(spec.title, fs * 1.3, area.w);
    label(ctx, t.text, area.x, area.y, { align: 'l', valign: 't', size: t.size, bold: true });
    const h = t.size * LINE * t.text.split('\n').length;
    out.y += h;
    out.h -= h;
  }
  if (spec.subtitle) {
    label(ctx, spec.subtitle, area.x, out.y, { align: 'l', valign: 't', color: theme.colors.muted });
    out.y += fs * LINE;
    out.h -= fs * LINE;
  }
  if (spec.title || spec.subtitle) {
    out.y += fs * 0.8;
    out.h -= fs * 0.8;
  }
  if (spec.note) {
    label(ctx, spec.note, area.x, area.y + area.h, { align: 'l', valign: 'b', size: fs * 0.85, color: theme.colors.muted });
    out.h -= fs * 0.85 * LINE + fs * 0.6;
  }
  return out;
}

/**
 * Draws the legend (if enabled) and returns the remaining area for the plot.
 *
 * Args:
 *   ctx: Layout context.
 *   area: Chart area.
 *   items: Legend entries in display order.
 *
 * Returns:
 *   The area left for the plot.
 */
export function legend(ctx: Ctx, area: Box, items: Array<{ name: string; color: string }>): Box {
  const pos = ctx.spec.legend;
  if (pos === 'none' || items.length === 0) return area;
  const fs = ctx.fs;
  const sw = fs * 0.8;
  const swatch = (x: number, y: number, color: string) =>
    ctx.nodes.push({ kind: 'rect', x, y: y + (fs * LINE - sw) / 2, w: sw, h: sw, fill: color });
  if (pos === 'right') {
    const colW = Math.max(...items.map((it) => textWidth(it.name, fs))) + sw + fs * 1.8;
    const x = area.x + area.w - colW;
    items.forEach((it, i) => {
      const y = area.y + i * fs * 1.6;
      swatch(x + fs * 0.5, y, it.color);
      label(ctx, it.name, x + fs * 0.5 + sw + fs * 0.3, y, { align: 'l', valign: 't' });
    });
    return { ...area, w: area.w - colW };
  }
  // Top or bottom: centred rows; long legends wrap onto further rows.
  const widths = items.map((it) => sw + fs * 0.3 + textWidth(it.name, fs) + fs * 1.5);
  const rows: number[][] = [[]];
  let rowW = 0;
  widths.forEach((w, i) => {
    if (rowW + w > area.w && rows[rows.length - 1].length) {
      rows.push([]);
      rowW = 0;
    }
    rows[rows.length - 1].push(i);
    rowW += w;
  });
  const lineH = fs * 1.6;
  const height = rows.length * lineH + fs * 0.4;
  const top = pos === 'top' ? area.y : area.y + area.h - rows.length * lineH;
  rows.forEach((row, r) => {
    const total = row.reduce((s, i) => s + widths[i], 0);
    let x = area.x + (area.w - total) / 2;
    const y = top + r * lineH;
    for (const i of row) {
      swatch(x, y, items[i].color);
      label(ctx, items[i].name, x + sw + fs * 0.3, y, { align: 'l', valign: 't' });
      x += widths[i];
    }
  });
  return pos === 'top' ? { ...area, y: area.y + height, h: area.h - height } : { ...area, h: area.h - height };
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
