/**
 * Layout helpers shared by all chart types: text metrics, labels, number
 * formatting, colours, titles and legends. Scales, axes and annotations are
 * in `axes.ts`.
 */
import { formatNumber, formatPercent } from '../core/format.ts';
import { contrastText, resolveColor } from '../core/theme.ts';
import type { Align, Axes, ChartSpec, Guides, LabelContent, Node, NodeMeta, Theme, VAlign } from '../core/types.ts';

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
  /** Where categories and values sit, for the editor (see `Scene.guides`). */
  guides?: Guides;
  /** The chart frame's size (for a free legend). */
  w?: number;
  h?: number;
}

/** Average glyph width relative to font size; good enough for sans-serif. */
const GLYPH = 0.55;
/** Line height relative to font size. */
export const LINE = 1.3;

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

/** Text options for `label`; `role`, `ref` and `index` tell editors what the text is. */
export interface LabelOptions extends NodeMeta {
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
    ...meta(opts),
  });
}

/** The editor hints of an options object, without undefined keys. */
export function meta(opts: NodeMeta): NodeMeta {
  const out: NodeMeta = {};
  if (opts.role) out.role = opts.role;
  if (opts.ref) out.ref = opts.ref;
  if (opts.index !== undefined) out.index = opts.index;
  return out;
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

/** What a chart's value labels show (`labels.show`); shares by default in 100% charts and pies. */
export function labelsShow(spec: ChartSpec): LabelContent {
  const l = spec.labels;
  if (l?.show) return l.show;
  return (spec.variant === 'percent' || spec.type === 'pie') && l?.percent !== false ? 'percent' : 'value';
}

/**
 * A label's text: the value, its share, or both (`12 (40%)`).
 *
 * Args:
 *   ctx: Layout context.
 *   value: The value.
 *   share: Its share (0..1); null when it has none (the value is shown).
 *   show: What to show.
 */
export function valueText(ctx: Ctx, value: number, share: number | null, show: LabelContent): string {
  if (show === 'value' || share === null || !Number.isFinite(share)) return fmt(ctx, value);
  if (show === 'percent') return pct(ctx, share);
  return `${fmt(ctx, value)} (${pct(ctx, share)})`;
}

/**
 * The text of a total: its value, its share of all totals, or both (`labels.totalsShow`).
 *
 * Args:
 *   ctx: Layout context.
 *   total: This total.
 *   all: The sum of all totals.
 */
export function totalText(ctx: Ctx, total: number, all: number): string {
  return valueText(ctx, total, all ? total / all : null, ctx.spec.labels?.totalsShow ?? 'value');
}

/**
 * The share of one value: of its category's total across the series of its
 * kind (columns, or lines) when there are several, else of its series' total.
 * Negative values count by their size.
 *
 * Args:
 *   spec: The chart.
 *   j: Series index.
 *   i: Category index.
 */
export function shareOf(spec: ChartSpec, j: number, i: number): number | null {
  const all = spec.series ?? [];
  const v = all[j]?.values[i];
  if (typeof v !== 'number') return null;
  const kind = all[j].type === 'line';
  const peers = all.filter((s) => (s.type === 'line') === kind);
  const size = (x: unknown) => (typeof x === 'number' ? Math.abs(x) : 0);
  const sum = peers.length > 1 ? peers.reduce((t, s) => t + size(s.values[i]), 0) : all[j].values.reduce<number>((t, x) => t + size(x), 0);
  return sum ? v / sum : null;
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
 *   ref: The data point.
 */
export function insideLabel(ctx: Ctx, text: string, box: Box, fill: string, ref?: NodeMeta['ref']): void {
  if (box.h < ctx.fs * 1.25 || box.w < textWidth(text, ctx.fs) + 2) return;
  label(ctx, text, box.x + box.w / 2, box.y + box.h / 2, { color: contrastText(fill, ctx.theme.font.color), role: 'label', ref });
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
 * Draws title, subtitle, note and axis titles and returns the area left for
 * the chart.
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
    label(ctx, t.text, area.x, area.y, { align: 'l', valign: 't', size: t.size, bold: true, role: 'title' });
    const h = t.size * LINE * t.text.split('\n').length;
    out.y += h;
    out.h -= h;
  }
  if (spec.subtitle) {
    label(ctx, spec.subtitle, area.x, out.y, { align: 'l', valign: 't', color: theme.colors.muted, role: 'subtitle' });
    out.y += fs * LINE;
    out.h -= fs * LINE;
  }
  if (spec.title || spec.subtitle) {
    out.y += fs * 0.8;
    out.h -= fs * 0.8;
  }
  if (spec.note) {
    label(ctx, spec.note, area.x, area.y + area.h, { align: 'l', valign: 'b', size: fs * 0.85, color: theme.colors.muted, role: 'note' });
    out.h -= fs * 0.85 * LINE + fs * 0.6;
  }
  return axisTitles(ctx, out);
}

/**
 * Draws the axis titles (charts with axes only): the one for the vertical
 * axis above the plot on the left, the one for the horizontal axis centred
 * below it.
 *
 * Returns:
 *   The area left for the chart.
 */
function axisTitles(ctx: Ctx, area: Box): Box {
  const { spec, fs, theme } = ctx;
  const a = typeof spec.axis === 'object' && spec.axis ? spec.axis : {};
  if (spec.type === 'pie' || spec.type === 'gantt' || !(a.title || a.categoryTitle)) return area;
  const out = { ...area };
  const horizontal = spec.type === 'bar' && spec.orientation === 'horizontal';
  // Index 0 is the value axis title, 1 the category axis title.
  const value = { text: a.title, index: 0 };
  const category = { text: a.categoryTitle, index: 1 };
  const [top, bottom] = horizontal ? [category, value] : [value, category];
  const step = fs * LINE + fs * 0.3;
  const style = { color: theme.colors.muted, role: 'axis-title' as const };
  if (top.text) {
    label(ctx, top.text, out.x, out.y, { ...style, align: 'l', valign: 't', index: top.index });
    out.y += step;
    out.h -= step;
  }
  if (bottom.text) {
    label(ctx, bottom.text, out.x + out.w / 2, out.y + out.h, { ...style, valign: 'b', index: bottom.index });
    out.h -= step;
  }
  return out;
}

/** A legend entry: a series (or a pie's category) and its colour. */
export interface LegendItem {
  name: string;
  color: string;
}

/**
 * Draws the legend (if enabled) and returns the remaining area for the plot.
 *
 * The entries flow in rows (top, bottom), a column (right) or a grid of
 * `legendColumns` per row. A free legend (`legend: "free"`) sits at
 * `legendAt` over the chart and takes no room from the plot. Series named
 * beside them (`legend: "series"`) are drawn by the chart types.
 *
 * Args:
 *   ctx: Layout context.
 *   area: Chart area.
 *   items: Legend entries in display order.
 *
 * Returns:
 *   The area left for the plot.
 */
export function legend(ctx: Ctx, area: Box, items: LegendItem[]): Box {
  const pos = ctx.spec.legend;
  // Series without a name (e.g. a blank row in the linked cells) get no entry;
  // the others keep their index.
  const index = items.map((_, i) => i).filter((i) => items[i].name.trim() !== '');
  items = index.map((i) => items[i]);
  if (pos === 'none' || pos === 'series' || items.length === 0) return area;
  const fs = ctx.fs;
  const sw = fs * 0.8;
  const lineH = fs * 1.6;
  const widths = items.map((it) => sw + fs * 0.3 + textWidth(it.name, fs) + fs * 1.5);
  const fixed = ctx.spec.legendColumns;
  // Rows of entry indices: a fixed number per row, or as many as fit.
  let rows: number[][];
  if (fixed || pos === 'right') {
    const n = Math.max(1, Math.min(items.length, fixed ?? 1));
    rows = [];
    for (let i = 0; i < items.length; i += n) rows.push(items.slice(i, i + n).map((_, k) => i + k));
  } else {
    const room = pos === 'free' ? (ctx.w ?? area.w) * 0.9 : area.w;
    rows = [[]];
    let rowW = 0;
    widths.forEach((w, i) => {
      if (rowW + w > room && rows[rows.length - 1].length) {
        rows.push([]);
        rowW = 0;
      }
      rows[rows.length - 1].push(i);
      rowW += w;
    });
  }
  // A grid lines its columns up; flowing rows are centred one by one.
  const grid = Boolean(fixed) || pos === 'right';
  const cols = Math.max(...rows.map((r) => r.length));
  const colW = Array.from({ length: cols }, (_, c) => Math.max(0, ...rows.map((r) => (r[c] !== undefined ? widths[r[c]] : 0))));
  const rowWidth = (r: number[]) => (grid ? colW.reduce((a, b) => a + b, 0) : r.reduce((t, i) => t + widths[i], 0));
  const boxW = Math.max(...rows.map(rowWidth)) - fs * 1.2;
  const boxH = rows.length * lineH;

  let x0: number;
  let y0: number;
  if (pos === 'free') {
    const at = ctx.spec.legendAt ?? { x: 0.7, y: 0.05 };
    const [W, H] = [ctx.w ?? area.x + area.w, ctx.h ?? area.y + area.h];
    x0 = Math.max(0, Math.min(W - boxW, at.x * W));
    y0 = Math.max(0, Math.min(H - boxH, at.y * H));
  } else if (pos === 'right') {
    x0 = area.x + area.w - boxW - fs * 0.2;
    y0 = area.y;
  } else {
    x0 = area.x + (area.w - boxW) / 2;
    y0 = pos === 'top' ? area.y : area.y + area.h - boxH;
  }
  rows.forEach((row, r) => {
    let x = grid || pos === 'free' ? x0 : area.x + (area.w - rowWidth(row) + fs * 1.2) / 2;
    const y = y0 + r * lineH;
    row.forEach((i, c) => {
      ctx.nodes.push({ kind: 'rect', x, y: y + (fs * LINE - sw) / 2, w: sw, h: sw, fill: items[i].color, role: 'legend', index: index[i] });
      label(ctx, items[i].name, x + sw + fs * 0.3, y, { align: 'l', valign: 't', role: 'legend', index: index[i] });
      x += grid ? colW[c] : widths[i];
    });
  });
  ctx.guides = { ...ctx.guides, legend: { x: x0, y: y0, w: boxW, h: boxH } };
  if (pos === 'free') return area;
  if (pos === 'right') return { ...area, w: area.w - boxW - fs * 1.2 };
  const height = boxH + fs * 0.4;
  return pos === 'top' ? { ...area, y: area.y + height, h: area.h - height } : { ...area, h: area.h - height };
}

/**
 * Names series right beside them (`legend: "series"`), in their colour,
 * spread apart so they don't overlap.
 *
 * Args:
 *   ctx: Layout context.
 *   x: Left edge of the names.
 *   items: Each series' index, name, colour and the height to put it at.
 *   top: Highest allowed position.
 *   bottom: Lowest allowed position.
 */
export function seriesNames(ctx: Ctx, x: number, items: Array<{ s: number; name: string; color: string; y: number }>, top: number, bottom: number): void {
  const h = ctx.fs * LINE;
  const sorted = items.filter((it) => it.name.trim()).sort((a, b) => a.y - b.y).map((it) => ({ ...it }));
  // Push down what overlaps the one above, then up what runs off the bottom.
  if (sorted.length) sorted[0].y = Math.max(sorted[0].y, top + h / 2);
  for (let i = 1; i < sorted.length; i++) sorted[i].y = Math.max(sorted[i].y, sorted[i - 1].y + h);
  if (sorted.length) sorted[sorted.length - 1].y = Math.min(sorted[sorted.length - 1].y, bottom - h / 2);
  for (let i = sorted.length - 2; i >= 0; i--) sorted[i].y = Math.min(sorted[i].y, sorted[i + 1].y - h);
  for (const it of sorted) {
    label(ctx, it.name, x, it.y, { align: 'l', color: it.color, bold: true, role: 'legend', index: it.s });
  }
}

/** Width needed right of the plot for series names (0 unless `legend: "series"`). */
export function seriesNamesWidth(ctx: Ctx, names: string[]): number {
  return ctx.spec.legend === 'series' && names.length ? Math.max(...names.map((n) => textWidth(n, ctx.fs))) + ctx.fs * 1.2 : 0;
}
