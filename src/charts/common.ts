/**
 * Layout helpers shared by all chart types: text metrics, labels, number
 * formatting, colours, titles and legends. Scales, axes and annotations are
 * in `axes.ts`.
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
