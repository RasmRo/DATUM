/**
 * Marimekko charts: variable-width stacked columns.
 *
 * - `percent` (default): every column is 100% high; widths are the column
 *   totals, or `spec.widths` when given.
 * - `stacked`: heights are absolute values; widths come from `spec.widths`.
 */
import { formatPercent } from '../core/format.ts';
import { type Box, type Ctx, categoryLabels, fmt, insideLabel, label, seriesColors, textWidth } from './common.ts';

/**
 * Lays out a Mekko chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutMekko(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const series = spec.series ?? [];
  const cats = spec.categories ?? [];
  const colors = seriesColors(ctx);
  const percent = spec.variant !== 'stacked';
  const num = (v: unknown) => (typeof v === 'number' ? Math.max(0, v) : 0);

  const totals = cats.map((_, i) => series.reduce((s, se) => s + num(se.values[i]), 0));
  const widths = spec.widths ?? totals;
  const widthSum = widths.reduce((a, b) => a + b, 0) || 1;
  const maxTotal = Math.max(...totals) || 1;

  // Series names are labelled directly to the right of the last column.
  const showNames = spec.legend !== 'none';
  const nameW = showNames ? Math.max(...series.map((s) => textWidth(s.name, fs))) + fs : 0;
  const top = !percent && spec.labels?.totals ? fs * 1.6 : fs * 0.3;
  const plot = { x: area.x, y: area.y + top, w: area.w - nameW, h: area.h - top - fs * 3.2 };
  const gap = theme.chart.mekkoGap;
  const usable = plot.w - gap * (cats.length - 1);

  let x = plot.x;
  const centers: number[] = [];
  const bands: number[] = [];
  cats.forEach((_, i) => {
    const w = (widths[i] / widthSum) * usable;
    const colH = percent ? plot.h : (totals[i] / maxTotal) * plot.h;
    let yy = plot.y + plot.h;
    series.forEach((s, j) => {
      const v = num(s.values[i]);
      if (!v || !totals[i]) return;
      const h = (v / totals[i]) * colH;
      yy -= h;
      const box = { x, y: yy, w, h };
      ctx.nodes.push({ kind: 'rect', ...box, fill: colors[j], stroke: theme.colors.background });
      if (spec.labels?.values) insideLabel(ctx, percent ? formatPercent(v / totals[i], theme) : fmt(ctx, v), box, colors[j]);
      if (showNames && i === cats.length - 1) label(ctx, s.name, x + w + fs * 0.4, yy + h / 2, { align: 'l' });
    });
    if (!percent && spec.labels?.totals) label(ctx, fmt(ctx, totals[i]), x + w / 2, yy - fs * 0.15, { valign: 'b', bold: true });
    centers.push(x + w / 2);
    bands.push(w);
    x += w + gap;
  });

  const base = plot.y + plot.h;
  ctx.nodes.push({ kind: 'line', x1: plot.x, y1: base, x2: plot.x + plot.w, y2: base, stroke: theme.colors.axis, width: theme.chart.axisWidth });
  categoryLabels(ctx, centers, bands, base + fs * 0.4);
  // Second row: each column's width value, the Mekko's x-axis measure.
  centers.forEach((cx, i) => label(ctx, fmt(ctx, widths[i]), cx, base + fs * 1.8, { valign: 't', color: theme.colors.muted, size: fs * 0.9 }));
}
