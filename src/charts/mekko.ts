/**
 * Marimekko charts: variable-width stacked columns.
 *
 * - `percent` (default): every column is 100% high; widths are the column
 *   totals, or `spec.widths` when given.
 * - `stacked`: heights are absolute values; widths come from `spec.widths`.
 */
import { categoryLabels, categorySpace } from './axes.ts';
import { axes, type Box, type Ctx, fmt, insideLabel, label, pct, pointColor, seriesColors, textWidth } from './common.ts';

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
  const widthRow = axes(ctx).categories ? fs * 1.5 : 0;
  const plot = { x: area.x, y: area.y + top, w: area.w - nameW, h: 0 };
  const gap = theme.chart.mekkoGap;
  const usable = plot.w - gap * (cats.length - 1);
  const bands = widths.map((w) => (w / widthSum) * usable);
  plot.h = area.h - top - categorySpace(ctx, bands) - widthRow;

  let x = plot.x;
  const centers: number[] = [];
  cats.forEach((_, i) => {
    const w = bands[i];
    const colH = percent ? plot.h : (totals[i] / maxTotal) * plot.h;
    let yy = plot.y + plot.h;
    series.forEach((s, j) => {
      const v = num(s.values[i]);
      if (!v || !totals[i]) return;
      const h = (v / totals[i]) * colH;
      yy -= h;
      const box = { x, y: yy, w, h };
      const fill = pointColor(ctx, j, i, colors[j]);
      ctx.nodes.push({ kind: 'rect', ...box, fill, stroke: theme.colors.background, ref: { s: j, p: i } });
      if (spec.labels?.values) insideLabel(ctx, percent && spec.labels.percent !== false ? pct(ctx, v / totals[i]) : fmt(ctx, v), box, fill);
      if (showNames && i === cats.length - 1) label(ctx, s.name, x + w + fs * 0.4, yy + h / 2, { align: 'l' });
    });
    if (!percent && spec.labels?.totals) label(ctx, fmt(ctx, totals[i]), x + w / 2, yy - fs * 0.15, { valign: 'b', bold: true });
    centers.push(x + w / 2);
    x += w + gap;
  });

  const base = plot.y + plot.h;
  if (axes(ctx).line) ctx.nodes.push({ kind: 'line', x1: plot.x, y1: base, x2: plot.x + plot.w, y2: base, stroke: theme.colors.axis, width: theme.chart.axisWidth });
  categoryLabels(ctx, centers, bands, base + fs * 0.4);
  // Last row: each column's width value, the Mekko's x-axis measure.
  if (widthRow) {
    const rowY = area.y + area.h - widthRow + fs * 0.2;
    centers.forEach((cx, i) => label(ctx, fmt(ctx, widths[i]), cx, rowY, { valign: 't', color: theme.colors.muted, size: fs * 0.9 }));
  }
}
