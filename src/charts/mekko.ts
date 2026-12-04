/**
 * Marimekko charts: variable-width stacked columns.
 *
 * - `percent` (default): every column is 100% high; widths are the column
 *   totals, or `spec.widths` when given.
 * - `stacked`: heights are absolute values; widths come from `spec.widths`.
 */
import { categoryLabels, categorySpace } from './axes.ts';
import { axes, type Box, type Ctx, fmt, insideLabel, label, labelsShow, legend, pointColor, seriesColors, textWidth, totalText, valueText } from './common.ts';

/**
 * Lays out a Mekko chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutMekko(ctx: Ctx, whole: Box): void {
  const { spec, theme, fs } = ctx;
  const series = spec.series ?? [];
  const cats = spec.categories ?? [];
  const colors = seriesColors(ctx);
  const percent = spec.variant !== 'stacked';
  const num = (v: unknown) => (typeof v === 'number' ? Math.max(0, v) : 0);

  const totals = cats.map((_, i) => series.reduce((s, se) => s + num(se.values[i]), 0));
  const grand = totals.reduce((t, v) => t + v, 0);
  // Columns as wide as their totals (negative numbers count as zero); equal
  // widths when nothing is left, rather than collapsing every column.
  const given = (spec.widths ?? totals).map(num);
  const widths = given.some((w) => w > 0) ? given : given.map(() => 1);
  const widthSum = widths.reduce((a, b) => a + b, 0) || 1;
  const maxTotal = Math.max(...totals) || 1;

  // "Beside": series named right of the last column; otherwise a legend (or none).
  const showNames = spec.legend === 'series';
  const area = showNames ? whole : legend(ctx, whole, series.map((s, j) => ({ name: s.name, color: colors[j] })));
  const nameW = showNames ? Math.max(...series.map((s) => textWidth(s.name, fs))) + fs : 0;
  const top = spec.labels?.totals ? fs * 1.6 : fs * 0.3;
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
      if (spec.labels?.values) insideLabel(ctx, valueText(ctx, v, v / totals[i], labelsShow(spec)), box, fill, { s: j, p: i });
      if (showNames && i === cats.length - 1) label(ctx, s.name, x + w + fs * 0.4, yy + h / 2, { align: 'l', role: 'legend', index: j });
    });
    if (spec.labels?.totals) label(ctx, totalText(ctx, totals[i], grand), x + w / 2, yy - fs * 0.15, { valign: 'b', bold: true, role: 'total', index: i });
    centers.push(x + w / 2);
    x += w + gap;
  });

  const base = plot.y + plot.h;
  if (axes(ctx).line) ctx.nodes.push({ kind: 'line', x1: plot.x, y1: base, x2: plot.x + plot.w, y2: base, stroke: theme.colors.axis, width: theme.chart.axisWidth, role: 'baseline' });
  categoryLabels(ctx, centers, bands, base + fs * 0.4);
  // Last row: each column's width value, the Mekko's x-axis measure.
  if (widthRow) {
    const rowY = area.y + area.h - widthRow + fs * 0.2;
    centers.forEach((cx, i) => label(ctx, fmt(ctx, widths[i]), cx, rowY, { valign: 't', color: theme.colors.muted, size: fs * 0.9, role: 'category-axis', index: i }));
  }
}
