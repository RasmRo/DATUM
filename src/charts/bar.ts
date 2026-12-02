/**
 * Column charts: clustered, stacked and 100% stacked.
 */
import { formatPercent } from '../core/format.ts';
import {
  type Box,
  type Ctx,
  categoryLabels,
  decorations,
  decorationSpace,
  fmt,
  insideLabel,
  label,
  legend,
  seriesColors,
  valueAxis,
  yScale,
} from './common.ts';

/**
 * Lays out a column chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutBar(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const series = spec.series ?? [];
  const cats = spec.categories ?? [];
  const n = cats.length;
  const colors = seriesColors(ctx);
  const mode = spec.variant ?? 'clustered';
  const num = (v: unknown) => (typeof v === 'number' ? v : 0);

  // Stack sums per category (positive and negative separately).
  const pos = cats.map((_, i) => series.reduce((s, se) => s + Math.max(0, num(se.values[i])), 0));
  const neg = cats.map((_, i) => series.reduce((s, se) => s + Math.min(0, num(se.values[i])), 0));
  const all = series.flatMap((s) => s.values.map(num));

  let min: number;
  let max: number;
  if (mode === 'percent') [min, max] = [0, 1];
  else if (mode === 'stacked') [min, max] = [Math.min(0, ...neg), Math.max(0, ...pos)];
  else [min, max] = [Math.min(0, ...all), Math.max(0, ...all)];

  // Reserve room: legend (bottom), category labels, totals and decorations (top).
  const plot = legend(ctx, area, series.map((s, i) => ({ name: s.name, color: colors[i] })));
  const top = decorationSpace(ctx) + (spec.labels?.totals || mode === 'clustered' ? fs * 1.6 : fs * 0.3);
  plot.y += top;
  plot.h -= top + fs * 1.8;

  const y = spec.axis ? valueAxis(ctx, plot, min, max, mode === 'percent') : yScale(min, max, plot);
  const band = plot.w / n;
  const barW = band * (1 - theme.chart.gap);
  const centers = cats.map((_, i) => plot.x + band * (i + 0.5));
  const tops = centers.map(() => y(0));

  cats.forEach((_, i) => {
    const x0 = centers[i] - barW / 2;
    if (mode === 'clustered') {
      const w = barW / series.length;
      series.forEach((s, j) => {
        const v = s.values[i];
        if (typeof v !== 'number') return;
        const [y1, y2] = [y(Math.max(0, v)), y(Math.min(0, v))];
        const box = { x: x0 + j * w, y: y1, w: w * 0.96, h: Math.max(0.5, y2 - y1) };
        ctx.nodes.push({ kind: 'rect', ...box, fill: colors[j] });
        tops[i] = Math.min(tops[i], spec.labels?.values && v >= 0 ? y1 - fs * 1.5 : y1);
        if (spec.labels?.values) {
          const text = fmt(ctx, v);
          label(ctx, text, box.x + box.w / 2, v >= 0 ? y1 - fs * 0.15 : y2 + fs * 0.15, {
            valign: v >= 0 ? 'b' : 't',
            size: Math.min(fs, (box.w / (text.length * 0.55)) * 0.95),
          });
        }
      });
      return;
    }
    let up = 0;
    let down = 0;
    const scale = mode === 'percent' && pos[i] ? 1 / pos[i] : 1;
    series.forEach((s, j) => {
      const raw = s.values[i];
      if (typeof raw !== 'number' || raw === 0) return;
      const v = raw * scale;
      const from = v > 0 ? up : down;
      const to = from + v;
      if (v > 0) up = to;
      else down = to;
      const [y1, y2] = [y(Math.max(from, to)), y(Math.min(from, to))];
      const box = { x: x0, y: y1, w: barW, h: y2 - y1 };
      ctx.nodes.push({ kind: 'rect', ...box, fill: colors[j] });
      if (spec.labels?.values) {
        insideLabel(ctx, mode === 'percent' ? formatPercent(v, theme, spec.labels.decimals ?? 0) : fmt(ctx, raw), box, colors[j]);
      }
    });
    tops[i] = y(up);
    if (spec.labels?.totals) {
      label(ctx, fmt(ctx, pos[i] + neg[i]), centers[i], tops[i] - fs * 0.15, { valign: 'b', bold: true });
      tops[i] -= fs * 1.5;
    }
  });

  const base = y(Math.max(min, 0));
  ctx.nodes.push({ kind: 'line', x1: plot.x, y1: base, x2: plot.x + plot.w, y2: base, stroke: theme.colors.axis, width: theme.chart.axisWidth });
  categoryLabels(ctx, centers, band, plot.y + plot.h + fs * 0.4);

  const ref = mode === 'clustered' ? series[0].values.map(num) : cats.map((_, i) => pos[i] + neg[i]);
  decorations(ctx, plot, centers, tops, ref, y);
}
