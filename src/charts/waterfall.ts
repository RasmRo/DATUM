/**
 * Waterfall (bridge) charts.
 *
 * The first value is an absolute starting bar, later numbers are deltas and
 * `"="` draws a (sub)total of everything before it.
 */
import { type Box, type Ctx, categoryLabels, decorations, decorationSpace, fmt, label, valueAxis, yScale } from './common.ts';

/**
 * Lays out a waterfall chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutWaterfall(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const values = spec.series?.[0].values ?? [];
  const cats = spec.categories ?? [];

  // Resolve each step to [from, to] levels.
  let level = 0;
  const steps = values.map((v, i) => {
    if (v === '=') return { from: 0, to: level, total: true };
    const d = typeof v === 'number' ? v : 0;
    if (i === 0) {
      level = d;
      return { from: 0, to: d, total: true };
    }
    const step = { from: level, to: level + d, total: false };
    level += d;
    return step;
  });
  const levels = steps.flatMap((s) => [s.from, s.to]);
  const [min, max] = [Math.min(0, ...levels), Math.max(0, ...levels)];

  const plot = { ...area };
  const top = decorationSpace(ctx) + fs * 1.6;
  plot.y += top;
  plot.h -= top + fs * 1.8 + (min < 0 ? fs * 1.4 : 0);
  const y = spec.axis ? valueAxis(ctx, plot, min, max) : yScale(min, max, plot);
  const band = plot.w / cats.length;
  const barW = band * (1 - theme.chart.gap);
  const centers = cats.map((_, i) => plot.x + band * (i + 0.5));

  steps.forEach((s, i) => {
    const color = s.total ? theme.colors.total : s.to >= s.from ? theme.colors.positive : theme.colors.negative;
    const [y1, y2] = [y(Math.max(s.from, s.to)), y(Math.min(s.from, s.to))];
    const x = centers[i] - barW / 2;
    ctx.nodes.push({ kind: 'rect', x, y: y1, w: barW, h: Math.max(0.5, y2 - y1), fill: color });
    if (i < steps.length - 1) {
      const yy = y(s.to);
      ctx.nodes.push({ kind: 'line', x1: x + barW, y1: yy, x2: centers[i + 1] - barW / 2, y2: yy, stroke: theme.colors.axis, width: theme.chart.axisWidth });
    }
    if (spec.labels?.values) {
      const delta = s.to - s.from;
      const up = s.total ? s.to >= 0 : delta >= 0;
      label(ctx, fmt(ctx, s.total ? s.to : delta, !s.total), centers[i], up ? y1 - fs * 0.15 : y2 + fs * 0.15, {
        valign: up ? 'b' : 't',
        bold: s.total,
      });
    }
  });

  const base = y(0);
  ctx.nodes.push({ kind: 'line', x1: plot.x, y1: base, x2: plot.x + plot.w, y2: base, stroke: theme.colors.axis, width: theme.chart.axisWidth });
  categoryLabels(ctx, centers, band, plot.y + plot.h + fs * 0.4 + (min < 0 ? fs * 1.4 : 0));
  const lift = spec.labels?.values ? fs * 1.5 : 0;
  decorations(ctx, plot, centers, steps.map((s) => y(Math.max(s.from, s.to)) - lift), steps.map((s) => s.to), y);
}
