/**
 * Waterfall (bridge) charts.
 *
 * The first value is an absolute starting bar, later numbers are deltas and
 * `"="` draws a (sub)total of everything before it.
 */
import { resolveColor } from '../core/theme.ts';
import { baseline, categoryLabels, categorySpace, cutBars, decorations, decorationSpace, valueScale } from './axes.ts';
import { type Box, type Ctx, fmt, label } from './common.ts';

/** One bar of the bridge: the level it starts and ends at. */
interface Step {
  from: number;
  to: number;
  total: boolean;
}

/**
 * Resolves values into bar levels.
 *
 * Args:
 *   values: Start value, deltas and `"="` totals.
 *
 * Returns:
 *   One step per value.
 */
export function waterfallSteps(values: Array<number | null | '='>): Step[] {
  let level = 0;
  return values.map((v, i) => {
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
}

/**
 * Lays out a waterfall chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutWaterfall(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const cats = spec.categories ?? [];
  const steps = waterfallSteps(spec.series?.[0].values ?? []);
  const levels = steps.flatMap((s) => [s.from, s.to]);
  const [min, max] = [Math.min(0, ...levels), Math.max(0, ...levels)];

  const plot = { ...area };
  const top = decorationSpace(ctx) + fs * 1.6;
  const below = min < 0 ? fs * 1.4 : 0;
  plot.y += top;
  plot.h -= top + below + categorySpace(ctx, plot.w / cats.length);
  const y = valueScale(ctx, plot, min, max);
  const band = plot.w / cats.length;
  const barW = band * (1 - theme.chart.gap);
  const centers = cats.map((_, i) => plot.x + band * (i + 0.5));
  const custom = spec.series?.[0].pointColors ?? [];

  steps.forEach((s, i) => {
    const base = s.total ? theme.colors.total : s.to >= s.from ? theme.colors.positive : theme.colors.negative;
    const color = custom[i] ? resolveColor(theme, custom[i]!) : base;
    const [y1, y2] = [y(Math.max(s.from, s.to)), y(Math.min(s.from, s.to))];
    const x = centers[i] - barW / 2;
    ctx.nodes.push({ kind: 'rect', x, y: y1, w: barW, h: Math.max(0.5, y2 - y1), fill: color, ref: { s: 0, p: i } });
    if (i < steps.length - 1) {
      const yy = y(s.to);
      ctx.nodes.push({ kind: 'line', x1: x + barW, y1: yy, x2: centers[i + 1] - barW / 2, y2: yy, stroke: theme.colors.axis, width: theme.chart.axisWidth, role: 'connector' });
    }
    if (spec.labels?.values) {
      const delta = s.to - s.from;
      const up = s.total ? s.to >= 0 : delta >= 0;
      label(ctx, fmt(ctx, s.total ? s.to : delta, !s.total), centers[i], up ? y1 - fs * 0.15 : y2 + fs * 0.15, {
        valign: up ? 'b' : 't',
        bold: s.total,
        role: 'label',
        ref: { s: 0, p: i },
      });
    }
  });

  cutBars(ctx, y);
  baseline(ctx, plot.x, plot.x + plot.w, y(Math.max(y.min, Math.min(0, y.max))));
  categoryLabels(ctx, centers, band, plot.y + plot.h + below + fs * 0.4);
  const lift = spec.labels?.values ? fs * 1.5 : 0;
  const levelOf = (i: number) => (steps[i] ? { x: centers[i], y: y(steps[i].to), value: steps[i].to, half: barW / 2 } : null);
  decorations(ctx, plot, centers, steps.map((s) => y(Math.max(s.from, s.to)) - lift), steps.map((s) => s.to), y, levelOf);
}
