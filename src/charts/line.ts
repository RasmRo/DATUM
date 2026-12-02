/**
 * Line charts and stacked / 100% area charts.
 */
import { contrastText } from '../core/theme.ts';
import { baseline, categoryLabels, categorySpace, decorations, decorationSpace, type Scale, valueScale } from './axes.ts';
import { type Box, type Ctx, fmt, label, legend, pct, pointColor, seriesColors } from './common.ts';

const num = (v: unknown) => (typeof v === 'number' ? v : 0);

/**
 * Lays out a line chart or an area chart (`spec.type === 'area'`).
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutLine(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const series = spec.series ?? [];
  const cats = spec.categories ?? [];
  const colors = seriesColors(ctx);
  const isArea = spec.type === 'area';
  const percent = isArea && spec.variant === 'percent';

  // For areas, stack the series: cum[j][i] is the top of series j at category i.
  const sums = cats.map((_, i) => series.reduce((s, se) => s + num(se.values[i]), 0));
  const cum: number[][] = [];
  if (isArea) {
    series.forEach((s, j) =>
      cum.push(cats.map((_, i) => (j ? cum[j - 1][i] : 0) + num(s.values[i]) / (percent && sums[i] ? sums[i] : 1))),
    );
  }
  const vals = isArea ? cum.flat() : series.flatMap((s) => s.values.filter((v): v is number => typeof v === 'number'));
  const [min, max] = percent ? [0, 1] : [Math.min(0, ...vals), Math.max(0, ...vals)];

  const plot = legend(ctx, area, series.map((s, i) => ({ name: s.name, color: colors[i] })));
  const top = decorationSpace(ctx) + fs * 1.6;
  plot.y += top;
  plot.h -= top + categorySpace(ctx, plot.w / cats.length);
  const y = valueScale(ctx, plot, min, max, percent);
  const band = plot.w / cats.length;
  const xs = cats.map((_, i) => plot.x + band * (i + 0.5));

  if (isArea) {
    series.forEach((s, j) => {
      const upper = xs.map((x, i): [number, number] => [x, y(cum[j][i])]);
      const lower = xs.map((x, i): [number, number] => [x, y(j ? cum[j - 1][i] : 0)]).reverse();
      ctx.nodes.push({ kind: 'path', points: [...upper, ...lower], closed: true, fill: colors[j], ref: { s: j, p: -1 } });
      if (!spec.labels?.values) return;
      xs.forEach((x, i) => {
        const v = s.values[i];
        const h = y(j ? cum[j - 1][i] : 0) - y(cum[j][i]);
        if (typeof v !== 'number' || h < fs * 1.3) return;
        const text = percent && spec.labels?.percent !== false ? pct(ctx, v / (sums[i] || 1)) : fmt(ctx, v);
        // Edge labels align inwards so they stay on their area.
        const align = i === 0 ? 'l' : i === xs.length - 1 ? 'r' : 'c';
        const nudge = align === 'l' ? fs * 0.2 : align === 'r' ? -fs * 0.2 : 0;
        label(ctx, text, x + nudge, y(cum[j][i]) + h / 2, { align, color: contrastText(colors[j], theme.font.color) });
      });
    });
  } else {
    series.forEach((_, j) => drawLine(ctx, j, xs, y, colors[j]));
  }

  baseline(ctx, plot.x, plot.x + plot.w, y(Math.max(y.min, Math.min(0, y.max))));
  categoryLabels(ctx, xs, band, plot.y + plot.h + fs * 0.4);

  const ref = isArea && !percent ? sums : series[0].values.map(num);
  const lift = !isArea && spec.labels?.values ? fs * 1.5 : 0;
  const tops = xs.map((_, i) => y(isArea ? cum[cum.length - 1][i] : Math.max(...series.map((s) => num(s.values[i])))) - lift);
  decorations(ctx, plot, xs, tops, ref, y);
}

/**
 * Draws one series as a line with markers and value labels. Used by line
 * charts and by line series in combination (column + line) charts.
 *
 * Args:
 *   ctx: Layout context.
 *   j: Series index.
 *   xs: Category centre x positions.
 *   y: Value scale.
 *   color: Series colour.
 *   overBars: Labels get a background so they stay legible over columns.
 */
export function drawLine(ctx: Ctx, j: number, xs: number[], y: Scale, color: string, overBars = false): void {
  const { spec, theme, fs } = ctx;
  const values = spec.series![j].values;
  const markers = spec.markers !== false && theme.chart.marker > 0;
  // Split at nulls so gaps stay visible.
  let run: Array<[number, number]> = [];
  const flush = () => {
    if (run.length > 1) ctx.nodes.push({ kind: 'path', points: run, closed: false, stroke: color, width: theme.chart.lineWidth, ref: { s: j, p: -1 } });
    run = [];
  };
  values.forEach((v, i) => (typeof v === 'number' ? run.push([xs[i], y(v)]) : flush()));
  flush();
  const m = theme.chart.marker;
  values.forEach((v, i) => {
    if (typeof v !== 'number') return;
    if (markers) ctx.nodes.push({ kind: 'ellipse', x: xs[i] - m / 2, y: y(v) - m / 2, w: m, h: m, fill: pointColor(ctx, j, i, color), ref: { s: j, p: i } });
    if (!spec.labels?.values) return;
    const bubble = overBars ? { fill: theme.colors.background, size: fs * 0.9 } : {};
    label(ctx, fmt(ctx, v), xs[i], y(v) - (markers ? m / 2 : 1) - fs * 0.15, { valign: 'b', ...bubble });
  });
}
