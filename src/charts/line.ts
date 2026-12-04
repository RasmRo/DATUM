/**
 * Line charts and stacked / 100% area charts.
 */
import { contrastText } from '../core/theme.ts';
import type { ChartSpec, MarkerShape, Node, Theme } from '../core/types.ts';
import { baseline, categoryLabels, categorySpace, decorations, decorationSpace, type Level, type Scale, secondaryScale, valueScale } from './axes.ts';
import { type Box, type Ctx, label, labelsShow, legend, pointColor, seriesColors, seriesNames, seriesNamesWidth, shareOf, valueText } from './common.ts';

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
  // Lines on the secondary axis have a scale of their own.
  const second = (j: number) => !isArea && series[j].axis === 'secondary';
  const numbers = (keep: (j: number) => boolean) => series.flatMap((s, j) => (keep(j) ? s.values.filter((v): v is number => typeof v === 'number') : []));
  const vals = isArea ? cum.flat() : numbers((j) => !second(j));
  const [min, max] = percent ? [0, 1] : [Math.min(0, ...vals), Math.max(0, ...vals)];

  const plot = legend(ctx, area, series.map((s, i) => ({ name: s.name, color: colors[i] })));
  const namesW = seriesNamesWidth(ctx, series.map((s) => s.name));
  const namesX = plot.x + plot.w - namesW + fs * 0.4;
  plot.w -= namesW;
  const top = decorationSpace(ctx) + fs * 1.6;
  plot.y += top;
  plot.h -= top + categorySpace(ctx, plot.w / cats.length);
  const y2 = secondaryScale(ctx, plot, numbers(second));
  const y = valueScale(ctx, plot, min, max, percent);
  const yOf = (j: number) => (y2 && second(j) ? y2 : y);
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
        const text = valueText(ctx, v, sums[i] ? v / sums[i] : null, labelsShow(spec));
        // Edge labels align inwards so they stay on their area.
        const align = i === 0 ? 'l' : i === xs.length - 1 ? 'r' : 'c';
        const nudge = align === 'l' ? fs * 0.2 : align === 'r' ? -fs * 0.2 : 0;
        label(ctx, text, x + nudge, y(cum[j][i]) + h / 2, { align, color: contrastText(colors[j], theme.font.color), role: 'label', ref: { s: j, p: i } });
      });
    });
  } else {
    series.forEach((_, j) => drawLine(ctx, j, xs, yOf(j), colors[j]));
  }

  baseline(ctx, plot.x, plot.x + plot.w, y(Math.max(y.min, Math.min(0, y.max))));
  categoryLabels(ctx, xs, band, plot.y + plot.h + fs * 0.4);

  // Where each point (or area edge) is, for step arrows and series names.
  const levelOf = (i: number, j = 0): Level | null => {
    if (isArea) return cum[j] ? { x: xs[i], y: y(cum[j][i]), value: cum[j][i], half: 0, mid: (y(cum[j][i]) + y(j ? cum[j - 1][i] : 0)) / 2 } : null;
    const v = series[j]?.values[i];
    return typeof v === 'number' ? { x: xs[i], y: yOf(j)(v), value: v, half: (markerOf(spec, theme, j)?.size ?? 0) / 2 + 1 } : null;
  };
  if (namesW) {
    const named = series.flatMap((s, j) => {
      const at = isArea ? cats.length - 1 : s.values.map((v, i) => (typeof v === 'number' ? i : -1)).filter((i) => i >= 0).pop();
      const l = at === undefined ? null : levelOf(at, j);
      return l ? [{ s: j, name: s.name, color: colors[j], y: l.mid ?? l.y }] : [];
    });
    seriesNames(ctx, namesX, named, plot.y, plot.y + plot.h);
  }

  const ref = isArea && !percent ? sums : series[0].values.map(num);
  const lift = !isArea && spec.labels?.values ? fs * 1.5 : 0;
  const tops = xs.map((_, i) => y(isArea ? cum[cum.length - 1][i] : Math.max(...series.map((s) => num(s.values[i])))) - lift);
  decorations(ctx, plot, xs, tops, ref, y, (i, j) => levelOf(i, j ?? (isArea ? series.length - 1 : 0)));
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
  const mark = markerOf(spec, theme, j);
  // The series' own line (a dashed forecast), else the theme's.
  const ls = spec.series![j].lineStyle;
  const width = ls?.width ?? theme.chart.lineWidth;
  const dash = ls?.dash === 'dot' ? 'dot' : ls?.dash === 'dash' ? true : undefined;
  // Split at nulls so gaps stay visible.
  let run: Array<[number, number]> = [];
  const flush = () => {
    if (run.length > 1) ctx.nodes.push({ kind: 'path', points: run, closed: false, stroke: color, width, ...(dash && { dash }), ref: { s: j, p: -1 } });
    run = [];
  };
  values.forEach((v, i) => (typeof v === 'number' ? run.push([xs[i], y(v)]) : flush()));
  flush();
  values.forEach((v, i) => {
    if (typeof v !== 'number') return;
    if (mark) ctx.nodes.push(markerNode(mark.shape, xs[i], y(v), mark.size, pointColor(ctx, j, i, color), { s: j, p: i }));
    if (!spec.labels?.values) return;
    const bubble = overBars ? { fill: theme.colors.background, size: fs * 0.9 } : {};
    label(ctx, valueText(ctx, v, shareOf(spec, j, i), labelsShow(spec)), xs[i], y(v) - (mark ? mark.size / 2 : 1) - fs * 0.15, { valign: 'b', ...bubble, role: 'label', ref: { s: j, p: i } });
  });
}

/**
 * The markers of a line series: its own (`lineStyle.marker`), else the
 * chart's (`markers`), else the theme's.
 *
 * Args:
 *   spec: The chart.
 *   theme: For the default shape and size.
 *   j: Series index.
 *
 * Returns:
 *   The shape and size in points; null when the line has no markers.
 */
export function markerOf(spec: ChartSpec, theme: Theme, j: number): { shape: Exclude<MarkerShape, 'none'>; size: number } | null {
  const ls = spec.series?.[j]?.lineStyle;
  const chart = spec.markers === false ? 'none' : typeof spec.markers === 'string' ? spec.markers : undefined;
  const shape = ls?.marker ?? chart ?? theme.chart.markerShape ?? 'circle';
  const size = ls?.markerSize ?? theme.chart.marker;
  return shape === 'none' || !(size > 0) ? null : { shape, size };
}

/**
 * One marker centred on a data point. Squares, diamonds and triangles are
 * sized to look as big as a circle of the same size.
 */
function markerNode(shape: Exclude<MarkerShape, 'none'>, cx: number, cy: number, size: number, fill: string, ref: { s: number; p: number }): Node {
  switch (shape) {
    case 'square': {
      const s = size * 0.9;
      return { kind: 'rect', x: cx - s / 2, y: cy - s / 2, w: s, h: s, fill, ref };
    }
    case 'diamond': {
      const r = size * 0.65;
      return { kind: 'path', points: [[cx, cy - r], [cx + r, cy], [cx, cy + r], [cx - r, cy]], closed: true, fill, preset: 'diamond', ref };
    }
    case 'triangle': {
      // Centred on its centroid, a third of the way up from the base.
      const [w, h] = [size * 1.2, size * 1.05];
      return { kind: 'path', points: [[cx, cy - (h * 2) / 3], [cx + w / 2, cy + h / 3], [cx - w / 2, cy + h / 3]], closed: true, fill, preset: 'triangle', ref };
    }
    default:
      return { kind: 'ellipse', x: cx - size / 2, y: cy - size / 2, w: size, h: size, fill, ref };
  }
}
