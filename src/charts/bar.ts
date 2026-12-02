/**
 * Column and bar charts: clustered, stacked and 100% stacked, vertical
 * (columns) or horizontal (bars).
 */
import {
  axes,
  baseline,
  type Box,
  categoryLabels,
  categorySpace,
  type Ctx,
  decorations,
  decorationSpace,
  fitText,
  fmt,
  insideLabel,
  label,
  legend,
  linear,
  pct,
  pointColor,
  seriesColors,
  textWidth,
  valueRange,
  valueScale,
} from './common.ts';

const num = (v: unknown) => (typeof v === 'number' ? v : 0);

/** Per-category stack sums and the value range, shared by both orientations. */
function measure(ctx: Ctx) {
  const series = ctx.spec.series ?? [];
  const cats = ctx.spec.categories ?? [];
  const mode = ctx.spec.variant ?? 'clustered';
  const pos = cats.map((_, i) => series.reduce((s, se) => s + Math.max(0, num(se.values[i])), 0));
  const neg = cats.map((_, i) => series.reduce((s, se) => s + Math.min(0, num(se.values[i])), 0));
  const all = series.flatMap((s) => s.values.map(num));
  let range: [number, number];
  if (mode === 'percent') range = [0, 1];
  else if (mode === 'stacked') range = [Math.min(0, ...neg), Math.max(0, ...pos)];
  else range = [Math.min(0, ...all), Math.max(0, ...all)];
  return { series, cats, mode, pos, neg, range };
}

/** Label text for a segment: share in 100% charts (unless disabled), else value. */
function segmentText(ctx: Ctx, raw: number, share: number, percentMode: boolean): string {
  return percentMode && ctx.spec.labels?.percent !== false ? pct(ctx, share) : fmt(ctx, raw);
}

/**
 * Lays out a column or bar chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutBar(ctx: Ctx, area: Box): void {
  if (ctx.spec.orientation === 'horizontal') return layoutHorizontal(ctx, area);
  const { spec, theme, fs } = ctx;
  const { series, cats, mode, pos, neg, range } = measure(ctx);
  const colors = seriesColors(ctx);

  const plot = legend(ctx, area, series.map((s, i) => ({ name: s.name, color: colors[i] })));
  const top = decorationSpace(ctx) + (spec.labels?.totals || mode === 'clustered' ? fs * 1.6 : fs * 0.3);
  // Labels under negative clustered bars need room above the category row.
  const below = mode === 'clustered' && spec.labels?.values && range[0] < 0 ? fs * 1.5 : 0;
  plot.y += top;
  plot.h -= top + below + categorySpace(ctx, plot.w / cats.length);

  const y = valueScale(ctx, plot, range[0], range[1], mode === 'percent');
  const band = plot.w / cats.length;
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
        ctx.nodes.push({ kind: 'rect', ...box, fill: pointColor(ctx, j, i, colors[j]), ref: { s: j, p: i } });
        tops[i] = Math.min(tops[i], spec.labels?.values && v >= 0 ? y1 - fs * 1.5 : y1);
        if (spec.labels?.values) {
          const text = fmt(ctx, v);
          label(ctx, text, box.x + box.w / 2, v >= 0 ? y1 - fs * 0.15 : y2 + fs * 0.15, {
            valign: v >= 0 ? 'b' : 't',
            size: Math.min(fs, (box.w / textWidth(text, 1)) * 0.95),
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
      const fill = pointColor(ctx, j, i, colors[j]);
      ctx.nodes.push({ kind: 'rect', ...box, fill, ref: { s: j, p: i } });
      if (spec.labels?.values) insideLabel(ctx, segmentText(ctx, raw, v, mode === 'percent'), box, fill);
    });
    tops[i] = y(up);
    if (spec.labels?.totals) {
      label(ctx, fmt(ctx, pos[i] + neg[i]), centers[i], tops[i] - fs * 0.15, { valign: 'b', bold: true });
      tops[i] -= fs * 1.5;
    }
  });

  baseline(ctx, plot.x, plot.x + plot.w, y(Math.max(y.min, Math.min(0, y.max))));
  categoryLabels(ctx, centers, band, plot.y + plot.h + below + fs * 0.4);
  const ref = mode === 'clustered' ? series[0].values.map(num) : cats.map((_, i) => pos[i] + neg[i]);
  decorations(ctx, plot, centers, tops, ref, y);
}

/** Horizontal bars: categories top to bottom, values left to right. */
function layoutHorizontal(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const { series, cats, mode, pos, neg, range } = measure(ctx);
  const colors = seriesColors(ctx);
  const a = axes(ctx);

  const plot = legend(ctx, area, series.map((s, i) => ({ name: s.name, color: colors[i] })));
  const catW = a.categories ? Math.min(plot.w * 0.3, Math.max(...cats.map((c) => textWidth(c, fs)))) + fs * 0.6 : 0;
  const outside = mode === 'clustered' ? spec.labels?.values : spec.labels?.totals;
  const longest = outside ? Math.max(...cats.map((_, i) => textWidth(fmt(ctx, mode === 'clustered' ? Math.max(...series.map((s) => num(s.values[i]))) : pos[i] + neg[i]), fs))) : 0;
  const [lo, hi, ticks] = valueRange(ctx, range[0], range[1]);
  const tick = (t: number) => (mode === 'percent' ? pct(ctx, t) : fmt(ctx, t));
  // Right margin: outside labels, or half of the last tick label.
  const right = Math.max(outside ? longest + fs * 0.5 : 0, a.value ? textWidth(tick(hi), fs) / 2 + fs * 0.3 : 0);
  plot.x += catW;
  plot.w -= catW + right;
  if (a.value) plot.h -= fs * 1.8;

  const x = linear(lo, hi, plot.x, plot.x + plot.w);
  for (const t of ticks) {
    if (a.gridlines) ctx.nodes.push({ kind: 'line', x1: x(t), y1: plot.y, x2: x(t), y2: plot.y + plot.h, stroke: theme.colors.grid, width: 0.5 });
    if (a.value) label(ctx, tick(t), x(t), plot.y + plot.h + fs * 0.4, { valign: 't', color: theme.colors.muted });
  }

  const band = plot.h / cats.length;
  const barH = band * (1 - theme.chart.gap);
  cats.forEach((cat, i) => {
    const cy = plot.y + band * (i + 0.5);
    if (a.categories) {
      const f = fitText(cat, fs, catW - fs * 0.6);
      label(ctx, f.text, plot.x - fs * 0.5, cy, { align: 'r', size: f.size });
    }
    const y0 = cy - barH / 2;
    if (mode === 'clustered') {
      const h = barH / series.length;
      series.forEach((s, j) => {
        const v = s.values[i];
        if (typeof v !== 'number') return;
        const [x1, x2] = [x(Math.min(0, v)), x(Math.max(0, v))];
        const box = { x: x1, y: y0 + j * h, w: Math.max(0.5, x2 - x1), h: h * 0.94 };
        ctx.nodes.push({ kind: 'rect', ...box, fill: pointColor(ctx, j, i, colors[j]), ref: { s: j, p: i } });
        if (spec.labels?.values) {
          label(ctx, fmt(ctx, v), v >= 0 ? x2 + fs * 0.3 : x1 - fs * 0.3, box.y + box.h / 2, {
            align: v >= 0 ? 'l' : 'r',
            size: Math.min(fs, box.h / 1.3),
          });
        }
      });
      return;
    }
    let right = 0;
    let left = 0;
    const scale = mode === 'percent' && pos[i] ? 1 / pos[i] : 1;
    series.forEach((s, j) => {
      const raw = s.values[i];
      if (typeof raw !== 'number' || raw === 0) return;
      const v = raw * scale;
      const from = v > 0 ? right : left;
      const to = from + v;
      if (v > 0) right = to;
      else left = to;
      const box = { x: x(Math.min(from, to)), y: y0, w: x(Math.max(from, to)) - x(Math.min(from, to)), h: barH };
      const fill = pointColor(ctx, j, i, colors[j]);
      ctx.nodes.push({ kind: 'rect', ...box, fill, ref: { s: j, p: i } });
      if (spec.labels?.values) insideLabel(ctx, segmentText(ctx, raw, v, mode === 'percent'), box, fill);
    });
    if (spec.labels?.totals) label(ctx, fmt(ctx, pos[i] + neg[i]), x(right) + fs * 0.3, cy, { align: 'l', bold: true });
  });

  if (a.line) {
    const x0 = x(Math.max(lo, Math.min(0, hi)));
    ctx.nodes.push({ kind: 'line', x1: x0, y1: plot.y, x2: x0, y2: plot.y + plot.h, stroke: theme.colors.axis, width: theme.chart.axisWidth });
  }
  for (const d of spec.decorations ?? []) {
    if (d.type !== 'valueLine') continue;
    ctx.nodes.push({ kind: 'line', x1: x(d.value), y1: plot.y, x2: x(d.value), y2: plot.y + plot.h, stroke: theme.colors.muted, width: theme.chart.axisWidth, dash: true });
    if (d.label) label(ctx, d.label, x(d.value) + fs * 0.3, plot.y, { align: 'l', valign: 't', size: fs * 0.9, color: theme.colors.muted });
  }
}
