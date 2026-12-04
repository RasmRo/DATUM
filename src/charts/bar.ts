/**
 * Column and bar charts: clustered, stacked and 100% stacked, vertical
 * (columns) or horizontal (bars).
 */
import { baseline, categoryLabels, categorySpace, cutBars, tickText, decorations, decorationSpace, type Level, scaleFor, secondaryScale, valueRange, valueScale } from './axes.ts';
import { axes, type Box, type Ctx, fitText, insideLabel, label, labelsShow, legend, pct, pointColor, seriesColors, seriesNames, seriesNamesWidth, shareOf, textWidth, totalText, valueText } from './common.ts';
import { drawLine, markerOf } from './line.ts';

const num = (v: unknown) => (typeof v === 'number' ? v : 0);

/**
 * Splits series into columns and lines (combination charts) and computes
 * per-category stack sums and the value range, for both orientations.
 * Lines are only drawn on vertical clustered or stacked charts.
 */
function measure(ctx: Ctx) {
  const all = ctx.spec.series ?? [];
  const cats = ctx.spec.categories ?? [];
  const mode = ctx.spec.variant ?? 'clustered';
  const combo = ctx.spec.orientation !== 'horizontal' && mode !== 'percent';
  const indexed = all.map((s, j) => ({ s, j }));
  const bars = indexed.filter(({ s }) => !combo || s.type !== 'line');
  const lines = indexed.filter(({ s }) => combo && s.type === 'line');
  const pos = cats.map((_, i) => bars.reduce((t, { s }) => t + Math.max(0, num(s.values[i])), 0));
  const neg = cats.map((_, i) => bars.reduce((t, { s }) => t + Math.min(0, num(s.values[i])), 0));
  const numbers = (list: typeof lines) => list.flatMap(({ s }) => s.values.filter((v): v is number => typeof v === 'number'));
  // Lines on the secondary axis have a scale of their own.
  const secondary = lines.filter(({ s }) => s.axis === 'secondary');
  const lineVals = numbers(lines.filter(({ s }) => s.axis !== 'secondary'));
  let range: [number, number];
  if (mode === 'percent') range = [0, 1];
  else if (mode === 'stacked') range = [Math.min(0, ...neg, ...lineVals), Math.max(0, ...pos, ...lineVals)];
  else {
    const vals = [...bars.flatMap(({ s }) => s.values.map(num)), ...lineVals];
    range = [Math.min(0, ...vals), Math.max(0, ...vals)];
  }
  return { series: all, bars, lines, secondary, secondaryVals: numbers(secondary), cats, mode, pos, neg, range };
}

/** Clustered bars: the gap between the bars of one category, as a share of a bar's slot. */
function innerGap(ctx: Ctx): number {
  return Math.max(0, Math.min(0.9, ctx.theme.chart.seriesGap ?? 0.04));
}

/** Label text for a segment: its value, its share of the column, or both (`labels.show`). */
function segmentText(ctx: Ctx, raw: number, column: number): string {
  return valueText(ctx, raw, column ? raw / column : null, labelsShow(ctx.spec));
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
  const { series, bars, lines, secondaryVals, cats, mode, pos, neg, range } = measure(ctx);
  // All columns together, for totals shown as shares.
  const grand = cats.reduce((t, _, i) => t + pos[i] + neg[i], 0);
  const colors = seriesColors(ctx);

  const plot = legend(ctx, area, series.map((s, i) => ({ name: s.name, color: colors[i] })));
  // Series named beside the last column (or the ends of their lines).
  const namesW = seriesNamesWidth(ctx, series.map((s) => s.name));
  const namesX = plot.x + plot.w - namesW + fs * 0.4;
  plot.w -= namesW;
  const top = decorationSpace(ctx) + (spec.labels?.totals || mode === 'clustered' || lines.length ? fs * 1.6 : fs * 0.3);
  // Labels under negative clustered bars need room above the category row.
  const below = mode === 'clustered' && spec.labels?.values && range[0] < 0 ? fs * 1.5 : 0;
  plot.y += top;
  plot.h -= top + below + categorySpace(ctx, plot.w / cats.length);

  const y2 = secondaryScale(ctx, plot, secondaryVals);
  const y = valueScale(ctx, plot, range[0], range[1], mode === 'percent');
  const yOf = (j: number) => (y2 && series[j].axis === 'secondary' ? y2 : y);
  const band = plot.w / cats.length;
  const barW = band * (1 - theme.chart.gap);
  const centers = cats.map((_, i) => plot.x + band * (i + 0.5));
  const tops = centers.map(() => y(0));
  // Where each bar or segment ends, for step arrows: per category, per series.
  const levels: Array<Map<number, Level>> = cats.map(() => new Map());
  const columnLevel: Array<Level | null> = cats.map(() => null);

  cats.forEach((_, i) => {
    const x0 = centers[i] - barW / 2;
    if (mode === 'clustered') {
      const w = barW / Math.max(1, bars.length);
      bars.forEach(({ s, j }, k) => {
        const v = s.values[i];
        if (typeof v !== 'number') return;
        const [y1, y2] = [y(Math.max(0, v)), y(Math.min(0, v))];
        const inner = w * (1 - innerGap(ctx));
        const box = { x: x0 + k * w + (w - inner) / 2, y: y1, w: inner, h: Math.max(0.5, y2 - y1) };
        ctx.nodes.push({ kind: 'rect', ...box, fill: pointColor(ctx, j, i, colors[j]), ref: { s: j, p: i } });
        levels[i].set(j, { x: box.x + box.w / 2, y: v >= 0 ? y1 : y2, value: v, half: box.w / 2 });
        tops[i] = Math.min(tops[i], spec.labels?.values && v >= 0 ? y1 - fs * 1.5 : y1);
        if (spec.labels?.values) {
          const text = valueText(ctx, v, shareOf(spec, j, i), labelsShow(spec));
          label(ctx, text, box.x + box.w / 2, v >= 0 ? y1 - fs * 0.15 : y2 + fs * 0.15, {
            valign: v >= 0 ? 'b' : 't',
            size: Math.min(fs, (box.w / textWidth(text, 1)) * 0.95),
            role: 'label',
            ref: { s: j, p: i },
          });
        }
      });
      return;
    }
    let up = 0;
    let down = 0;
    const scale = mode === 'percent' && pos[i] ? 1 / pos[i] : 1;
    bars.forEach(({ s, j }) => {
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
      levels[i].set(j, { x: centers[i], y: y(to), value: to, half: barW / 2, mid: (y1 + y2) / 2 });
      if (spec.labels?.values) insideLabel(ctx, segmentText(ctx, raw, pos[i] - neg[i]), box, fill, { s: j, p: i });
    });
    tops[i] = y(up);
    columnLevel[i] = { x: centers[i], y: y(up > 0 || !down ? up : down), value: mode === 'percent' ? 1 : pos[i] + neg[i], half: barW / 2 };
    if (spec.labels?.totals) {
      label(ctx, totalText(ctx, pos[i] + neg[i], grand), centers[i], tops[i] - fs * 0.15, { valign: 'b', bold: true, role: 'total', index: i });
      tops[i] -= fs * 1.5;
    }
  });

  cutBars(ctx, y);

  // Combination charts: line series on top of the columns.
  for (const { s, j } of lines) {
    const ys = yOf(j);
    drawLine(ctx, j, centers, ys, colors[j], true);
    s.values.forEach((v, i) => {
      if (typeof v !== 'number') return;
      tops[i] = Math.min(tops[i], ys(v) - (spec.labels?.values ? fs * 1.5 : fs * 0.4));
      levels[i].set(j, { x: centers[i], y: ys(v), value: v, half: (markerOf(spec, theme, j)?.size ?? 0) / 2 + 1 });
    });
  }

  baseline(ctx, plot.x, plot.x + plot.w, y(Math.max(y.min, Math.min(0, y.max))));
  categoryLabels(ctx, centers, band, plot.y + plot.h + below + fs * 0.4);
  if (namesW) {
    const last = cats.length - 1;
    const named = [
      ...bars.map(({ s, j }) => {
        const l = levels[last].get(j);
        return l && { s: j, name: s.name, color: colors[j], y: l.mid ?? l.y };
      }),
      ...lines.map(({ s, j }) => {
        const at = s.values.map((v, i) => (typeof v === 'number' ? i : -1)).filter((i) => i >= 0).pop();
        return at !== undefined && { s: j, name: s.name, color: colors[j], y: yOf(j)(s.values[at] as number) };
      }),
    ].filter((x): x is { s: number; name: string; color: string; y: number } => Boolean(x));
    seriesNames(ctx, namesX, named, plot.y, plot.y + plot.h);
  }
  const ref = mode === 'clustered' ? (bars[0] ?? lines[0]).s.values.map(num) : cats.map((_, i) => pos[i] + neg[i]);
  const first = bars[0]?.j;
  decorations(ctx, plot, centers, tops, ref, y, (i, j) => (j === undefined ? (mode === 'clustered' ? (levels[i].get(first ?? 0) ?? null) : columnLevel[i]) : (levels[i]?.get(j) ?? null)));
}

/** Horizontal bars: categories top to bottom, values left to right. */
function layoutHorizontal(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const { series, cats, mode, pos, neg, range } = measure(ctx);
  const grand = cats.reduce((t, _, i) => t + pos[i] + neg[i], 0);
  const colors = seriesColors(ctx);
  const a = axes(ctx);

  const plot = legend(ctx, area, series.map((s, i) => ({ name: s.name, color: colors[i] })));
  const catW = a.categories ? Math.min(plot.w * 0.3, Math.max(...cats.map((c) => textWidth(c, fs)))) + fs * 0.6 : 0;
  const outside = mode === 'clustered' ? spec.labels?.values : spec.labels?.totals;
  // Labels right of the bars (clustered) or totals: room for the longest.
  const outsideTexts = (i: number) =>
    mode === 'clustered'
      ? series.map((s, j) => (typeof s.values[i] === 'number' ? valueText(ctx, s.values[i] as number, shareOf(spec, j, i), labelsShow(spec)) : ''))
      : [totalText(ctx, pos[i] + neg[i], grand)];
  const longest = outside ? Math.max(0, ...cats.flatMap((_, i) => outsideTexts(i).map((t) => textWidth(t, fs)))) : 0;
  const [lo, hi, ticks] = valueRange(ctx, range[0], range[1]);
  const tick = (t: number) => (mode === 'percent' ? pct(ctx, t) : tickText(ctx, t, ticks));
  // Right margin: outside labels, or half of the last tick label.
  const right = Math.max(outside ? longest + fs * 0.5 : 0, a.value ? textWidth(tick(hi), fs) / 2 + fs * 0.3 : 0);
  plot.x += catW;
  plot.w -= catW + right;
  if (a.value) plot.h -= fs * 1.8;

  const x = scaleFor(ctx, lo, hi, plot.x, plot.x + plot.w);
  if (x.linear) ctx.guides = { ...ctx.guides, value: { axis: 'x', at: [x(lo), x(hi)], is: [lo, hi] } };
  for (const t of ticks) {
    if (a.gridlines) ctx.nodes.push({ kind: 'line', x1: x(t), y1: plot.y, x2: x(t), y2: plot.y + plot.h, stroke: theme.colors.grid, width: 0.5, role: 'gridline' });
    if (a.value) label(ctx, tick(t), x(t), plot.y + plot.h + fs * 0.4, { valign: 't', color: theme.colors.muted, role: 'value-axis' });
  }

  const band = plot.h / cats.length;
  const barH = band * (1 - theme.chart.gap);
  cats.forEach((cat, i) => {
    const cy = plot.y + band * (i + 0.5);
    if (a.categories) {
      const f = fitText(cat, fs, catW - fs * 0.6);
      label(ctx, f.text, plot.x - fs * 0.5, cy, { align: 'r', size: f.size, role: 'category-axis', index: i });
    }
    const y0 = cy - barH / 2;
    if (mode === 'clustered') {
      const h = barH / series.length;
      series.forEach((s, j) => {
        const v = s.values[i];
        if (typeof v !== 'number') return;
        const [x1, x2] = [x(Math.min(0, v)), x(Math.max(0, v))];
        const inner = h * (1 - innerGap(ctx));
        const box = { x: x1, y: y0 + j * h + (h - inner) / 2, w: Math.max(0.5, x2 - x1), h: inner };
        ctx.nodes.push({ kind: 'rect', ...box, fill: pointColor(ctx, j, i, colors[j]), ref: { s: j, p: i } });
        if (spec.labels?.values) {
          label(ctx, valueText(ctx, v, shareOf(spec, j, i), labelsShow(spec)), v >= 0 ? x2 + fs * 0.3 : x1 - fs * 0.3, box.y + box.h / 2, {
            align: v >= 0 ? 'l' : 'r',
            size: Math.min(fs, box.h / 1.3),
            role: 'label',
            ref: { s: j, p: i },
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
      if (spec.labels?.values) insideLabel(ctx, segmentText(ctx, raw, pos[i] - neg[i]), box, fill, { s: j, p: i });
    });
    if (spec.labels?.totals) label(ctx, totalText(ctx, pos[i] + neg[i], grand), x(right) + fs * 0.3, cy, { align: 'l', bold: true, role: 'total', index: i });
  });

  cutBars(ctx, x, false);
  if (a.line) {
    const x0 = x(Math.max(lo, Math.min(0, hi)));
    ctx.nodes.push({ kind: 'line', x1: x0, y1: plot.y, x2: x0, y2: plot.y + plot.h, stroke: theme.colors.axis, width: theme.chart.axisWidth, role: 'baseline' });
  }
  (spec.decorations ?? []).forEach((d, index) => {
    if (d.type !== 'valueLine') return;
    const role = 'decoration' as const;
    ctx.nodes.push({ kind: 'line', x1: x(d.value), y1: plot.y, x2: x(d.value), y2: plot.y + plot.h, stroke: theme.colors.muted, width: theme.chart.axisWidth, dash: true, role, index });
    if (d.label) label(ctx, d.label, x(d.value) + fs * 0.3, plot.y, { align: 'l', valign: 't', size: fs * 0.9, color: theme.colors.muted, role, index });
  });
}
