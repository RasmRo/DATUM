/**
 * Pie and doughnut charts. One series; each category is a slice, drawn
 * clockwise from 12 o'clock.
 */
import { contrastText } from '../core/theme.ts';
import { type Box, type Ctx, fmt, label, legend, pct, pointColor, textWidth } from './common.ts';

/** Doughnut hole radius relative to the outer radius. */
const HOLE = 0.55;

/** Point on a circle; `a` is the angle clockwise from 12 o'clock. */
function at(cx: number, cy: number, r: number, a: number): [number, number] {
  return [cx + r * Math.sin(a), cy - r * Math.cos(a)];
}

/** Polygon approximation of an arc from angle `a0` to `a1`. */
function arc(cx: number, cy: number, r: number, a0: number, a1: number): Array<[number, number]> {
  const steps = Math.max(2, Math.ceil(((a1 - a0) / (2 * Math.PI)) * 96));
  return Array.from({ length: steps + 1 }, (_, k) => at(cx, cy, r, a0 + ((a1 - a0) * k) / steps));
}

/**
 * Lays out a pie or doughnut chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutPie(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const cats = spec.categories ?? [];
  const values = (spec.series?.[0]?.values ?? []).map((v) => (typeof v === 'number' ? Math.max(0, v) : 0));
  const total = values.reduce((a, b) => a + b, 0);
  const colors = cats.map((_, i) => pointColor(ctx, 0, i, theme.palette[i % theme.palette.length].toUpperCase()));
  const doughnut = spec.variant === 'doughnut';
  const named = spec.legend === 'none';

  const plot = legend(ctx, area, cats.map((c, i) => ({ name: c, color: colors[i] })));
  const texts = values.map((v, i) => {
    const value = spec.labels?.percent === false ? fmt(ctx, v) : pct(ctx, total ? v / total : 0);
    return named ? `${cats[i]}\n${value}` : value;
  });
  // Leave room around the circle for labels of slices too thin to hold them.
  const show = spec.labels?.values;
  const lineH = fs * 1.3;
  const tall = Math.max(...texts.map((t) => t.split('\n').length)) * lineH;
  const side = show ? Math.max(fs * 2, ...texts.map((t) => textWidth(t, fs))) + fs : fs;
  const r = Math.max(fs, Math.min(plot.w / 2 - side, plot.h / 2 - (show ? tall + fs * 0.6 : fs * 0.5)));
  const cx = plot.x + plot.w / 2;
  const cy = plot.y + plot.h / 2;
  const inner = doughnut ? r * HOLE : 0;
  const outside: Array<{ i: number; mid: number; y: number; h: number }> = [];

  let a0 = 0;
  values.forEach((v, i) => {
    if (!v || !total) return;
    const a1 = a0 + (v / total) * 2 * Math.PI;
    const outer = arc(cx, cy, r, a0, a1);
    const points = doughnut ? [...outer, ...arc(cx, cy, inner, a0, a1).reverse()] : [[cx, cy] as [number, number], ...outer];
    ctx.nodes.push({ kind: 'path', points, closed: true, fill: colors[i], stroke: theme.colors.background, width: 1, ref: { s: 0, p: i } });

    if (show) {
      const mid = (a0 + a1) / 2;
      const rl = doughnut ? (r + inner) / 2 : r * 0.62;
      const h = texts[i].split('\n').length * lineH;
      const room = (a1 - a0) * rl;
      const thick = doughnut ? r - inner : r * 0.6;
      if (room > textWidth(texts[i], fs) + fs * 0.4 && thick > h + fs * 0.2 && room > h + fs * 0.2) {
        const [lx, ly] = at(cx, cy, rl, mid);
        label(ctx, texts[i], lx, ly, { color: contrastText(colors[i], theme.font.color) });
      } else {
        outside.push({ i, mid, y: at(cx, cy, r + fs * 0.8, mid)[1], h });
      }
    }
    a0 = a1;
  });

  // Outside labels: spread each side top to bottom so they never overlap.
  for (const right of [true, false]) {
    const group = outside.filter((o) => Math.sin(o.mid) >= 0 === right).sort((p, q) => p.y - q.y);
    group.forEach((o, k) => {
      if (k) o.y = Math.max(o.y, group[k - 1].y + (group[k - 1].h + o.h) / 2);
    });
    const overflow = group.length ? group[group.length - 1].y + group[group.length - 1].h / 2 - (plot.y + plot.h) : 0;
    for (const o of group) {
      if (overflow > 0) o.y -= overflow;
      const [x1, y1] = at(cx, cy, r, o.mid);
      const x2 = cx + (right ? 1 : -1) * (Math.abs(Math.sin(o.mid)) * r + fs * 0.8);
      ctx.nodes.push({ kind: 'path', points: [[x1, y1], [x2, o.y]], closed: false, stroke: theme.colors.axis, width: theme.chart.axisWidth });
      label(ctx, texts[o.i], x2 + (right ? fs * 0.2 : -fs * 0.2), o.y, { align: right ? 'l' : 'r' });
    }
  }

  if (doughnut && spec.labels?.totals) {
    const text = fmt(ctx, total);
    label(ctx, text, cx, cy, { bold: true, size: Math.min(fs * 1.6, (inner * 1.6) / Math.max(1, textWidth(text, 1))) });
  }
}
