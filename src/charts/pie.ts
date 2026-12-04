/**
 * Pie and doughnut charts. One series; each category is a slice, drawn
 * clockwise from 12 o'clock.
 */
import { contrastText } from '../core/theme.ts';
import { type Box, type Ctx, fitText, label, labelsShow, legend, LINE, pointColor, textWidth, totalText, valueText } from './common.ts';

/** Doughnut hole radius relative to the outer radius. */
const HOLE = 0.55;
/** A pie's centre field (total, text) radius relative to the outer radius. */
const DISC = 0.42;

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
  // "Beside": each slice named next to it (with its value); "Off": no names at all.
  const named = spec.legend === 'series';
  const withValues = spec.labels?.values !== false;
  const centre = Boolean(spec.labels?.totals || spec.center?.trim());

  const plot = legend(ctx, area, cats.map((c, i) => ({ name: c, color: colors[i] })));
  const texts = values.map((v, i) => {
    const value = valueText(ctx, v, total ? v / total : null, labelsShow(spec));
    if (!named) return value;
    return withValues ? `${cats[i]}\n${value}` : cats[i];
  });
  // Leave room around the circle for labels of slices too thin to hold them.
  const show = withValues || named;
  const lineH = fs * 1.3;
  const tall = Math.max(...texts.map((t) => t.split('\n').length)) * lineH;
  const side = show ? Math.max(fs * 2, ...texts.map((t) => textWidth(t, fs))) + fs : fs;
  const r = Math.max(fs, Math.min(plot.w / 2 - side, plot.h / 2 - (show ? tall + fs * 0.6 : fs * 0.5)));
  const cx = plot.x + plot.w / 2;
  const cy = plot.y + plot.h / 2;
  const inner = doughnut ? r * HOLE : 0;
  // A pie with a centre field: labels sit further out, around it.
  const disc = !doughnut && centre ? r * DISC : 0;
  const outside: Array<{ i: number; mid: number; y: number; h: number }> = [];

  let a0 = 0;
  values.forEach((v, i) => {
    if (!v || !total) return;
    const a1 = a0 + (v / total) * 2 * Math.PI;
    const outer = arc(cx, cy, r, a0, a1);
    const points = doughnut ? [...outer, ...arc(cx, cy, inner, a0, a1).reverse()] : [[cx, cy] as [number, number], ...outer];
    const wedge = { cx, cy, r, inner, a0, a1 };
    ctx.nodes.push({ kind: 'path', points, closed: true, fill: colors[i], stroke: theme.colors.background, width: 1, ref: { s: 0, p: i }, wedge });

    if (show) {
      const mid = (a0 + a1) / 2;
      const rl = doughnut ? (r + inner) / 2 : disc ? (r + disc) / 2 : r * 0.62;
      const h = texts[i].split('\n').length * lineH;
      const room = (a1 - a0) * rl;
      const thick = doughnut ? r - inner : disc ? r - disc : r * 0.6;
      if (room > textWidth(texts[i], fs) + fs * 0.4 && thick > h + fs * 0.2 && room > h + fs * 0.2) {
        const [lx, ly] = at(cx, cy, rl, mid);
        label(ctx, texts[i], lx, ly, { color: contrastText(colors[i], theme.font.color), role: 'label', ref: { s: 0, p: i } });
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
      const ref = { s: 0, p: o.i };
      ctx.nodes.push({ kind: 'path', points: [[x1, y1], [x2, o.y]], closed: false, stroke: theme.colors.axis, width: theme.chart.axisWidth, role: 'label', ref });
      label(ctx, texts[o.i], x2 + (right ? fs * 0.2 : -fs * 0.2), o.y, { align: right ? 'l' : 'r', role: 'label', ref });
    }
  }

  if (centre) centreField(ctx, cx, cy, doughnut ? inner : disc, total, !doughnut);
}

/**
 * The centre of a doughnut (or a disc in the middle of a pie): the total,
 * bold, and the chart's `center` text under it; either one alone is centred.
 *
 * Args:
 *   ctx: Layout context.
 *   cx: Centre.
 *   cy: Centre.
 *   radius: Radius of the hole (or disc).
 *   total: Sum of the slices.
 *   disc: Draw a disc in the background colour first (pies have no hole).
 */
function centreField(ctx: Ctx, cx: number, cy: number, radius: number, total: number, disc: boolean): void {
  const { spec, theme, fs } = ctx;
  if (radius < fs) return;
  if (disc) ctx.nodes.push({ kind: 'ellipse', x: cx - radius, y: cy - radius, w: radius * 2, h: radius * 2, fill: theme.colors.background, role: 'center' });
  const room = radius * 1.6;
  const sum = spec.labels?.totals ? totalText(ctx, total, total) : '';
  const words = spec.center?.trim() ? fitText(spec.center.trim(), fs * 0.9, room) : null;
  const big = sum ? Math.min(fs * 1.6, (room / Math.max(1, textWidth(sum, 1))) * 0.95) : 0;
  const sumH = sum ? big * LINE : 0;
  const wordsH = words ? words.size * LINE * words.text.split('\n').length : 0;
  let y = cy - (sumH + wordsH) / 2;
  if (sum) {
    label(ctx, sum, cx, y, { valign: 't', bold: true, size: big, role: 'total' });
    y += sumH;
  }
  if (words) label(ctx, words.text, cx, y, { valign: 't', size: words.size, color: theme.colors.muted, role: 'center' });
}
