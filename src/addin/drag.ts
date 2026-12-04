/**
 * Dragging in the preview, like on a whiteboard: the end of a CAGR or
 * difference arrow to another category (the label moves the whole arrow), a
 * step arrow anywhere along the chart, a value line to another value, the
 * legend anywhere. A press that moves only a few pixels stays a click and
 * opens the element's menu.
 */
import { atOf } from '../charts/axes.ts';
import type { ChartSpec, Guides } from '../core/types.ts';

/** Pointer travel, in CSS pixels, before a press becomes a drag. */
export const DRAG_START = 4;

/** Gives the chart for a pointer position, in chart points. */
export type Dragger = (x: number, y: number) => ChartSpec;

/**
 * What dragging an annotation does.
 *
 * Args:
 *   spec: The chart.
 *   guides: Where categories and values sit (`Scene.guides`).
 *   index: The annotation, in `spec.decorations`.
 *   x: Where the press started, in chart points (across the categories).
 *
 * Returns:
 *   The chart for each pointer position; null when it can't be dragged.
 */
export function dragDecoration(spec: ChartSpec, guides: Guides | undefined, index: number, x: number): Dragger | null {
  const d = spec.decorations?.[index];
  if (!d || !guides) return null;
  const changed = (fn: (s: ChartSpec) => void) => {
    const s = structuredClone(spec);
    fn(s);
    return s;
  };
  if (d.type === 'valueLine') {
    const scale = guides.value;
    if (!scale) return null;
    return (px, py) =>
      changed((s) => {
        const line = s.decorations![index] as typeof d;
        line.value = valueAt(scale, scale.axis === 'y' ? py : px);
        // "Average" was only true where it was added.
        if (line.label === 'Average') line.label = undefined;
      });
  }
  const c = guides.centers;
  if (!c || c.length < 2 || c[d.from] === undefined || c[d.to] === undefined) return null;
  if (d.type === 'step') {
    // The arrow moves along the chart (in tenths of a category); its ends stay.
    return (px) =>
      changed((s) => {
        const a = s.decorations![index];
        if (a.type === 'step') a.at = Math.max(-0.5, Math.min(c.length - 0.5, atOf(c, px)));
      });
  }
  const start = nearest(c, x);
  const span = Math.abs(c[d.to] - c[d.from]);
  // The middle (the label) moves the arrow; anywhere else moves the nearer end.
  const whole = Math.abs(x - (c[d.from] + c[d.to]) / 2) < span / 4;
  const end = Math.abs(x - c[d.from]) <= Math.abs(x - c[d.to]) ? 'from' : 'to';
  return (px) =>
    changed((s) => {
      const a = s.decorations![index] as typeof d;
      const at = nearest(c, px);
      if (whole) {
        const lo = Math.min(d.from, d.to);
        const hi = Math.max(d.from, d.to);
        const shift = Math.max(-lo, Math.min(c.length - 1 - hi, at - start));
        a.from = d.from + shift;
        a.to = d.to + shift;
      } else if (at !== (end === 'from' ? d.to : d.from)) a[end] = at;
      // Dragged past the other end: the arrow keeps pointing the same way.
      if (Math.sign(a.to - a.from) !== Math.sign(d.to - d.from)) [a.from, a.to] = [a.to, a.from];
    });
}

/**
 * What dragging the legend does: it becomes a free legend (`legend: "free"`)
 * that follows the pointer, kept inside the chart.
 *
 * Args:
 *   spec: The chart.
 *   guides: Where the legend is (`Scene.guides.legend`).
 *   size: The chart's width and height, in points.
 *   x: Where the press started, in chart points.
 *   y: Likewise.
 *
 * Returns:
 *   The chart for each pointer position; null when there is no legend to move.
 */
export function dragLegend(spec: ChartSpec, guides: Guides | undefined, size: { w: number; h: number }, x: number, y: number): Dragger | null {
  const box = guides?.legend;
  if (!box || spec.legend === 'none' || spec.legend === 'series' || spec.type === 'mekko') return null;
  const [dx, dy] = [x - box.x, y - box.y];
  const round = (v: number) => Math.round(Math.max(0, Math.min(1, v)) * 1000) / 1000;
  return (px, py) => {
    const s = structuredClone(spec);
    s.legend = 'free';
    s.legendAt = { x: round((px - dx) / size.w), y: round((py - dy) / size.h) };
    return s;
  };
}

/** The index of the centre nearest to a position. */
export function nearest(centers: number[], x: number): number {
  let best = 0;
  centers.forEach((c, i) => {
    if (Math.abs(c - x) < Math.abs(centers[best] - x)) best = i;
  });
  return best;
}

/**
 * The value at a position on the value axis, rounded to a power of ten near a twentieth of
 * the axis and kept on it.
 */
export function valueAt(scale: NonNullable<Guides['value']>, pos: number): number {
  const [p0, p1] = scale.at;
  const [v0, v1] = scale.is;
  const raw = p1 === p0 ? v0 : v0 + ((pos - p0) * (v1 - v0)) / (p1 - p0);
  const step = 10 ** Math.floor(Math.log10(Math.abs(v1 - v0) / 20 || 1));
  const v = Math.max(Math.min(v0, v1), Math.min(Math.max(v0, v1), Math.round(raw / step) * step));
  return Number(v.toPrecision(12));
}
