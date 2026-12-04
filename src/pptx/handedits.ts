/**
 * Hand edits: changes made with PowerPoint's own tools to the shapes of a
 * DATUM chart, turned back into chart settings so the preview shows them and
 * the next redraw keeps them.
 *
 * Kept: the colour of a bar, segment or slice (as its point colour; all of a
 * series' points alike become the series colour), the colour of a series'
 * line, and per element role (or per series, or per element) the colour,
 * width and dash of lines (axis, gridlines, connectors, arrows) and the
 * colour, size and boldness of text. Deleted parts stay away (a label, the
 * legend, an annotation); a legend dragged elsewhere becomes a free legend
 * there, a step arrow dragged sideways stays where it was put.
 * Not kept: other moved or resized parts, gradients, shadows and the like.
 */
import { elementKeys } from '../charts/index.ts';
import type { Axes, ChartSpec, ElementStyle, PointRef } from '../core/types.ts';
import type { ShapePlan } from './native.ts';

/** Line patterns as DATUM knows them. */
export type Dash = 'solid' | 'dash' | 'dot';

/** How a drawn shape looks now, as PowerPoint reports it. Fields not read are undefined. */
export interface FoundShape {
  /** `#RRGGBB` of a solid fill; null for no fill or another kind of fill. */
  fill?: string | null;
  /** Null when the outline is hidden. */
  line?: { color: string; weight: number; dash: Dash } | null;
  font?: { color: string; size: number; bold: boolean };
}

/** Chart parts that can be switched off by deleting all of their shapes. */
export type Part =
  | 'legend'
  | 'values'
  | 'totals'
  | 'categories'
  | 'valueAxis'
  | 'gridlines'
  | 'baseline'
  | 'title'
  | 'subtitle'
  | 'note'
  | 'axisTitle'
  | 'categoryTitle'
  | 'secondaryTitle'
  | 'center';

/** One hand edit, in chart terms. */
export type HandEdit =
  | { kind: 'point'; ref: PointRef; color: string }
  /** A series recoloured, or (lines) drawn thicker, thinner, dashed or dotted. */
  | { kind: 'series'; s: number; color?: string; lineStyle?: { width?: number; dash?: Dash } }
  /** `key`: a role, a series' elements of a role, or one element (see `elementKeys`). */
  | { kind: 'style'; key: string; style: ElementStyle }
  /** Some elements were deleted: they stay hidden (`label:0:3`, `label:1`, `total:2`). */
  | { kind: 'hide'; key: string }
  /** Every shape of a part was deleted: the part is switched off. */
  | { kind: 'off'; part: Part }
  /** An annotation was deleted. */
  | { kind: 'remove'; index: number }
  /** The legend was dragged: a free legend, top-left corner as shares of the chart. */
  | { kind: 'legendAt'; x: number; y: number }
  /** A step arrow was dragged sideways: where it stands, in category steps. */
  | { kind: 'stepAt'; index: number; at: number };

/** Whether edits change what is drawn (so the chart has to be drawn again), not just how it looks. */
export function reshapes(edits: HandEdit[]): boolean {
  return edits.some((e) => e.kind !== 'point' && e.kind !== 'series' && e.kind !== 'style');
}

const same = (a?: string, b?: string) => (a ?? '').toUpperCase() === (b ?? '').toUpperCase();
const dashOf = (d: boolean | 'dot' | undefined): Dash => (d === 'dot' ? 'dot' : d ? 'dash' : 'solid');

/**
 * Finds what the user changed by hand.
 *
 * Args:
 *   plans: The shapes as DATUM drew them (with `of`).
 *   found: The same shapes as they are now, in the same order.
 *
 * Returns:
 *   The edits; empty when nothing DATUM can keep was changed.
 */
export function findEdits(plans: ShapePlan[], found: Array<FoundShape | undefined>): HandEdit[] {
  const out: HandEdit[] = [];
  const series = new Map<number, string>();
  // A line series' segments: their width and pattern now, when changed by hand.
  const lineLooks = new Map<number, { width?: number; dash?: Dash }>();
  // Per role: how many of its shapes were compared, and what changed on which element.
  type Tally = { compared: number; perSeries: Map<string, number>; changed: Array<{ key: string; series?: string; style: ElementStyle }> };
  const roles = new Map<string, Tally>();
  plans.forEach((p, i) => {
    const f = found[i];
    if (!f) return;
    const { role, ref } = p.of ?? {};
    if (!role) {
      if (ref && ref.p >= 0 && p.fill && f.fill && !same(f.fill, p.fill)) out.push({ kind: 'point', ref, color: f.fill.toUpperCase() });
      // A line chart's line is drawn in segments: any recoloured one recolours the series.
      if (ref && ref.p < 0 && p.line && f.line && !same(f.line.color, p.line.color)) series.set(ref.s, f.line.color.toUpperCase());
      if (ref && ref.p < 0 && p.line && f.line) {
        const look = { ...lineLooks.get(ref.s) };
        if (Math.abs(f.line.weight - p.line.weight) > 0.05) look.width = Math.round(f.line.weight * 100) / 100;
        if (f.line.dash !== dashOf(p.line.dash)) look.dash = f.line.dash;
        if (Object.keys(look).length) lineLooks.set(ref.s, look);
      }
      return;
    }
    const st: ElementStyle = {};
    let compared = false;
    if (p.line && f.line && (p.geometry === 'Line' || p.geometry === 'LineInverse')) {
      compared = true;
      if (!same(f.line.color, p.line.color)) st.color = f.line.color.toUpperCase();
      if (Math.abs(f.line.weight - p.line.weight) > 0.05) st.width = Math.round(f.line.weight * 100) / 100;
      if (f.line.dash !== dashOf(p.line.dash)) st.dash = f.line.dash;
    }
    if (p.text && f.font) {
      compared = true;
      if (!same(f.font.color, p.text.color)) st.color = f.font.color.toUpperCase();
      if (Math.abs(f.font.size - p.text.size) > 0.2) st.size = Math.round(f.font.size * 10) / 10;
      if (f.font.bold !== p.text.bold) st.bold = f.font.bold;
    }
    if (!compared) return;
    const r: Tally = roles.get(role) ?? { compared: 0, perSeries: new Map(), changed: [] };
    r.compared++;
    const keys = elementKeys(p.of!);
    // `label:1`: the labels of one series (a group of their own on the slide).
    const of = keys.length === 3 ? keys[1] : undefined;
    if (of) r.perSeries.set(of, (r.perSeries.get(of) ?? 0) + 1);
    if (Object.keys(st).length) r.changed.push({ key: keys[keys.length - 1], series: of, style: st });
    roles.set(role, r);
  });
  for (const [s, color] of series) out.push({ kind: 'series', s, color });
  for (const [s, lineStyle] of lineLooks) out.push({ kind: 'series', s, lineStyle });
  const alike = (list: Array<{ style: ElementStyle }>) => list.every((c) => JSON.stringify(c.style) === JSON.stringify(list[0].style));
  for (const [role, { compared, perSeries, changed }] of roles) {
    if (!changed.length) continue;
    // Every element of the role changed alike: that's the role's new look.
    if (changed.length === compared && alike(changed)) {
      out.push({ kind: 'style', key: role, style: changed[0].style });
      continue;
    }
    // Every element of one series alike (its group was formatted): that series' look.
    const left = [...changed];
    for (const [key, n] of perSeries) {
      const mine = changed.filter((c) => c.series === key);
      if (mine.length !== n || n < 2 || !alike(mine)) continue;
      out.push({ kind: 'style', key, style: mine[0].style });
      for (const c of mine) left.splice(left.indexOf(c), 1);
    }
    for (const c of left) out.push({ kind: 'style', key: c.key, style: c.style });
  }
  return out;
}

/**
 * Finds what the user deleted from a chart: each deleted element stays
 * hidden; a part whose shapes are all gone is switched off (the legend, the
 * value labels, the totals, ...); an annotation whose shapes are all gone is
 * removed. Data shapes (bars, slices) come back: the data says they exist.
 *
 * Args:
 *   plans: The shapes as DATUM drew them.
 *   present: Whether each of them is still there, in the same order.
 *
 * Returns:
 *   The edits; empty when nothing was deleted.
 */
export function findRemoved(plans: ShapePlan[], present: boolean[]): HandEdit[] {
  const out: HandEdit[] = [];
  // Per role (and per index or series): how many shapes were drawn and how many are left.
  const tally = new Map<string, { drawn: number; left: number }>();
  const count = (key: string, here: boolean) => {
    const t = tally.get(key) ?? { drawn: 0, left: 0 };
    t.drawn++;
    if (here) t.left++;
    tally.set(key, t);
  };
  plans.forEach((p, i) => {
    const role = p.of?.role;
    if (!role) return;
    for (const key of elementKeys(p.of!)) count(key, present[i]);
  });
  const gone = (key: string) => {
    const t = tally.get(key);
    return Boolean(t && t.drawn > 0 && t.left === 0);
  };
  const part = (role: string, what: Part) => {
    if (!gone(role)) return false;
    out.push({ kind: 'off', part: what });
    return true;
  };
  const keys = [...tally.keys()];
  // Each element of a role that may go alone: its own key, or its series' key when all of a series went.
  const hideEach = (role: string) => {
    const series = new Set<string>();
    for (const k of keys.filter((k) => k.startsWith(`${role}:`) && k.split(':').length === 2 && gone(k))) {
      if (keys.some((x) => x.startsWith(`${k}:`))) series.add(k);
    }
    for (const k of series) out.push({ kind: 'hide', key: k });
    for (const k of keys.filter((k) => k.startsWith(`${role}:`) && gone(k))) {
      const parts = k.split(':');
      if (series.has(k)) continue;
      if (parts.length === 3 && series.has(`${parts[0]}:${parts[1]}`)) continue;
      // Series keys only count as a whole (above); single elements on their own.
      if (parts.length === 2 && keys.some((x) => x.startsWith(`${k}:`))) continue;
      out.push({ kind: 'hide', key: k });
    }
  };
  if (!part('legend', 'legend')) hideEach('legend');
  if (!part('label', 'values')) hideEach('label');
  if (!part('total', 'totals')) hideEach('total');
  if (!part('category-axis', 'categories')) hideEach('category-axis');
  part('value-axis', 'valueAxis');
  part('gridline', 'gridlines');
  part('baseline', 'baseline');
  part('title', 'title');
  part('subtitle', 'subtitle');
  part('note', 'note');
  if (gone('connector')) out.push({ kind: 'hide', key: 'connector' });
  // The centre text; the disc behind a pie's centre goes with it.
  if (plans.some((p, i) => p.of?.role === 'center' && p.text && !present[i])) out.push({ kind: 'off', part: 'center' });
  for (const [index, what] of [[0, 'axisTitle'], [1, 'categoryTitle'], [2, 'secondaryTitle']] as const) if (gone(`axis-title:${index}`)) out.push({ kind: 'off', part: what });
  // Annotations whose shapes are all gone, last first (the indexes of the others stay).
  const removed = keys
    .filter((k) => /^decoration:\d+$/.test(k) && gone(k))
    .map((k) => Number(k.split(':')[1]))
    .sort((a, b) => b - a);
  for (const index of removed) out.push({ kind: 'remove', index });
  return out;
}

/**
 * Applies hand edits to a chart.
 *
 * Args:
 *   spec: The chart to change (not modified).
 *   edits: From `findEdits`.
 *   stored: The chart as it was drawn. When given, an edit is skipped where
 *     `spec` already differs from it: a change made in DATUM since is newer.
 *
 * Returns:
 *   The changed chart.
 */
export function applyEdits(spec: ChartSpec, edits: HandEdit[], stored?: ChartSpec): ChartSpec {
  if (!edits.length) return spec;
  const out = structuredClone(spec);
  const untouched = (a: unknown, b: unknown) => !stored || JSON.stringify(a) === JSON.stringify(b);
  // A whole series recoloured alike is a series colour, not one colour per point.
  const byPoint = new Map<number, Map<number, string>>();
  for (const e of edits) if (e.kind === 'point') byPoint.set(e.ref.s, (byPoint.get(e.ref.s) ?? new Map()).set(e.ref.p, e.color));
  for (const [s, points] of byPoint) {
    const se = out.series?.[s];
    if (!se) continue;
    const colors = new Set(points.values());
    if (points.size === se.values.length && colors.size === 1 && spec.type !== 'pie') {
      if (untouched(se.color, stored?.series?.[s]?.color)) {
        se.color = [...colors][0];
        se.pointColors = undefined;
      }
      continue;
    }
    for (const [p, color] of points) {
      // A missing colour and null both mean "the series colour".
      if (!untouched(se.pointColors?.[p] ?? null, stored?.series?.[s]?.pointColors?.[p] ?? null)) continue;
      const pc = se.pointColors ?? [];
      while (pc.length < se.values.length) pc.push(null);
      pc[p] = color;
      se.pointColors = pc;
    }
  }
  for (const e of edits) {
    if (e.kind === 'series') {
      const se = out.series?.[e.s];
      if (se && e.color && untouched(se.color, stored?.series?.[e.s]?.color)) se.color = e.color;
      if (se && e.lineStyle && untouched(se.lineStyle, stored?.series?.[e.s]?.lineStyle)) se.lineStyle = { ...se.lineStyle, ...e.lineStyle };
    } else if (e.kind === 'style') {
      if (!untouched(spec.style?.elements?.[e.key], stored?.style?.elements?.[e.key])) continue;
      out.style ??= {};
      out.style.elements ??= {};
      out.style.elements[e.key] = { ...out.style.elements[e.key], ...e.style };
    } else if (e.kind === 'hide') {
      out.style ??= {};
      out.style.elements ??= {};
      out.style.elements[e.key] = { ...out.style.elements[e.key], hidden: true };
    } else if (e.kind === 'off') {
      switchOff(out, e.part);
    } else if (e.kind === 'remove') {
      // Only when the annotations are still the ones drawn (indexes point at the same ones).
      if (!untouched(spec.decorations, stored?.decorations) || !out.decorations?.[e.index]) continue;
      out.decorations.splice(e.index, 1);
      if (!out.decorations.length) out.decorations = undefined;
    } else if (e.kind === 'legendAt') {
      out.legend = 'free';
      out.legendAt = { x: e.x, y: e.y };
    } else if (e.kind === 'stepAt') {
      const d = out.decorations?.[e.index];
      if (d?.type === 'step' && untouched(spec.decorations, stored?.decorations)) d.at = e.at;
    }
  }
  return out;
}

/** Switches a part of the chart off (its shapes were all deleted). */
function switchOff(s: ChartSpec, part: Part): void {
  const axis = (): Axes => {
    if (typeof s.axis !== 'object' || !s.axis) s.axis = { value: s.axis === true };
    return s.axis;
  };
  switch (part) {
    case 'legend':
      s.legend = 'none';
      break;
    case 'values':
      s.labels = { ...s.labels, values: false };
      break;
    case 'totals':
      s.labels = { ...s.labels, totals: false };
      break;
    case 'categories':
      axis().categories = false;
      break;
    case 'valueAxis':
      axis().value = false;
      break;
    case 'gridlines':
      axis().gridlines = false;
      break;
    case 'baseline':
      axis().line = false;
      break;
    case 'axisTitle':
      axis().title = undefined;
      break;
    case 'categoryTitle':
      axis().categoryTitle = undefined;
      break;
    case 'secondaryTitle':
      axis().secondaryTitle = undefined;
      break;
    case 'center':
      s.center = undefined;
      break;
    default:
      s[part] = undefined;
  }
}
