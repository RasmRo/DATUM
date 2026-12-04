/**
 * Plans a chart as shapes for PowerPoint's add-in shape API, so the task pane
 * can redraw a chart in place instead of replacing the whole slide.
 *
 * The API (PowerPointApi 1.4 shapes, 1.8 groups) has preset shapes, straight
 * lines and text boxes, but no free-form shapes or arrowheads. Open paths
 * therefore become line segments and arrowheads small triangles. Pie slices
 * become PowerPoint's Pie and Block Arc shapes, opened to the right angle
 * with adjustments (PowerPointApi 1.10). Other filled free-form areas (area
 * charts) can't be drawn: `planShapes` returns null and the caller rewrites
 * the slide instead.
 *
 * Each shape gets a short signature so a redraw can tell which shapes of an
 * existing chart changed and update only those.
 */
import type { ChartSpec, Frame, Node, NodeMeta, Scene, Wedge } from '../core/types.ts';

/** Name of the invisible rectangle that marks a chart's frame inside its group. */
export const ANCHOR = 'DATUM frame';

/** Shape kinds; all but `Line` and `TextBox` are PowerPoint geometric shape types. */
export type Geometry =
  | 'Rectangle'
  | 'RoundRectangle'
  | 'Ellipse'
  | 'Diamond'
  | 'Triangle'
  | 'FlowChartMerge'
  | 'LineInverse'
  | 'Line'
  | 'TextBox'
  | 'Pie'
  | 'BlockArc'
  | 'Donut';

/** One letter per geometry, the start of a shape's signature. */
const CODES: Record<Geometry, string> = {
  Rectangle: 'R',
  RoundRectangle: 'Q',
  Ellipse: 'E',
  Diamond: 'D',
  Triangle: 'T',
  FlowChartMerge: 'M',
  LineInverse: 'I',
  Line: 'L',
  TextBox: 'X',
  Pie: 'P',
  BlockArc: 'B',
  Donut: 'O',
};

/** One shape to add, in slide coordinates (points). */
export interface ShapePlan {
  geometry: Geometry;
  left: number;
  top: number;
  width: number;
  height: number;
  /** Solid fill; no fill when absent. */
  fill?: string;
  /** Outline; none when absent. */
  line?: { color: string; weight: number; dash?: boolean | 'dot' };
  /** Degrees clockwise (needs PowerPointApi 1.10). */
  rotation?: number;
  /**
   * Pie, Block Arc and Donut (needs PowerPointApi 1.10): `angles` from start
   * to end in degrees clockwise from 3 o'clock, `ring` the ring's thickness
   * as a share of the shape's size (at most 0.5).
   */
  adjust?: { angles?: [number, number]; ring?: number };
  text?: {
    value: string;
    font: string;
    size: number;
    color: string;
    bold: boolean;
    align: 'Left' | 'Center' | 'Right';
    valign: 'Top' | 'Middle' | 'Bottom';
    /** Left and right inner margin. */
    inset: number;
  };
  /** The shape's name in PowerPoint's Selection Pane; unique within the chart. */
  name?: string;
  /**
   * The group inside the chart the shape belongs to (`Legend`, `Labels:
   * Sales`, `Step 1`), so the user can select, move and format those
   * shapes together; none for shapes on their own.
   */
  group?: string;
  /** The chart element the shape draws (role, data point, index), for reading hand edits back. */
  of?: NodeMeta;
}

/** What the host supports beyond PowerPointApi 1.8. */
export interface PlanOptions {
  /** Shape rotation (PowerPointApi 1.10), for arrowheads that aren't vertical. */
  rotation?: boolean;
  /** Shape adjustments (PowerPointApi 1.10), for pie and doughnut slices. */
  adjustments?: boolean;
}

/**
 * The name of a chart's group, shown in PowerPoint's Selection Pane.
 *
 * Args:
 *   spec: The chart.
 *
 * Returns:
 *   `DATUM chart`, followed by the title if there is one.
 */
export function chartName(spec: ChartSpec): string {
  const title = spec.title?.replace(/\s+/g, ' ').trim();
  return title ? `DATUM chart: ${title.length > 48 ? `${title.slice(0, 47)}…` : title}` : 'DATUM chart';
}

const r2 = (v: number) => Math.round(v * 100) / 100;
const ALIGN = { l: 'Left', c: 'Center', r: 'Right' } as const;
const VALIGN = { t: 'Top', m: 'Middle', b: 'Bottom' } as const;

/**
 * Plans the shapes of a chart.
 *
 * Args:
 *   scene: The chart drawing, relative to the frame's top-left corner.
 *   frame: Where the chart sits on the slide.
 *   opts: Optional API capabilities.
 *   spec: The chart, for naming shapes and groups after its series,
 *     categories and annotations.
 *
 * Returns:
 *   The shapes in drawing order, starting with the invisible frame anchor,
 *   the members of each group next to each other; or null if the chart
 *   needs shapes the API can't draw.
 */
export function planShapes(scene: Scene, frame: Frame, opts: PlanOptions = {}, spec?: ChartSpec): ShapePlan[] | null {
  const plans: ShapePlan[] = [{ geometry: 'Rectangle', left: frame.x, top: frame.y, width: scene.w, height: scene.h, name: ANCHOR }];
  for (const node of scene.nodes) {
    const shapes = planNode(node, frame.x, frame.y, scene.font, opts);
    if (!shapes) return null;
    const of = metaOf(node);
    const group = groupOf(node, spec);
    const base = shapeName(node, spec);
    plans.push(...shapes.map((s) => ({ ...s, ...(of && { of }), ...(group && { group }), name: base + partName(node, s) })));
  }
  return nameUniquely(contiguous(plans)).map((p) => ({ ...p, left: r2(p.left), top: r2(p.top), width: r2(p.width), height: r2(p.height) }));
}

const DECORATIONS = { cagr: 'CAGR', difference: 'Difference', valueLine: 'Value line', step: 'Step' } as const;

/** The name of the group a drawn element goes into, if it has one. */
function groupOf(n: Node, spec?: ChartSpec): string | undefined {
  const series = (s: number) => spec?.series?.[s]?.name?.trim() || `Series ${s + 1}`;
  switch (n.role) {
    case undefined:
      if (!n.ref) return undefined;
      if (spec?.type === 'pie') return 'Slices';
      if (spec?.type === 'waterfall') return 'Bars';
      return `Series: ${series(n.ref.s)}`;
    case 'label':
      return spec?.type === 'pie' || spec?.type === 'waterfall' || !n.ref ? 'Labels' : `Labels: ${series(n.ref.s)}`;
    case 'total':
      return 'Totals';
    case 'legend':
      return 'Legend';
    case 'category-axis':
      return 'Category labels';
    case 'value-axis':
      return n.index === 1 ? 'Right axis' : 'Value axis';
    case 'gridline':
      return 'Gridlines';
    case 'connector':
      return 'Connectors';
    case 'center':
      return 'Centre';
    case 'decoration': {
      const all = spec?.decorations ?? [];
      const d = all[n.index ?? -1];
      if (!d) return `Annotation ${(n.index ?? 0) + 1}`;
      // Numbered per kind: the first step is "Step 1", whatever comes before it.
      return `${DECORATIONS[d.type]} ${all.slice(0, n.index! + 1).filter((x) => x.type === d.type).length}`;
    }
    default:
      return undefined;
  }
}

/** A shape's name: what it shows, e.g. `Sales 2024`, `Label Sales 2024`, `Total 2024`. */
function shapeName(n: Node, spec?: ChartSpec): string {
  const cat = (i?: number) => (i !== undefined && i >= 0 ? spec?.categories?.[i] ?? String(i + 1) : '');
  const series = (s: number) => spec?.series?.[s]?.name?.trim() || `Series ${s + 1}`;
  const point = n.ref ? [spec?.type === 'pie' || spec?.type === 'waterfall' ? '' : series(n.ref.s), cat(n.ref.p)].filter(Boolean).join(' ') : '';
  const role = n.role;
  if (!role) return point || 'Shape';
  if (role === 'label') return `Label ${point}`.trim();
  if (role === 'total') return `Total ${cat(n.index)}`.trim();
  if (role === 'category-axis') return `Category ${cat(n.index)}`.trim();
  if (role === 'legend') return `Legend ${n.index !== undefined ? series(n.index) : ''}`.trim();
  if (role === 'decoration') return groupOf(n, spec) ?? 'Annotation';
  const words: Record<string, string> = {
    title: 'Title',
    subtitle: 'Subtitle',
    note: 'Footnote',
    'value-axis': 'Axis value',
    'axis-title': 'Axis title',
    gridline: 'Gridline',
    baseline: 'Baseline',
    connector: 'Connector',
    center: 'Centre',
  };
  return words[role] ?? role;
}

/** What a shape is within its element, for elements of several shapes: `Legend EU marker`, `Step 1 arrowhead`. */
function partName(n: Node, s: ShapePlan): string {
  if (n.role === 'legend') return s.text ? '' : ' marker';
  if (n.role !== 'decoration') return '';
  if (s.text) return ' label';
  if (s.geometry === 'Triangle') return ' arrowhead';
  return s.geometry === 'Line' ? ' line' : '';
}

/**
 * Puts the members of each group next to each other (a group is one layer
 * in PowerPoint), at the place of its first member; groups of one shape
 * are no groups.
 */
function contiguous(plans: ShapePlan[]): ShapePlan[] {
  const count = new Map<string, number>();
  const first = new Map<string, number>();
  plans.forEach((p, i) => {
    if (!p.group) return;
    count.set(p.group, (count.get(p.group) ?? 0) + 1);
    if (!first.has(p.group)) first.set(p.group, i);
  });
  const ranked = plans.map((p, i) => {
    if (p.group && count.get(p.group)! < 2) {
      const { group: _, ...alone } = p;
      return { p: alone as ShapePlan, rank: i, i };
    }
    return { p, rank: p.group ? first.get(p.group)! : i, i };
  });
  return ranked.sort((a, b) => a.rank - b.rank || a.i - b.i).map((x) => x.p);
}

/** Makes names unique within the chart (`Legend Sales`, `Legend Sales 2`): edits are read back by name. */
function nameUniquely(plans: ShapePlan[]): ShapePlan[] {
  const seen = new Map<string, number>();
  return plans.map((p) => {
    const base = p.name ?? 'Shape';
    const n = (seen.get(base) ?? 0) + 1;
    seen.set(base, n);
    return { ...p, name: n === 1 ? base : `${base} ${n}` };
  });
}

/**
 * The groups of a chart's shapes, in drawing order: each group's name and
 * the indexes of its plans.
 *
 * Args:
 *   plans: From `planShapes`.
 */
export function planGroups(plans: ShapePlan[]): Array<{ name: string; members: number[] }> {
  const out = new Map<string, number[]>();
  plans.forEach((p, i) => {
    if (p.group) out.set(p.group, [...(out.get(p.group) ?? []), i]);
  });
  return [...out].map(([name, members]) => ({ name, members }));
}

function planNode(n: Node, dx: number, dy: number, font: string, opts: PlanOptions): ShapePlan[] | null {
  switch (n.kind) {
    case 'rect':
      if (n.w < 0.01 || n.h < 0.01) return [];
      return [{ geometry: n.radius ? 'RoundRectangle' : 'Rectangle', left: n.x + dx, top: n.y + dy, width: n.w, height: n.h, fill: n.fill, line: outline(n.stroke) }];
    case 'ellipse':
      return [{ geometry: 'Ellipse', left: n.x + dx, top: n.y + dy, width: n.w, height: n.h, fill: n.fill, line: outline(n.stroke) }];
    case 'line': {
      const line = { color: n.stroke, weight: n.width, dash: n.dash };
      return lineShapes(n.x1 + dx, n.y1 + dy, n.x2 + dx, n.y2 + dy, line, n.start === 'arrow', n.end === 'arrow', opts);
    }
    case 'path': {
      const pts = n.points.map(([x, y]) => [x + dx, y + dy] as [number, number]);
      if (n.closed) {
        if (n.wedge && opts.adjustments) return [wedgeShape(n.wedge, dx, dy, n.fill, outline(n.stroke, n.width))];
        if (!n.preset) return null;
        const xs = pts.map((p) => p[0]);
        const ys = pts.map((p) => p[1]);
        const [x, y] = [Math.min(...xs), Math.min(...ys)];
        // Office's triangle points up, as a triangle marker does.
        const geometry = n.preset === 'triangle' ? 'Triangle' : 'Diamond';
        return [{ geometry, left: x, top: y, width: Math.max(...xs) - x, height: Math.max(...ys) - y, fill: n.fill, line: outline(n.stroke, n.width) }];
      }
      if (!n.stroke) return [];
      const line = { color: n.stroke, weight: n.width ?? 0.75, ...(n.dash && { dash: n.dash }) };
      return pts.slice(1).flatMap((p, i) => segment(pts[i][0], pts[i][1], p[0], p[1], line));
    }
    case 'text':
      return [
        {
          geometry: n.fill ? 'RoundRectangle' : 'TextBox',
          left: n.x + dx,
          top: n.y + dy,
          width: n.w,
          height: n.h,
          fill: n.fill,
          line: outline(n.stroke),
          text: {
            value: n.text,
            font,
            size: n.size,
            color: n.color,
            bold: Boolean(n.bold),
            align: ALIGN[n.align],
            valign: VALIGN[n.valign],
            inset: r2(n.fill ? n.size * 0.5 : n.size * 0.2),
          },
        },
      ];
  }
}

function metaOf(n: Node): NodeMeta | undefined {
  const of: NodeMeta = {};
  if (n.role) of.role = n.role;
  if (n.ref) of.ref = n.ref;
  if (n.index !== undefined) of.index = n.index;
  return Object.keys(of).length ? of : undefined;
}

function outline(color?: string, weight = 0.75): ShapePlan['line'] {
  return color ? { color, weight } : undefined;
}

/** A pie slice as a Pie (doughnut: Block Arc); whole circles as an Ellipse or Donut. */
function wedgeShape(w: Wedge, dx: number, dy: number, fill: string | undefined, line: ShapePlan['line']): ShapePlan {
  const box = { left: w.cx - w.r + dx, top: w.cy - w.r + dy, width: 2 * w.r, height: 2 * w.r, fill, line };
  const ring = w.inner > 0 ? Math.round(((w.r - w.inner) / (2 * w.r)) * 10000) / 10000 : undefined;
  if (w.a1 - w.a0 >= 2 * Math.PI - 1e-6) return ring === undefined ? { geometry: 'Ellipse', ...box } : { geometry: 'Donut', ...box, adjust: { ring } };
  // Scene angles run clockwise from 12 o'clock, PowerPoint's from 3 o'clock.
  const deg = (a: number) => r2((((((a * 180) / Math.PI - 90) % 360) + 360) % 360));
  const angles: [number, number] = [deg(w.a0), deg(w.a1)];
  return ring === undefined ? { geometry: 'Pie', ...box, adjust: { angles } } : { geometry: 'BlockArc', ...box, adjust: { angles, ring } };
}

/** A straight line; the API draws top-left to bottom-right, `LineInverse` the other diagonal. */
function segment(x1: number, y1: number, x2: number, y2: number, line: NonNullable<ShapePlan['line']>): ShapePlan[] {
  if (x2 < x1 || (x2 === x1 && y2 < y1)) [x1, y1, x2, y2] = [x2, y2, x1, y1];
  const [w, h] = [x2 - x1, y2 - y1];
  if (w < 0.01 && Math.abs(h) < 0.01) return [];
  return h >= 0 ? [{ geometry: 'Line', left: x1, top: y1, width: w, height: h, line }] : [{ geometry: 'LineInverse', left: x1, top: y2, width: w, height: -h, line }];
}

/** A line with optional arrowheads drawn as triangles (the API has no line ends). */
function lineShapes(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  line: NonNullable<ShapePlan['line']>,
  start: boolean,
  end: boolean,
  opts: PlanOptions,
): ShapePlan[] | null {
  const size = line.weight * 6;
  const heads: ShapePlan[] = [];
  // Places a head with its tip at (tx, ty), pointing away from (fx, fy); returns the new line end.
  const head = (tx: number, ty: number, fx: number, fy: number): [number, number] | null => {
    const len = Math.hypot(tx - fx, ty - fy) || 1;
    const [ux, uy] = [(tx - fx) / len, (ty - fy) / len];
    const [cx, cy] = [tx - (ux * size) / 2, ty - (uy * size) / 2];
    const box = { left: cx - size / 2, top: cy - size / 2, width: size, height: size, fill: line.color };
    if (Math.abs(ux) < 1e-6) heads.push({ geometry: uy > 0 ? 'FlowChartMerge' : 'Triangle', ...box });
    else if (opts.rotation) heads.push({ geometry: 'Triangle', ...box, rotation: r2((Math.atan2(ux, -uy) * 180) / Math.PI) });
    else return null;
    return [tx - ux * size * 0.9, ty - uy * size * 0.9];
  };
  let [a, b] = [[x1, y1], [x2, y2]] as Array<[number, number] | null>;
  if (end) b = head(x2, y2, x1, y1);
  if (start) a = head(x1, y1, x2, y2);
  if (!a || !b) return null;
  return [...segment(a[0], a[1], b[0], b[1], { ...line }), ...heads];
}

/** How the API expresses angles: degrees times `scale`, negative past 180° when `signed`. */
export interface AngleUnits {
  scale: number;
  signed: boolean;
}

/**
 * Works out the API's angle unit from a preset's default angle. Office
 * documents the adjustments without units: the file format uses 60000ths of
 * a degree, VBA degrees.
 *
 * Args:
 *   value: The default the API reports, e.g. for a Pie's end angle.
 *   deg: That default in degrees clockwise from 3 o'clock (Pie end: 270).
 *
 * Returns:
 *   The units, or null when the value fits none of them.
 */
export function angleUnits(value: number, deg: number): AngleUnits | null {
  for (const scale of [60000, 1, Math.PI / 180]) {
    const d = value / scale;
    const off = Math.abs((((d - deg) % 360) + 540) % 360 - 180);
    if (off < 0.5) return { scale, signed: d < 0 };
  }
  return null;
}

/**
 * Works out the API's unit for ring thickness from a preset's default (a
 * quarter of the shape's size).
 *
 * Returns:
 *   The factor a share is multiplied by (1 or 100000), or null.
 */
export function ratioScale(value: number): number | null {
  return [1, 100, 100000].find((s) => Math.abs(value / s - 0.25) < 0.0025) ?? null;
}

/**
 * Converts an angle for the API.
 *
 * Args:
 *   deg: Degrees clockwise from 3 o'clock, 0 to 360.
 *   units: From `angleUnits`.
 */
export function apiAngle(deg: number, units: AngleUnits): number {
  const v = (units.signed && deg > 180 ? deg - 360 : deg) * units.scale;
  return units.scale >= 1000 ? Math.round(v) : Math.round(v * 10000) / 10000;
}

/**
 * Version of how plans become shapes (draw.ts). Bump it when that changes, so
 * charts drawn before get every shape set again on their next update.
 * 2: lines got their size set after adding (Office drew zero sizes as 72 pt).
 * 3: named shapes in groups (legend, series, labels, annotations).
 */
const DRAWING = 3;

/**
 * Signatures of planned shapes: a letter for the geometry and a hash of
 * everything else (and `DRAWING`), separated by spaces. Stored with a drawn chart.
 */
export function signatures(plans: ShapePlan[]): string {
  return plans.map((p) => CODES[p.geometry] + hash(DRAWING + JSON.stringify(p))).join(' ');
}

/**
 * Which shapes of a drawn chart need updating to show new plans.
 *
 * Args:
 *   stored: The drawn chart's `signatures`.
 *   plans: The new shapes.
 *
 * Returns:
 *   Indexes of the shapes that changed, or null when the shapes themselves
 *   differ (count or geometry) and the chart has to be drawn anew.
 */
export function changedShapes(stored: string | undefined, plans: ShapePlan[]): number[] | null {
  if (!stored) return null;
  const old = stored.split(' ');
  const next = signatures(plans).split(' ');
  if (old.length !== next.length) return null;
  const out: number[] = [];
  for (let i = 0; i < next.length; i++) {
    if (old[i][0] !== next[i][0]) return null;
    if (old[i] !== next[i]) out.push(i);
  }
  return out;
}

/** FNV-1a, base 36: short and good enough to spot a changed shape. */
function hash(s: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 0x01000193);
  return (h >>> 0).toString(36);
}

/**
 * Where a chart's frame is now, given where its group was drawn and where the
 * user has since moved or resized it. Used for groups without an anchor.
 *
 * Args:
 *   stored: Frame the chart was drawn in.
 *   drawn: Bounding box of the group as drawn (frame plus overhanging labels).
 *   actual: Bounding box of the group now.
 *
 * Returns:
 *   The frame, moved and scaled like the group.
 */
export function mapFrame(stored: Frame, drawn: Frame, actual: Frame): Frame {
  const sx = actual.w / (drawn.w || 1);
  const sy = actual.h / (drawn.h || 1);
  const round = (v: number) => Math.round(v * 10) / 10;
  return {
    x: round(actual.x + (stored.x - drawn.x) * sx),
    y: round(actual.y + (stored.y - drawn.y) * sy),
    w: round(stored.w * sx),
    h: round(stored.h * sy),
  };
}
