/**
 * Plans a chart as shapes for PowerPoint's add-in shape API, so the task pane
 * can redraw a chart in place instead of replacing the whole slide.
 *
 * The API (PowerPointApi 1.4 shapes, 1.8 groups) has preset shapes, straight
 * lines and text boxes, but no free-form shapes or arrowheads. Open paths
 * therefore become line segments and arrowheads small triangles. Filled
 * free-form areas (pie slices, area charts) can't be drawn: `planShapes`
 * returns null and the caller rewrites the slide instead.
 */
import type { Frame, Node, Scene } from '../core/types.ts';

/** Name of the invisible rectangle that marks a chart's frame inside its group. */
export const ANCHOR = 'DATUM frame';

/** Shape kinds; all but `Line` and `TextBox` are PowerPoint geometric shape types. */
export type Geometry = 'Rectangle' | 'RoundRectangle' | 'Ellipse' | 'Diamond' | 'Triangle' | 'FlowChartMerge' | 'LineInverse' | 'Line' | 'TextBox';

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
  line?: { color: string; weight: number; dash?: boolean };
  /** Degrees clockwise (needs PowerPointApi 1.10). */
  rotation?: number;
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
  name?: string;
}

/** What the host supports beyond PowerPointApi 1.8. */
export interface PlanOptions {
  /** Shape rotation (PowerPointApi 1.10), for arrowheads that aren't vertical. */
  rotation?: boolean;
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
 *
 * Returns:
 *   The shapes in drawing order, starting with the invisible frame anchor;
 *   or null if the chart needs shapes the API can't draw.
 */
export function planShapes(scene: Scene, frame: Frame, opts: PlanOptions = {}): ShapePlan[] | null {
  const plans: ShapePlan[] = [{ geometry: 'Rectangle', left: frame.x, top: frame.y, width: scene.w, height: scene.h, name: ANCHOR }];
  for (const node of scene.nodes) {
    const shapes = planNode(node, frame.x, frame.y, scene.font, opts);
    if (!shapes) return null;
    plans.push(...shapes);
  }
  return plans.map((p) => ({ ...p, left: r2(p.left), top: r2(p.top), width: r2(p.width), height: r2(p.height) }));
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
        if (n.preset !== 'diamond') return null;
        const xs = pts.map((p) => p[0]);
        const ys = pts.map((p) => p[1]);
        const [x, y] = [Math.min(...xs), Math.min(...ys)];
        return [{ geometry: 'Diamond', left: x, top: y, width: Math.max(...xs) - x, height: Math.max(...ys) - y, fill: n.fill, line: outline(n.stroke, n.width) }];
      }
      if (!n.stroke) return [];
      const line = { color: n.stroke, weight: n.width ?? 0.75 };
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

function outline(color?: string, weight = 0.75): ShapePlan['line'] {
  return color ? { color, weight } : undefined;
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
