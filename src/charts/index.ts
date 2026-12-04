/**
 * Chart layout entry point: turns a spec and a theme into a `Scene`.
 */
import { normalizeSpec } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme, resolveColor } from '../core/theme.ts';
import type { ChartSpec, ElementStyle, Frame, Node, NodeMeta, Scene, Theme } from '../core/types.ts';
import { layoutBar } from './bar.ts';
import { type Box, chrome, type Ctx } from './common.ts';
import { layoutGantt } from './gantt.ts';
import { layoutLine } from './line.ts';
import { layoutMekko } from './mekko.ts';
import { layoutPie } from './pie.ts';
import { layoutWaterfall } from './waterfall.ts';

/** Default chart frame on a 16:9 slide (13.33 x 7.5 in), in points. */
export const DEFAULT_FRAME: Frame = { x: 60, y: 110, w: 840, h: 380 };

const LAYOUTS: Record<ChartSpec['type'], (ctx: Ctx, area: Box) => void> = {
  bar: layoutBar,
  waterfall: layoutWaterfall,
  line: layoutLine,
  area: layoutLine,
  mekko: layoutMekko,
  gantt: layoutGantt,
  pie: layoutPie,
};

/**
 * Computes the drawing for a chart.
 *
 * Args:
 *   input: Chart spec (validated and normalised here).
 *   theme: Deck theme; `spec.style` overrides are applied on top.
 *
 * Returns:
 *   A scene sized to `spec.frame` (or the default frame), with coordinates
 *   relative to the frame's top-left corner.
 *
 * Raises:
 *   SpecError: If the spec is invalid.
 */
export function layout(input: ChartSpec, theme: Theme = DEFAULT_THEME): Scene {
  const spec = normalizeSpec(input);
  const t = mergeTheme(theme, spec.style);
  const { w, h } = spec.frame ?? DEFAULT_FRAME;
  const ctx: Ctx = { spec, theme: t, nodes: [], fs: t.font.size, w, h };
  LAYOUTS[spec.type](ctx, chrome(ctx, { x: 0, y: 0, w, h }));
  // A free legend stands over the chart: drawn last, so bars don't hide it.
  const free = spec.legend === 'free';
  const drawn = free ? [...ctx.nodes.filter((n) => n.role !== 'legend'), ...ctx.nodes.filter((n) => n.role === 'legend')] : ctx.nodes;
  const nodes = styleElements(drawn, t);
  return { w, h, font: t.font.family, nodes, ...(ctx.guides && { guides: ctx.guides }) };
}

/**
 * The `theme.elements` keys that style an element: its role, then (for
 * elements of a data point) its series (`label:1`: the labels of the second
 * series), then the element itself (`role:index` or `role:series:point`).
 *
 * Args:
 *   n: Element hints of a drawn node.
 *
 * Returns:
 *   Keys from general to specific; empty for elements without a role.
 */
export function elementKeys(n: NodeMeta): string[] {
  if (!n.role) return [];
  if (n.ref) return n.ref.p >= 0 ? [n.role, `${n.role}:${n.ref.s}`, `${n.role}:${n.ref.s}:${n.ref.p}`] : [n.role, `${n.role}:${n.ref.s}`];
  if (n.index !== undefined) return [n.role, `${n.role}:${n.index}`];
  return [n.role];
}

/**
 * Applies `theme.elements` (the theme's defaults with the chart's own
 * `style.elements` on top) to the drawn lines and text of each role, and
 * leaves out hidden elements.
 *
 * Returns:
 *   The nodes still drawn.
 */
/** Roles drawn as lines: their open paths take line styles too (a pie's leader lines belong to labels and don't). */
const LINE_ROLES = new Set(['decoration', 'connector', 'gridline', 'baseline']);

function styleElements(nodes: Node[], theme: Theme): Node[] {
  const styles = theme.elements;
  if (!styles) return nodes;
  const kept: Node[] = [];
  for (const n of nodes) {
    // The role's style, then the element's own on top.
    const found = elementKeys(n).map((k) => styles[k]).filter(Boolean);
    if (!found.length) {
      kept.push(n);
      continue;
    }
    const st: ElementStyle = Object.assign({}, ...found);
    if (st.hidden) continue;
    kept.push(n);
    const color = st.color ? resolveColor(theme, st.color) : undefined;
    // Lines, and the open paths of annotations (brackets) drawn like lines.
    if (n.kind === 'line' || (n.kind === 'path' && !n.closed && n.stroke && n.role && LINE_ROLES.has(n.role))) {
      if (color) n.stroke = color;
      if (st.width) n.width = st.width;
      if (st.dash) n.dash = st.dash === 'solid' ? undefined : st.dash === 'dot' ? 'dot' : true;
    } else if (n.kind === 'text') {
      if (color) n.color = color;
      if (st.size) {
        // Grow or shrink around the same anchor.
        const k = st.size / n.size;
        const w = n.w * k;
        const hh = n.h * k;
        n.x = n.align === 'l' ? n.x : n.align === 'r' ? n.x + n.w - w : n.x + (n.w - w) / 2;
        n.y = n.valign === 't' ? n.y : n.valign === 'b' ? n.y + n.h - hh : n.y + (n.h - hh) / 2;
        n.w = w;
        n.h = hh;
        n.size = st.size;
      }
      if (st.bold !== undefined) n.bold = st.bold;
    }
  }
  return kept;
}
