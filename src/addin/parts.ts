/**
 * Shapes selected inside a chart on the slide, as the pane's element menus
 * see them: a series' bars, its labels, the legend, one label. The shapes'
 * names (unique within a chart, see native.ts) lead to the element each one
 * draws, and so to its menu.
 */
import type { ShapePlan } from '../pptx/native.ts';
import type { Target } from './menu.ts';

/** A menu for what is selected on the slide. */
export interface SlidePart {
  target: Target;
  /** What the menu's looks change: the kind of element, its series' or this one. */
  scope: 'all' | 'series' | 'one';
}

/**
 * The menu target for shapes selected inside a chart.
 *
 * Args:
 *   plans: The chart's shapes as planned (`planShapes`), with names and elements.
 *   names: Names of the selected shapes.
 *   group: The group inside the chart they belong to, if any (`Labels: Sales`).
 *
 * Returns:
 *   The target and scope; null when the shapes aren't the chart's (renamed, or
 *   the chart's invisible frame).
 */
export function partOf(plans: ShapePlan[], names: string[], group?: string): SlidePart | null {
  const byName = new Map(plans.map((p) => [p.name, p]));
  const found = names.map((n) => byName.get(n)).filter((p): p is ShapePlan => Boolean(p?.of));
  const of = found[0]?.of;
  if (!of) return null;
  // Several shapes: a group (or most of one) selected together.
  const set = found.length > 1;
  const { role, ref, index } = of;
  if (!role) {
    if (!ref) return null;
    if (!set) return { target: { role: 'point', ref }, scope: 'one' };
    // All slices of a pie or bars of a waterfall: the chart's own menu.
    if (group === 'Slices' || group === 'Bars') return { target: { role: 'chart' }, scope: 'all' };
    return { target: { role: 'point', ref: { s: ref.s, p: -1 } }, scope: 'all' };
  }
  if (!set) return { target: { role, ...(ref && { ref }), ...(index !== undefined && { index }) }, scope: 'one' };
  switch (role) {
    case 'label':
      return { target: { role, ...(ref && { ref }) }, scope: group?.startsWith('Labels: ') ? 'series' : 'all' };
    // One annotation's line, arrowhead and label: that annotation.
    case 'decoration':
      return { target: { role, index }, scope: 'one' };
    default:
      return { target: { role }, scope: 'all' };
  }
}

/**
 * The name to show for a group inside a chart: `Series: Sales` is `Sales`,
 * `Labels: Sales` is `Sales labels`, others keep theirs (`Legend`).
 */
export function groupLabel(group: string): string {
  if (group.startsWith('Series: ')) return group.slice(8);
  if (group.startsWith('Labels: ')) return `${group.slice(8)} labels`;
  return group;
}
