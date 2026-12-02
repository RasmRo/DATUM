/**
 * Chart layout entry point: turns a spec and a theme into a `Scene`.
 */
import { normalizeSpec } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, Frame, Scene, Theme } from '../core/types.ts';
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
  const ctx: Ctx = { spec, theme: t, nodes: [], fs: t.font.size };
  LAYOUTS[spec.type](ctx, chrome(ctx, { x: 0, y: 0, w, h }));
  return { w, h, font: t.font.family, nodes: ctx.nodes };
}
