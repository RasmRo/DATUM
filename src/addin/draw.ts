/**
 * Draws charts in place with PowerPoint's shape API: the chart's group is
 * replaced and the slide stays, with its stacking order, animations and
 * comments. Charts the API can't draw (pie, area) get null from `planFor`;
 * office.ts then rewrites the slide instead.
 */
import { layout } from '../charts/index.ts';
import type { ChartSpec, Frame, Theme } from '../core/types.ts';
import { CHART_TAG } from '../pptx/deck.ts';
import { chartBounds } from '../pptx/drawingml.ts';
import { ANCHOR, mapFrame, planShapes, type ShapePlan } from '../pptx/native.ts';

const supports = (version: string) => Office.context.requirements.isSetSupported('PowerPointApi', version);

/**
 * Plans a chart's shapes for this PowerPoint.
 *
 * Args:
 *   spec: Normalised spec with a frame.
 *   theme: Theme to draw with.
 *
 * Returns:
 *   The shapes, or null when the chart needs the slide fallback.
 */
export function planFor(spec: ChartSpec, theme: Theme): ShapePlan[] | null {
  if (!supports('1.8')) return null;
  return planShapes(layout(spec, theme), spec.frame!, { rotation: supports('1.10') });
}

/**
 * Where a chart's frame is now, after the user moved or resized its group.
 *
 * Args:
 *   ctx: Request context.
 *   group: The chart's group shape.
 *   stored: The spec in the group's tag (frame as drawn).
 *   theme: Theme it was drawn with (used for groups without an anchor).
 */
export async function currentFrame(ctx: PowerPoint.RequestContext, group: PowerPoint.Shape, stored: ChartSpec, theme: Theme): Promise<Frame> {
  const kids = group.group.shapes;
  kids.load('items/name,items/left,items/top,items/width,items/height');
  group.load('left,top,width,height');
  await ctx.sync();
  const round = (v: number) => Math.round(v * 10) / 10;
  const anchor = kids.items.find((k) => k.name === ANCHOR);
  if (anchor) return { x: round(anchor.left), y: round(anchor.top), w: round(anchor.width), h: round(anchor.height) };
  // Charts drawn before anchors existed: scale the frame like the group.
  const drawn = chartBounds(layout(stored, theme), stored.frame!);
  return mapFrame(stored.frame!, drawn, { x: group.left, y: group.top, w: group.width, h: group.height });
}

/**
 * Draws a chart as a tagged group on a slide, replacing `old` at the same
 * stacking position.
 *
 * Args:
 *   ctx: Request context.
 *   slide: Slide to draw on.
 *   spec: The chart spec (stored in the group's tag).
 *   plans: Shapes from `planFor`.
 *   old: The chart's current group, if it is an update.
 *
 * Returns:
 *   The new group's shape id.
 */
export async function drawPlans(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, spec: ChartSpec, plans: ShapePlan[], old?: PowerPoint.Shape): Promise<string> {
  const shapes = slide.shapes;
  shapes.load('items/id');
  old?.load('zOrderPosition');
  await ctx.sync();
  const before = new Set(shapes.items.map((s) => s.id));
  const oldZ = old?.zOrderPosition ?? -1;
  try {
    const created = plans.map((p) => addShape(shapes, p));
    created.forEach((s) => s.load('id'));
    await ctx.sync();
    const group = shapes.addGroup(created.map((s) => s.id));
    group.name = `DATUM ${spec.type} ${spec.id}`;
    group.tags.add(CHART_TAG, JSON.stringify(spec));
    group.load('id');
    await ctx.sync();
    if (old) {
      old.delete();
      shapes.load('items/id');
      await ctx.sync();
      // New shapes start on top; step back to where the old chart was.
      for (let i = shapes.items.length - 1; i > oldZ; i--) group.setZOrder('SendBackward');
      await ctx.sync();
    }
    return group.id;
  } catch (e) {
    // Remove whatever was added before the failure.
    shapes.load('items/id');
    await ctx.sync();
    shapes.items.filter((s) => !before.has(s.id)).forEach((s) => s.delete());
    await ctx.sync();
    throw e;
  }
}

function addShape(shapes: PowerPoint.ShapeCollection, p: ShapePlan): PowerPoint.Shape {
  const box = { left: p.left, top: p.top, width: p.width, height: p.height };
  const s =
    p.geometry === 'Line'
      ? shapes.addLine('Straight', box)
      : p.geometry === 'TextBox'
        ? shapes.addTextBox(p.text?.value ?? '', box)
        : shapes.addGeometricShape(p.geometry as PowerPoint.GeometricShapeType, box);
  if (p.name) s.name = p.name;
  if (p.geometry !== 'Line') {
    if (p.fill) s.fill.setSolidColor(p.fill);
    else s.fill.clear();
  }
  if (p.line) {
    s.lineFormat.visible = true;
    s.lineFormat.color = p.line.color;
    s.lineFormat.weight = p.line.weight;
    s.lineFormat.dashStyle = p.line.dash ? 'Dash' : 'Solid';
  } else s.lineFormat.visible = false;
  if (p.rotation) s.rotation = p.rotation;
  const t = p.text;
  if (t) {
    const frame = s.textFrame;
    if (p.geometry !== 'TextBox') frame.textRange.text = t.value;
    frame.autoSizeSetting = 'AutoSizeNone';
    frame.wordWrap = false;
    frame.leftMargin = t.inset;
    frame.rightMargin = t.inset;
    frame.topMargin = 0;
    frame.bottomMargin = 0;
    frame.verticalAlignment = t.valign;
    const font = frame.textRange.font;
    font.name = t.font;
    font.size = t.size;
    font.color = t.color;
    font.bold = t.bold;
    frame.textRange.paragraphFormat.horizontalAlignment = t.align;
    // Text boxes grow to fit their text when created; restore the planned box.
    s.left = box.left;
    s.top = box.top;
    s.width = box.width;
    s.height = box.height;
  }
  return s;
}
