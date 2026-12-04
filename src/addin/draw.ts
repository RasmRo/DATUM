/**
 * Draws charts with PowerPoint's shape API on the slide where they are, so
 * the slide keeps its stacking order, animations and comments.
 *
 * A chart is a group of named shapes; the shapes that belong together (the
 * legend, a series' bars, a series' labels, an annotation) are groups inside
 * it, so PowerPoint selects, moves and formats them together (click once for
 * the chart, twice for the legend, three times for one entry).
 *
 * An update changes only the shapes that differ (see `changedShapes`): a new
 * number in Excel moves a few bars and rewrites a few labels instead of
 * rebuilding the chart. The group is drawn anew only when the shapes
 * themselves differ (another chart type, one label more or less). Charts the
 * API can't draw (area charts) get null from `planFor`; office.ts then
 * rewrites the slide instead.
 */
import { atOf } from '../charts/axes.ts';
import { layout } from '../charts/index.ts';
import { normalizeSpec } from '../core/spec.ts';
import type { ChartSpec, Frame, Theme } from '../core/types.ts';
import { CHART_TAG } from '../pptx/deck.ts';
import { chartBounds } from '../pptx/drawingml.ts';
import { applyEdits, type Dash, type FoundShape, findEdits, findRemoved, type HandEdit } from '../pptx/handedits.ts';
import {
  ANCHOR,
  type AngleUnits,
  angleUnits,
  apiAngle,
  changedShapes,
  chartName,
  mapFrame,
  planGroups,
  planShapes,
  ratioScale,
  type ShapePlan,
  signatures,
} from '../pptx/native.ts';

/** Tag on a chart's group with the signatures of its shapes. */
export const SHAPES_TAG = 'DATUM_SHAPES';

const supports = (version: string) => Office.context.requirements.isSetSupported('PowerPointApi', version);

/**
 * The units of shape adjustments, learned from the first pie drawn (Office
 * doesn't document them). Null when the values made no sense: pies then use
 * the slide fallback.
 */
const units: { angle?: AngleUnits | null; ratio?: number | null } = {};

/** Raised when PowerPoint's adjustment values can't be understood; the chart needs the slide fallback. */
export class NoAdjustments extends Error {}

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
  const adjustments = supports('1.10') && units.angle !== null && units.ratio !== null;
  return planShapes(layout(spec, theme), spec.frame!, { rotation: supports('1.10'), adjustments }, spec);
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
 * Draws a chart as a tagged group on a slide, or brings its group up to date.
 *
 * Args:
 *   ctx: Request context.
 *   slide: Slide to draw on.
 *   spec: The chart spec (stored in the group's tag).
 *   plans: Shapes from `planFor`.
 *   old: The chart's current group, if it is an update.
 *
 * Returns:
 *   The group's shape id.
 *
 * Raises:
 *   NoAdjustments: PowerPoint's adjustment values made no sense; nothing was drawn.
 */
export async function drawChart(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, spec: ChartSpec, plans: ShapePlan[], old?: PowerPoint.Shape): Promise<string> {
  if (old) {
    const id = await patch(ctx, old, spec, plans);
    if (id) return id;
  }
  return rebuild(ctx, slide, spec, plans, old);
}

/** A drawn chart's shapes, as they are on the slide. */
interface Tree {
  /** The groups inside the chart (`Legend`, `Series: Sales`), in drawing order. */
  groups: PowerPoint.Shape[];
  /** Every shape that is not a group, in drawing order. */
  leaves: PowerPoint.Shape[];
  /** Per top-level shape: 0 for a shape on its own, else the number of shapes in its group. */
  runs: number[];
}

const BOX = 'items/id,items/name,items/type,items/left,items/top,items/width,items/height';

/**
 * Reads the shapes of a chart's group, groups inside it included (two
 * levels; deeper groups the user made count as their shapes).
 *
 * Args:
 *   ctx: Request context; anything loaded before the call is synced with it.
 *   group: The chart's group.
 */
async function readTree(ctx: PowerPoint.RequestContext, group: PowerPoint.Shape): Promise<Tree> {
  const top = group.group.shapes;
  top.load(BOX);
  await ctx.sync();
  const inner = new Map<string, PowerPoint.ShapeScopedCollection>();
  let level = top.items.filter((k) => k.type === 'Group');
  for (let depth = 0; level.length && depth < 3; depth++) {
    for (const g of level) inner.set(g.id, g.group.shapes.load(BOX));
    await ctx.sync();
    level = level.flatMap((g) => inner.get(g.id)!.items.filter((k) => k.type === 'Group'));
  }
  const leavesOf = (s: PowerPoint.Shape): PowerPoint.Shape[] => (s.type === 'Group' ? (inner.get(s.id)?.items ?? []).flatMap(leavesOf) : [s]);
  return {
    groups: top.items.filter((k) => k.type === 'Group'),
    leaves: top.items.flatMap(leavesOf),
    runs: top.items.map((k) => (k.type === 'Group' ? leavesOf(k).length : 0)),
  };
}

/** Per top-level shape of a planned chart: 0 for a shape on its own, else the size of its group. */
function plannedRuns(plans: ShapePlan[]): number[] {
  const size = new Map(planGroups(plans).map((g) => [g.name, g.members.length]));
  return plans.flatMap((p, i) => (!p.group ? [0] : plans[i - 1]?.group === p.group ? [] : [size.get(p.group)!]));
}

/**
 * The ids of every shape of a chart (the group, its groups and their shapes).
 *
 * Args:
 *   ctx: Request context.
 *   group: The chart's group.
 */
export async function chartShapeIds(ctx: PowerPoint.RequestContext, group: PowerPoint.Shape): Promise<string[]> {
  group.load('id');
  const tree = await readTree(ctx, group);
  return [group.id, ...tree.groups.map((g) => g.id), ...tree.leaves.map((l) => l.id)];
}

/** Updates the shapes of a drawn chart that changed; null when the chart has to be drawn anew. */
async function patch(ctx: PowerPoint.RequestContext, group: PowerPoint.Shape, spec: ChartSpec, plans: ShapePlan[]): Promise<string | null> {
  const tag = group.tags.getItemOrNullObject(SHAPES_TAG);
  tag.load('value');
  group.load('id');
  const tree = await readTree(ctx, group);
  const changed = changedShapes(tag.isNullObject ? undefined : tag.value, plans);
  // The user may have added, removed or regrouped shapes.
  if (!changed || tree.leaves.length !== plans.length || tree.leaves[0]?.name !== ANCHOR) return null;
  if (JSON.stringify(tree.runs) !== JSON.stringify(plannedRuns(plans))) return null;
  if (changed.some((i) => !unitsKnown(plans[i]))) return null;
  for (const i of changed) style(tree.leaves[i], plans[i], true);
  // Groups are named after their series and annotations; a renamed series renames its groups.
  planGroups(plans).forEach((g, k) => {
    if (tree.groups[k] && tree.groups[k].name !== g.name) tree.groups[k].name = g.name;
  });
  group.name = chartName(spec);
  group.tags.add(CHART_TAG, JSON.stringify(spec));
  group.tags.add(SHAPES_TAG, signatures(plans));
  await ctx.sync();
  return group.id;
}

/**
 * Draws a chart's group from scratch, replacing `old` at the same stacking
 * position. Three batches, so PowerPoint's Undo takes it back in three steps:
 * the shapes; the groups inside the chart; the chart's group (the old one
 * goes in the same batch). PowerPoint groups only shapes that exist before
 * the batch (by id): shapes added in the same batch are refused.
 */
async function rebuild(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, spec: ChartSpec, plans: ShapePlan[], old?: PowerPoint.Shape): Promise<string> {
  const shapes = slide.shapes;
  shapes.load('items/id');
  old?.load('zOrderPosition');
  await ctx.sync();
  const before = new Set(shapes.items.map((s) => s.id));
  const oldZ = old?.zOrderPosition ?? -1;
  try {
    const created = plans.map((p) => add(shapes, p));
    created.forEach((s) => s.load('id'));
    // Shapes are styled at once, unless pie slices need the adjustment units learned first.
    const early = plans.every(unitsKnown);
    if (early) plans.forEach((p, i) => style(created[i], p, false));
    const probe = early ? {} : probeUnits(created, plans);
    await ctx.sync();
    learnUnits(probe);
    if (!early) plans.forEach((p, i) => style(created[i], p, false));
    const parts = new Map(
      planGroups(plans).map((g) => {
        const sub = shapes.addGroup(g.members.map((i) => created[i].id));
        sub.name = g.name;
        sub.load('id');
        return [g.name, sub] as const;
      }),
    );
    if (parts.size || !early) await ctx.sync();
    // The chart's group: the frame anchor, the shapes on their own and the groups, in drawing order.
    const members = plans.flatMap((p, i) => (!p.group ? [created[i].id] : plans[i - 1]?.group === p.group ? [] : [parts.get(p.group)!.id]));
    const group = shapes.addGroup(members);
    group.name = chartName(spec);
    group.tags.add(CHART_TAG, JSON.stringify(spec));
    group.tags.add(SHAPES_TAG, signatures(plans));
    group.load('id');
    if (old) {
      old.delete();
      // New shapes start on top; step back to where the old chart was (as many shapes as before).
      for (let i = before.size - 1; i > oldZ; i--) group.setZOrder('SendBackward');
    }
    await ctx.sync();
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

function add(shapes: PowerPoint.ShapeCollection, p: ShapePlan): PowerPoint.Shape {
  const box = { left: p.left, top: p.top, width: p.width, height: p.height };
  if (p.geometry === 'Line') return shapes.addLine('Straight', box);
  if (p.geometry === 'TextBox') return shapes.addTextBox(p.text?.value ?? '', box);
  return shapes.addGeometricShape(p.geometry as PowerPoint.GeometricShapeType, box);
}

/**
 * Sets a shape's look from its plan.
 *
 * Args:
 *   s: The shape.
 *   p: Its plan.
 *   patching: The shape was drawn before (for another plan), so everything
 *     the plan leaves out is reset too.
 */
function style(s: PowerPoint.Shape, p: ShapePlan, patching: boolean): void {
  if (p.name) s.name = p.name;
  if (p.geometry !== 'Line') {
    if (p.fill) s.fill.setSolidColor(p.fill);
    else s.fill.clear();
  }
  if (p.line) {
    s.lineFormat.visible = true;
    s.lineFormat.color = p.line.color;
    s.lineFormat.weight = p.line.weight;
    s.lineFormat.dashStyle = p.line.dash === 'dot' ? 'RoundDot' : p.line.dash ? 'Dash' : 'Solid';
  } else s.lineFormat.visible = false;
  if (p.rotation !== undefined || (patching && p.geometry === 'Triangle' && supports('1.10'))) s.rotation = p.rotation ?? 0;
  const a = p.adjust;
  if (a?.angles) {
    s.adjustments.set(0, apiAngle(a.angles[0], units.angle!));
    s.adjustments.set(1, apiAngle(a.angles[1], units.angle!));
  }
  if (a?.ring !== undefined) s.adjustments.set(p.geometry === 'Donut' ? 0 : 2, a.ring * units.ratio!);
  const t = p.text;
  if (t) {
    const frame = s.textFrame;
    if (patching || p.geometry !== 'TextBox') frame.textRange.text = t.value;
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
  }
  // Last, because text boxes grow to fit their text. Lines too: addLine takes
  // a zero width or height (any horizontal or vertical line) as "default
  // size" and draws 72 pt instead, but setting it afterwards works.
  if (t || patching || p.geometry === 'Line') {
    s.left = p.left;
    s.top = p.top;
    s.width = p.width;
    s.height = p.height;
  }
}

/** What `absorbEdits` took in. */
export interface Absorbed {
  /** The chart with the hand edits, as now stored in its tag. */
  spec: ChartSpec;
  edits: HandEdit[];
  /** The chart's new group when it had to be drawn anew (something was deleted or moved). */
  redrawn?: string;
}

/** How `absorbEdits` looks at a chart. */
export interface AbsorbOptions {
  /** Only when a part was dragged (a step arrow, the legend): then everything is taken in. */
  movesOnly?: boolean;
  /**
   * Edits taken in lately, with when: the same edits found again mean
   * PowerPoint's Undo took back DATUM's redraw, so they are left alone and
   * the next Undo takes back the user's own change (a drag, a deletion).
   */
  seen?: Map<string, number>;
  /** A chart drawn by an earlier version of DATUM is drawn anew, with groups. Needs `slide`. */
  upgrade?: boolean;
}

/**
 * Takes in what the user changed by hand on a chart's shapes (see
 * handedits.ts): stores it in the chart's tag, so the preview shows it and
 * redraws keep it. Shapes are matched by name, so deleted ones are found.
 *
 * Args:
 *   ctx: Request context.
 *   group: The chart's group.
 *   stored: The spec in its tag.
 *   theme: Theme it was drawn with.
 *   slide: The chart's slide. When given, the chart is brought up to date at
 *     once (drawn anew when it lost shapes or had a legend or step dragged).
 *   opts: What to look for.
 *
 * Returns:
 *   The edits and the chart with them; null when there are none, or when the
 *   chart can't be compared (drawn by another version or with another theme)
 *   and isn't upgraded.
 */
export async function absorbEdits(ctx: PowerPoint.RequestContext, group: PowerPoint.Shape, stored: ChartSpec, theme: Theme, slide?: PowerPoint.Slide, opts: AbsorbOptions = {}): Promise<Absorbed | null> {
  const drawn = normalizeSpec(stored);
  const plans = planFor(drawn, theme);
  if (!plans) return null;
  const tag = group.tags.getItemOrNullObject(SHAPES_TAG);
  tag.load('value');
  group.load('id');
  const tree = await readTree(ctx, group);
  if (tag.isNullObject || tag.value !== signatures(plans)) {
    if (!opts.upgrade || !slide || opts.movesOnly) return null;
    // Undo took back the upgrade: leave the chart as it was for a while.
    const key = `${drawn.id} upgrade`;
    if (opts.seen && Date.now() - (opts.seen.get(key) ?? 0) < SEEN_FOR) return null;
    opts.seen?.set(key, Date.now());
    return upgrade(ctx, slide, group, drawn, theme, tree);
  }
  const byName = new Map(tree.leaves.map((l) => [l.name, l]));
  const kids = plans.map((p) => byName.get(p.name ?? ''));
  const moves = findMoves(drawn, theme, plans, kids);
  if (opts.movesOnly && !moves.length) return null;
  const found = await looksOf(ctx, plans, kids);
  const edits = [...findEdits(plans, found), ...findRemoved(plans, kids.map(Boolean)), ...moves];
  if (!edits.length) return null;
  if (opts.seen) {
    const key = `${drawn.id} ${JSON.stringify(edits)}`;
    if (Date.now() - (opts.seen.get(key) ?? 0) < SEEN_FOR) return null;
    opts.seen.set(key, Date.now());
  }
  const spec = normalizeSpec(applyEdits(stored, edits));
  if (slide) {
    // Bring the shapes in line with the edited chart where it is now: what was
    // deleted stays away, a dragged legend settles, labels on a recoloured bar
    // get the contrasting colour. Only the shapes that differ change.
    const anchor = byName.get(ANCHOR);
    const next = normalizeSpec({ ...spec, frame: anchor ? frameOf(anchor) : spec.frame });
    const nextPlans = planFor(next, theme);
    if (nextPlans) {
      const id = await drawChart(ctx, slide, next, nextPlans, group);
      return { spec: next, edits, ...(id !== group.id && { redrawn: id }) };
    }
  }
  const next = planFor(spec, theme);
  group.tags.add(CHART_TAG, JSON.stringify(spec));
  // The shapes now look like the edited chart's plans.
  if (next) group.tags.add(SHAPES_TAG, signatures(next));
  await ctx.sync();
  return { spec, edits };
}

/** Where a shape is on the slide, in points. */
interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** How long `AbsorbOptions.seen` remembers edits, in ms. */
const SEEN_FOR = 120_000;

/** The frame of a chart from its anchor shape, rounded like stored frames. */
function frameOf(anchor: PowerPoint.Shape): Frame {
  const round = (v: number) => Math.round(v * 10) / 10;
  return { x: round(anchor.left), y: round(anchor.top), w: round(anchor.width), h: round(anchor.height) };
}

/** Reads how the shapes look now (fill, outline, text), for `findEdits`. */
async function looksOf(ctx: PowerPoint.RequestContext, plans: ShapePlan[], kids: Array<PowerPoint.Shape | undefined>): Promise<Array<FoundShape | undefined>> {
  const reads = plans.map((p, i) => {
    const k = kids[i];
    const read: { fill?: PowerPoint.ShapeFill; line?: PowerPoint.ShapeLineFormat; font?: PowerPoint.ShapeFont } = {};
    if (!k) return read;
    const { role, ref } = p.of ?? {};
    if (!role && ref && p.fill) read.fill = k.fill.load('type,foregroundColor');
    if (p.line && (role || ref)) read.line = k.lineFormat.load('visible,color,weight,dashStyle');
    if (p.text && role) read.font = k.textFrame.textRange.font.load('color,size,bold');
    return read;
  });
  await ctx.sync();
  return reads.map((r, i) =>
    kids[i]
      ? {
          fill: r.fill ? (r.fill.type === 'Solid' ? r.fill.foregroundColor : null) : undefined,
          line: r.line ? (r.line.visible ? { color: r.line.color, weight: r.line.weight, dash: dashOf(r.line.dashStyle) } : null) : undefined,
          // Mixed formatting in one text reads as null: nothing DATUM can keep.
          font: r.font && r.font.color !== null && r.font.size !== null && r.font.bold !== null ? { color: r.font.color, size: r.font.size, bold: r.font.bold } : undefined,
        }
      : undefined,
  );
}

/**
 * Draws a chart from an earlier version of DATUM anew, with this version's
 * groups and names, so its parts can be selected, formatted and moved
 * together. What the user formatted by hand is kept where an old shape can
 * be told apart (same kind of shape at the same place as now planned).
 *
 * Args:
 *   ctx: Request context.
 *   slide: The chart's slide.
 *   group: The chart's group.
 *   drawn: The spec in its tag, normalised.
 *   theme: Theme to draw with.
 *   tree: The chart's shapes as they are.
 *
 * Returns:
 *   The chart drawn anew; null when it can't be (no frame anchor: drawn
 *   before anchors existed).
 */
async function upgrade(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, group: PowerPoint.Shape, drawn: ChartSpec, theme: Theme, tree: Tree): Promise<Absorbed | null> {
  const anchor = tree.leaves.find((l) => l.name === ANCHOR);
  if (!anchor) return null;
  const here = normalizeSpec({ ...drawn, frame: frameOf(anchor) });
  const plans = planFor(here, theme);
  if (!plans) return null;
  const kids = matchShapes(plans, tree.leaves);
  const edits = findEdits(plans, await looksOf(ctx, plans, kids));
  const spec = normalizeSpec(applyEdits(here, edits));
  const next = planFor(spec, theme);
  if (!next) return null;
  const id = await drawChart(ctx, slide, spec, next, group);
  return { spec, edits, ...(id !== group.id && { redrawn: id }) };
}

/**
 * Finds each planned shape among a chart's shapes by kind and place (for
 * charts whose shapes have no names to go by): the one shape of the same
 * kind within a point of where it is planned.
 */
export function matchShapes<T extends { type: string; left: number; top: number; width: number; height: number }>(plans: ShapePlan[], shapes: T[]): Array<T | undefined> {
  const kind = (p: ShapePlan) => (p.geometry === 'Line' ? 'Line' : p.geometry === 'TextBox' ? 'TextBox' : 'GeometricShape');
  const near = (a: number, b: number) => Math.abs(a - b) <= 1;
  const used = new Set<T>();
  return plans.map((p) => {
    const hits = shapes.filter((s) => !used.has(s) && s.type === kind(p) && near(s.left, p.left) && near(s.top, p.top) && near(s.width, p.width) && near(s.height, p.height));
    if (hits.length !== 1) return undefined;
    used.add(hits[0]);
    return hits[0];
  });
}

/**
 * Finds the legend dragged as a whole (all of its shapes moved alike): it
 * becomes a free legend there; and a step arrow moved sideways (the arrow,
 * its head, its label or all of it): it stays at its new place along the
 * categories, its level lines and label drawn to it. Not when the chart was
 * resized.
 *
 * Args:
 *   spec: The chart as drawn.
 *   theme: Theme it was drawn with.
 *   plans: Its shapes as drawn.
 *   kids: The same shapes on the slide (undefined where deleted).
 */
export function findMoves(spec: ChartSpec, theme: Theme, plans: ShapePlan[], kids: Array<Box | undefined>): HandEdit[] {
  const anchor = kids[0];
  if (!anchor || Math.abs(anchor.width - plans[0].width) > 0.5 || Math.abs(anchor.height - plans[0].height) > 0.5) return [];
  // How far a shape moved within the chart.
  const shift = (i: number) => {
    const k = kids[i]!;
    return { dx: k.left - anchor.left - (plans[i].left - plans[0].left), dy: k.top - anchor.top - (plans[i].top - plans[0].top) };
  };
  const out: HandEdit[] = [];
  let scene: ReturnType<typeof layout> | undefined;
  for (const g of planGroups(plans)) {
    const here = g.members.filter((i) => kids[i]);
    const of = plans[g.members[0]].of;
    scene ??= layout(spec, theme);
    const d = of?.role === 'decoration' && of.index !== undefined ? spec.decorations?.[of.index] : undefined;
    const centers = scene.guides?.centers;
    if (d?.type === 'step') {
      if (!centers || centers.length < 2) continue;
      // Where the arrow went: its line, else its head, else its label, whichever moved sideways.
      const line = here.filter((i) => plans[i].geometry === 'Line' && plans[i].width < 0.5 && plans[i].height > 0.5);
      const heads = here.filter((i) => plans[i].geometry === 'Triangle');
      const label = here.filter((i) => plans[i].text);
      const moved = [...line, ...heads, ...label].find((i) => Math.abs(shift(i).dx) >= 1);
      if (moved === undefined) continue;
      const x = plans[moved].left + plans[moved].width / 2 - plans[0].left + shift(moved).dx;
      out.push({ kind: 'stepAt', index: of!.index!, at: Math.max(-0.5, Math.min(centers.length - 0.5, atOf(centers, x))) });
      continue;
    }
    if (here.length < 2 || of?.role !== 'legend') continue;
    const moves = here.map(shift);
    const { dx, dy } = moves[0];
    if (Math.abs(dx) < 1 && Math.abs(dy) < 1) continue;
    if (moves.some((m) => Math.abs(m.dx - dx) > 1 || Math.abs(m.dy - dy) > 1)) continue;
    const box = scene.guides?.legend;
    if (box) {
      const share = (v: number, of: number) => Math.round(Math.max(0, Math.min(1, v / of)) * 1000) / 1000;
      out.push({ kind: 'legendAt', x: share(box.x + dx, scene.w), y: share(box.y + dy, scene.h) });
    }
  }
  return out;
}

const dashOf = (d: string): Dash => (d === 'Solid' ? 'solid' : /Dot$/.test(d) && !/Dash/.test(d) ? 'dot' : 'dash');

function unitsKnown(p: ShapePlan): boolean {
  return (!p.adjust?.angles || Boolean(units.angle)) && (p.adjust?.ring === undefined || Boolean(units.ratio));
}

/** Default adjustment values to learn the units from, read from freshly added shapes. */
interface Probe {
  angle?: { value: OfficeExtension.ClientResult<number>; deg: number };
  ratio?: OfficeExtension.ClientResult<number>;
}

function probeUnits(created: PowerPoint.Shape[], plans: ShapePlan[]): Probe {
  const probe: Probe = {};
  const find = (g: ShapePlan['geometry']) => plans.findIndex((p) => p.geometry === g);
  const [pie, arc, donut] = [find('Pie'), find('BlockArc'), find('Donut')];
  if (units.angle === undefined) {
    // Defaults: a Pie ends at 270°, a Block Arc starts at 180°.
    if (pie >= 0) probe.angle = { value: created[pie].adjustments.get(1), deg: 270 };
    else if (arc >= 0) probe.angle = { value: created[arc].adjustments.get(0), deg: 180 };
  }
  if (units.ratio === undefined) {
    // Default ring: a quarter of the size.
    if (arc >= 0) probe.ratio = created[arc].adjustments.get(2);
    else if (donut >= 0) probe.ratio = created[donut].adjustments.get(0);
  }
  return probe;
}

function learnUnits(probe: Probe): void {
  if (probe.angle) units.angle = angleUnits(probe.angle.value.value, probe.angle.deg);
  if (probe.ratio) units.ratio = ratioScale(probe.ratio.value);
  if (units.angle === null || units.ratio === null) throw new NoAdjustments('PowerPoint reported shape adjustments DATUM does not understand.');
}
