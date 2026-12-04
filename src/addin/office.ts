/**
 * Bridge between the task pane and PowerPoint (Office.js).
 *
 * Charts are drawn in place with PowerPoint's shape API (see draw.ts). The
 * API can't draw free-form areas, so area charts (and pies on PowerPoint
 * without shape adjustments) are written by round-tripping their slide:
 * export it as a one-slide .pptx, update the chart with the same code the CLI
 * uses, insert the result after the original and delete the original. That
 * is heavy, so it only happens when the user asks (never for live updates).
 *
 * Every batch runs through one queue (queue.ts): PowerPoint has crashed on
 * overlapping batches. Requires PowerPointApi 1.8.
 */
import { newId, normalizeSpec } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, Frame, Theme } from '../core/types.ts';
import { CHART_TAG, Deck, THEME_TAG } from '../pptx/deck.ts';
import { applyEdits } from '../pptx/handedits.ts';
import { absorbEdits, chartShapeIds, currentFrame, drawChart, NoAdjustments, planFor } from './draw.ts';
import { inPowerPoint } from './queue.ts';

/** True when running inside PowerPoint with the APIs DATUM needs. */
export function officeReady(): boolean {
  return typeof Office !== 'undefined' && Office.context?.requirements?.isSetSupported('PowerPointApi', '1.8') === true;
}

/**
 * Reads the DATUM chart currently selected on the slide, if any.
 *
 * Returns:
 *   The chart spec, or null when no DATUM chart (or a part of one) is selected.
 */
export async function selectedChart(): Promise<ChartSpec | null> {
  return inPowerPoint(async (ctx) => (await selectedGroup(ctx))?.spec ?? null).catch(() => null);
}

/**
 * The selected DATUM chart's group and spec, or null.
 *
 * Args:
 *   ctx: Request context.
 *   detail: Also read which shapes inside the chart are selected (`Found.inside`).
 */
async function selectedGroup(ctx: PowerPoint.RequestContext, detail = false): Promise<Found | null> {
  const shapes = ctx.presentation.getSelectedShapes();
  shapes.load(detail ? 'items/id,items/name,items/type' : 'items/id');
  await ctx.sync();
  if (!shapes.items.length) return null;
  // Clicking into a chart selects a group inside it (the legend) or one of its
  // shapes; the chart's own group, up to three levels higher, carries the tag.
  let shape = shapes.items[0];
  const parents: PowerPoint.Shape[] = [];
  for (let depth = 0; depth < 4; depth++) {
    const own = shape.tags.getItemOrNullObject(CHART_TAG);
    own.load('value');
    await ctx.sync();
    if (!own.isNullObject) {
      const found: Found = { shape, spec: JSON.parse(own.value) as ChartSpec, part: depth > 0 };
      if (detail && depth > 0) found.inside = await insideOf(ctx, shapes.items, parents).catch(() => undefined);
      return found;
    }
    // Top-level shapes have no parent group, which makes this sync throw.
    try {
      const parent = shape.parentGroup;
      parent.load(detail ? 'id,name' : 'id');
      await ctx.sync();
      parents.push(parent);
      shape = parent;
    } catch {
      return null;
    }
  }
  return null;
}

/** The shapes selected inside a chart (not the chart as a whole). */
export interface Inside {
  /** Names of the selected shapes (unique within a chart). */
  names: string[];
  /** The group inside the chart they belong to (`Series: Sales`, `Legend`), if any. */
  group?: string;
  /** Names of every shape in that group. */
  members?: string[];
}

/**
 * Which shapes inside a chart are selected, and the group they are in.
 *
 * Args:
 *   ctx: Request context.
 *   items: The selected shapes (names and types loaded).
 *   parents: The first item's parent groups, up to the chart's own (names loaded).
 */
async function insideOf(ctx: PowerPoint.RequestContext, items: PowerPoint.Shape[], parents: PowerPoint.Shape[]): Promise<Inside> {
  const names = items.map((i) => i.name);
  // A shape in a group inside the chart: the group is the one right under the chart.
  const sub = parents.length >= 2 ? parents[parents.length - 2] : items.length === 1 && items[0].type === 'Group' ? items[0] : null;
  if (!sub) return { names };
  const kids = sub.group.shapes;
  kids.load('items/name');
  await ctx.sync();
  const members = kids.items.map((k) => k.name);
  // The group itself selected (Selection Pane): all of its shapes.
  return { names: sub === items[0] ? members : names, group: sub.name, members };
}

/** What the pane needs to know about the selection in PowerPoint. */
export interface Selection {
  /** The DATUM chart selected (or one of its shapes), if any. */
  chart: ChartSpec | null;
  /** The chart being edited, when it is on the slide shown but not selected. */
  open: ChartSpec | null;
  /** The chart (selected or open) changed because the user edited its shapes by hand. */
  absorbed: boolean;
  /** A part of the chart is selected (a group or shape inside it), not the whole chart. */
  part?: boolean;
  /** The shapes selected inside the chart, when they are still the chart's (not redrawn meanwhile). */
  inside?: Inside;
  /** The slide shown (its Office.js id). */
  slide?: string;
}

/**
 * Reads the selection: the chart selected, else the chart being edited if it
 * is on the slide shown (so the pane can keep it open when the user clicks
 * beside it). Either one takes in what the user changed on its shapes with
 * PowerPoint's own tools.
 *
 * Args:
 *   id: The chart being edited.
 *   theme: Deck theme overrides.
 */
export async function selection(id: string | undefined, theme: DeepPartial<Theme>): Promise<Selection> {
  const full = mergeTheme(DEFAULT_THEME, theme);
  return inPowerPoint(async (ctx): Promise<Selection> => {
    const slide = ctx.presentation.getSelectedSlides().getItemAt(0);
    slide.load('id');
    // A chart that lost shapes (or had its legend dragged) is drawn anew at once.
    const absorb = async (f: Found, upgrade = false) => {
      const done = await absorbEdits(ctx, f.shape, f.spec, full, slide, { upgrade, seen: settled }).catch(() => null);
      return done ? { spec: done.spec, redrawn: done.redrawn } : null;
    };
    const picked = await selectedGroup(ctx, true).catch(() => null);
    if (picked) {
      // A chart from an earlier version of DATUM gets its groups when it is first clicked.
      const done = await absorb(picked, true);
      // Drawn anew: the shape that was selected is gone; select the chart.
      if (done?.redrawn) {
        slide.setSelectedShapes([done.redrawn]);
        await ctx.sync();
      }
      const part = picked.part && !done?.redrawn;
      return { chart: done?.spec ?? picked.spec, open: null, absorbed: Boolean(done), part, inside: part ? picked.inside : undefined, slide: slide.id };
    }
    if (!id) return { chart: null, open: null, absorbed: false };
    await ctx.sync();
    const hit = (await scan(ctx, slide))[0].charts.find((c) => c.spec.id === id);
    if (!hit) return { chart: null, open: null, absorbed: false };
    const done = await absorb(hit);
    if (done?.redrawn) {
      // The user deleted part of the chart (which empties the selection): keep the chart selected.
      slide.setSelectedShapes([done.redrawn]);
      await ctx.sync();
      return { chart: done.spec, open: null, absorbed: true };
    }
    return { chart: null, open: done?.spec ?? hit.spec, absorbed: Boolean(done) };
  }).catch(() => ({ chart: null, open: null, absorbed: false }));
}

/**
 * The presentation's own Office theme (Design tab: colours and fonts) as a
 * DATUM theme, read from a copy of the slide shown (the API has no theme
 * colours).
 *
 * Returns:
 *   Palette, font and text colour; empty when the slide's theme has none.
 */
export async function officeTheme(): Promise<DeepPartial<Theme>> {
  return inPowerPoint(async (ctx) => {
    const exported = ctx.presentation.getSelectedSlides().getItemAt(0).exportAsBase64();
    await ctx.sync();
    return new Deck(fromBase64(exported.value)).officeTheme();
  });
}

/** The heading and body fonts of the presentation's design (its Office theme). */
export async function officeFonts(): Promise<{ heading?: string; body?: string }> {
  return inPowerPoint(async (ctx) => {
    const exported = ctx.presentation.getSelectedSlides().getItemAt(0).exportAsBase64();
    await ctx.sync();
    return new Deck(fromBase64(exported.value)).officeFonts();
  });
}

/** Reads the theme stored in the presentation (empty when none). */
export async function deckTheme(): Promise<DeepPartial<Theme>> {
  return inPowerPoint(async (ctx) => {
    const tag = ctx.presentation.tags.getItemOrNullObject(THEME_TAG);
    tag.load('value');
    await ctx.sync();
    return tag.isNullObject ? {} : JSON.parse(tag.value);
  });
}

/** Stores a theme in the presentation. */
export async function saveDeckTheme(theme: DeepPartial<Theme>): Promise<void> {
  await inPowerPoint(async (ctx) => {
    ctx.presentation.tags.add(THEME_TAG, JSON.stringify(theme));
    await ctx.sync();
  });
}

/** A chart group on a slide and the spec in its tag. */
interface Found {
  shape: PowerPoint.Shape;
  spec: ChartSpec;
  /** Found from a shape or group inside it (the selection is a part of the chart). */
  part?: boolean;
  /** What is selected inside the chart (when asked for). */
  inside?: Inside;
}

/** Hand edits taken in lately (see `AbsorbOptions.seen`), so PowerPoint's Undo can take them back. */
const settled = new Map<string, number>();

/**
 * Takes in a part of the selected chart the user dragged on the slide (a step
 * arrow, the legend): the chart is drawn around it at once. PowerPoint
 * reports no event when a shape is moved, so the pane asks while a part of
 * a chart is selected.
 *
 * Args:
 *   theme: Deck theme overrides.
 *
 * Returns:
 *   The chart with the drag taken in; null when nothing was dragged.
 */
export async function settleMoves(theme: DeepPartial<Theme>): Promise<ChartSpec | null> {
  const full = mergeTheme(DEFAULT_THEME, theme);
  return inPowerPoint(async (ctx) => {
    const picked = await selectedGroup(ctx);
    if (!picked?.part) return null;
    const slide = ctx.presentation.getSelectedSlides().getItemAt(0);
    const done = await absorbEdits(ctx, picked.shape, picked.spec, full, slide, { movesOnly: true, seen: settled });
    if (!done) return null;
    if (done.redrawn) {
      slide.setSelectedShapes([done.redrawn]);
      await ctx.sync();
    }
    return done.spec;
  }).catch(() => null);
}

/** Loads every slide (or one) with the DATUM charts among its top-level shapes. */
async function scan(ctx: PowerPoint.RequestContext, only?: PowerPoint.Slide): Promise<Array<{ slide: PowerPoint.Slide; charts: Found[] }>> {
  let slides: PowerPoint.Slide[];
  if (only) slides = [only];
  else {
    const all = ctx.presentation.slides;
    all.load('items/id');
    await ctx.sync();
    slides = all.items;
  }
  slides.forEach((slide) => slide.shapes.load('items/id'));
  await ctx.sync();
  const tags = slides.map((slide) => slide.shapes.items.map((shape) => ({ shape, tag: shape.tags.getItemOrNullObject(CHART_TAG) })));
  tags.flat().forEach((t) => t.tag.load('value'));
  await ctx.sync();
  return slides.map((slide, i) => ({
    slide,
    charts: tags[i].flatMap(({ shape, tag }) => {
      if (tag.isNullObject) return [];
      try {
        return [{ shape, spec: JSON.parse(tag.value) as ChartSpec }];
      } catch {
        return [];
      }
    }),
  }));
}

/**
 * Whether a chart can be drawn in place (and so updated quickly and often).
 *
 * Args:
 *   spec: The chart.
 *   theme: Deck theme overrides.
 *
 * Returns:
 *   False for charts that need the slide round-trip (area charts).
 */
export function drawsInPlace(spec: ChartSpec, theme: DeepPartial<Theme>): boolean {
  if (!officeReady()) return false;
  try {
    const frame = spec.frame ?? { x: 0, y: 0, w: 640, h: 360 };
    return planFor(normalizeSpec({ ...spec, frame }), mergeTheme(DEFAULT_THEME, theme)) !== null;
  } catch {
    return true;
  }
}

/** Raised by `writeChart` with `insert: false` when the chart is no longer in the presentation. */
export class ChartGone extends Error {}

/** How `writeChart` behaves. */
export interface WriteOptions {
  /** Select the chart afterwards (default). Without it, a chart that was
   *  selected stays selected even when it had to be drawn anew. */
  select?: boolean;
  /** Insert the chart when there is none with its id (default); otherwise raise `ChartGone`. */
  insert?: boolean;
  /** Slide (1-based) for a new chart instead of the current one; past the last slide, a new slide. */
  slide?: number;
}

/**
 * Inserts a chart on the current slide, or updates it where it is.
 *
 * Args:
 *   spec: Chart spec. A chart with the same `id` is updated: the selected
 *     one, else the one on the current slide, else the one anywhere in the
 *     deck (e.g. a chart Excel sends again).
 *   theme: Deck theme overrides to render with.
 *   opts: Selection and insertion, see `WriteOptions`.
 *
 * Returns:
 *   The stored spec (with id and frame filled in).
 *
 * Raises:
 *   ChartGone: `insert` is false and the chart was deleted.
 */
export async function writeChart(spec: ChartSpec, theme: DeepPartial<Theme>, opts: WriteOptions = {}): Promise<ChartSpec> {
  const { select = true, insert = true } = opts;
  const full = mergeTheme(DEFAULT_THEME, theme);
  return inPowerPoint(async (ctx) => {
    const current = await targetSlide(ctx, opts.slide);
    const selected = ctx.presentation.getSelectedShapes();
    current.load('id');
    selected.load('items/id');
    const deck = await scan(ctx);
    const picked = new Set(selected.items.map((s) => s.id));
    const hits = deck.flatMap(({ slide, charts }) => charts.filter((c) => spec.id && c.spec.id === spec.id).map((c) => ({ slide, found: c })));
    const hit = hits.find((x) => picked.has(x.found.shape.id)) ?? hits.find((x) => x.slide.id === current.id) ?? hits[0];
    if (!hit && !insert) throw new ChartGone('The chart is no longer in the presentation.');
    const slide = hit?.slide ?? current;
    const wasSelected = hit ? await isSelected(ctx, hit.found.shape, picked) : false;
    if (hit) {
      // Keep what the user changed by hand since the chart was drawn.
      const absorbed = await absorbEdits(ctx, hit.found.shape, hit.found.spec, full).catch(() => null);
      if (absorbed) {
        spec = applyEdits(spec, absorbed.edits, hit.found.spec);
        hit.found.spec = absorbed.spec;
      }
    }
    // Keep the position the user dragged the chart to, unless the caller moved it (agents can).
    const moved = spec.frame && hit?.found.spec.frame && JSON.stringify(spec.frame) !== JSON.stringify(hit.found.spec.frame);
    const next = hit
      ? normalizeSpec({ ...spec, frame: moved ? spec.frame : await currentFrame(ctx, hit.found.shape, hit.found.spec, full) })
      : normalizeSpec({ ...spec, frame: spec.frame ?? (await defaultFrame(ctx, current)) });
    const id = await drawOne(ctx, slide, next, full, hit?.found.shape);
    if (!id) await replaceSlide(ctx, slide, [next], theme, select || wasSelected ? next.id : undefined);
    // A chart drawn anew is a new group: select it again if the old one was.
    else if (select || (wasSelected && id !== hit?.found.shape.id)) {
      slide.setSelectedShapes([id]);
      await ctx.sync();
    }
    return next;
  });
}

/** The current slide, or slide `n` (1-based); past the last slide, a new one at the end. */
async function targetSlide(ctx: PowerPoint.RequestContext, n?: number): Promise<PowerPoint.Slide> {
  if (!n) {
    const current = ctx.presentation.getSelectedSlides().getItemAt(0);
    current.load('id');
    return current;
  }
  const slides = ctx.presentation.slides;
  slides.load('items/id');
  await ctx.sync();
  if (n <= slides.items.length) return slides.items[n - 1];
  slides.add();
  await ctx.sync();
  const added = slides.getItemAt(slides.items.length);
  added.load('id');
  await ctx.sync();
  return added;
}

/** Whether a chart's group, or a shape in it, is among the selected shapes. */
async function isSelected(ctx: PowerPoint.RequestContext, group: PowerPoint.Shape, picked: Set<string>): Promise<boolean> {
  if (picked.has(group.id)) return true;
  if (!picked.size) return false;
  return (await chartShapeIds(ctx, group)).some((id) => picked.has(id));
}

/** Draws a chart in place; null when it needs the slide round-trip. */
async function drawOne(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, spec: ChartSpec, theme: Theme, old?: PowerPoint.Shape): Promise<string | null> {
  const plans = planFor(spec, theme);
  if (!plans) return null;
  try {
    return await drawChart(ctx, slide, spec, plans, old);
  } catch (e) {
    if (e instanceof NoAdjustments) return null;
    throw e;
  }
}

/** A DATUM chart found in the presentation. */
export interface DeckChart {
  /** 1-based slide number. */
  slide: number;
  spec: ChartSpec;
}

/** Lists all DATUM charts in the presentation. */
export async function deckCharts(): Promise<DeckChart[]> {
  return inPowerPoint(async (ctx) => (await scan(ctx)).flatMap(({ charts }, i) => charts.map(({ spec }) => ({ slide: i + 1, spec }))));
}

/**
 * Gives copies of a chart (Ctrl+D, copy and paste) their own id, so editing
 * one never changes the other. Only the tag changes; nothing is redrawn.
 *
 * Returns:
 *   Number of charts that got a new id.
 */
export async function separateCopies(): Promise<number> {
  return inPowerPoint(async (ctx) => {
    const seen = new Set<string>();
    let n = 0;
    for (const { charts } of await scan(ctx)) {
      for (const c of charts) {
        if (!c.spec.id || !seen.has(c.spec.id)) {
          if (c.spec.id) seen.add(c.spec.id);
          continue;
        }
        c.shape.tags.add(CHART_TAG, JSON.stringify({ ...c.spec, id: newId() }));
        n++;
      }
    }
    if (n) await ctx.sync();
    return n;
  });
}

/** What `rewriteCharts` did. */
export interface Rewrite {
  /** Charts redrawn, as stored. */
  done: ChartSpec[];
  /** Charts left alone because they need the slide round-trip (`slides: false`). */
  skipped: ChartSpec[];
  /** Charts that failed; the others were still drawn. */
  failed: Array<{ spec: ChartSpec; error: string }>;
}

/**
 * Redraws DATUM charts across the presentation, each on its own: one chart
 * that fails doesn't stop the others.
 *
 * Args:
 *   theme: Deck theme overrides to render with.
 *   change: Returns the new spec for a chart, or null to leave it alone.
 *     Omit to redraw every chart (e.g. after a theme change).
 *   slides: Whether charts that need the slide round-trip may use it. Live
 *     updates pass false: those charts wait for the user.
 *
 * Returns:
 *   What was drawn, skipped and failed.
 */
export async function rewriteCharts(theme: DeepPartial<Theme>, change?: (spec: ChartSpec) => ChartSpec | null, slides = true): Promise<Rewrite> {
  const full = mergeTheme(DEFAULT_THEME, theme);
  const out: Rewrite = { done: [], skipped: [], failed: [] };
  await inPowerPoint(async (ctx) => {
    for (const { slide, charts } of await scan(ctx)) {
      const later: ChartSpec[] = [];
      for (const found of charts) {
        let wanted = change ? change(found.spec) : found.spec;
        if (!wanted) continue;
        // Keep what the user changed by hand since the chart was drawn.
        const absorbed = await absorbEdits(ctx, found.shape, found.spec, full).catch(() => null);
        if (absorbed) {
          wanted = change ? applyEdits(wanted, absorbed.edits, found.spec) : absorbed.spec;
          found.spec = absorbed.spec;
        }
        try {
          const next = normalizeSpec({ ...wanted, frame: await currentFrame(ctx, found.shape, found.spec, full) });
          if (await drawOne(ctx, slide, next, full, found.shape)) out.done.push(next);
          else if (slides) later.push(next);
          else out.skipped.push(next);
        } catch (e) {
          out.failed.push({ spec: wanted, error: (e as Error).message });
        }
      }
      if (!later.length) continue;
      try {
        await replaceSlide(ctx, slide, later, theme);
        out.done.push(...later);
      } catch (e) {
        out.failed.push(...later.map((spec) => ({ spec, error: (e as Error).message })));
      }
    }
  });
  return out;
}

/**
 * The spec stored with a chart on the slide shown (what PowerPoint's Undo
 * may have brought back).
 *
 * Args:
 *   id: The chart.
 *
 * Returns:
 *   The spec, or null when the chart isn't on the slide shown.
 */
export async function storedChart(id: string): Promise<ChartSpec | null> {
  return inPowerPoint(async (ctx) => {
    const slide = ctx.presentation.getSelectedSlides().getItemAt(0);
    slide.load('id');
    await ctx.sync();
    return (await scan(ctx, slide))[0].charts.find((c) => c.spec.id === id)?.spec ?? null;
  }).catch(() => null);
}

/**
 * Stores a changed spec on a chart without redrawing it (for settings that
 * don't change the drawing, such as automatic updates).
 */
export async function retagChart(spec: ChartSpec): Promise<void> {
  await inPowerPoint(async (ctx) => {
    for (const { charts } of await scan(ctx)) {
      const hit = charts.find((c) => c.spec.id === spec.id);
      if (!hit) continue;
      hit.shape.tags.add(CHART_TAG, JSON.stringify({ ...spec, frame: hit.spec.frame }));
      await ctx.sync();
      return;
    }
  });
}

/**
 * Selects a chart and shows its slide.
 *
 * Returns:
 *   The slide number (1-based); 0 when there is no such chart.
 */
export async function showChart(id: string): Promise<number> {
  return inPowerPoint(async (ctx) => {
    for (const [i, { slide, charts }] of (await scan(ctx)).entries()) {
      const hit = charts.find((c) => c.spec.id === id);
      if (!hit) continue;
      ctx.presentation.setSelectedSlides([slide.id]);
      slide.setSelectedShapes([hit.shape.id]);
      await ctx.sync();
      return i + 1;
    }
    return 0;
  });
}

/**
 * Deletes a chart from the presentation.
 *
 * Returns:
 *   False when there is no such chart.
 */
export async function removeChart(id: string): Promise<boolean> {
  return inPowerPoint(async (ctx) => {
    const hits = (await scan(ctx)).flatMap(({ charts }) => charts.filter((c) => c.spec.id === id));
    hits.forEach((c) => c.shape.delete());
    await ctx.sync();
    return hits.length > 0;
  });
}

/** The id of the selected DATUM chart, if any. */
export async function selectedChartId(): Promise<string | null> {
  return (await selectedChart())?.id ?? null;
}

/**
 * Writes charts by replacing their slide with an updated copy (for charts the
 * shape API can't draw).
 *
 * Args:
 *   ctx: Request context.
 *   slide: The slide (with `id` loaded).
 *   specs: Charts to insert or update on it, with frames.
 *   theme: Deck theme overrides.
 *   select: Id of a chart to select afterwards.
 */
async function replaceSlide(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, specs: ChartSpec[], theme: DeepPartial<Theme>, select?: string): Promise<void> {
  slide.load('index');
  const exported = slide.exportAsBase64();
  await ctx.sync();
  const deck = new Deck(fromBase64(exported.value));
  deck.themeOverrides = theme;
  for (const spec of specs) deck.upsertChart(spec, 1);
  ctx.presentation.insertSlidesFromBase64(toBase64(deck.save()), {
    formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme,
    targetSlideId: slide.id,
  });
  await ctx.sync();
  const index = slide.index;
  slide.delete();
  await ctx.sync();
  if (!select) return;
  const fresh = ctx.presentation.slides.getItemAt(index);
  fresh.load('id');
  await ctx.sync();
  ctx.presentation.setSelectedSlides([fresh.id]);
  const hit = (await scan(ctx, fresh))[0].charts.find((c) => c.spec.id === select);
  if (hit) fresh.setSelectedShapes([hit.shape.id]);
  await ctx.sync();
}

/** A shape the user picked as the place for a new chart. */
export interface PlaceTarget {
  /** Its position and size. */
  frame: Frame;
  /** An empty placeholder or shape (a box the user drew): the chart replaces it. Else it has content the chart would cover. */
  empty: boolean;
  slideId: string;
  shapeId: string;
}

/**
 * The selected shape as a place for a new chart.
 *
 * Returns:
 *   Null unless exactly one shape is selected (DATUM charts don't count).
 */
export async function placeTarget(): Promise<PlaceTarget | null> {
  return inPowerPoint(async (ctx): Promise<PlaceTarget | null> => {
    const shapes = ctx.presentation.getSelectedShapes();
    const slides = ctx.presentation.getSelectedSlides();
    shapes.load('items/id,items/type,items/left,items/top,items/width,items/height');
    slides.load('items/id');
    await ctx.sync();
    if (shapes.items.length !== 1 || slides.items.length !== 1) return null;
    const s = shapes.items[0];
    const tag = s.tags.getItemOrNullObject(CHART_TAG);
    tag.load('value');
    await ctx.sync();
    if (!tag.isNullObject) return null;
    let empty = false;
    if (s.type === 'Placeholder' || s.type === 'GeometricShape' || s.type === 'TextBox') {
      // Shapes without a text frame (picture placeholders, ...) count as full.
      const text = s.textFrame;
      text.load('hasText');
      empty = await ctx.sync().then(
        () => !text.hasText,
        () => false,
      );
    }
    const r = (v: number) => Math.round(v * 10) / 10;
    return { frame: { x: r(s.left), y: r(s.top), w: r(s.width), h: r(s.height) }, empty, slideId: slides.items[0].id, shapeId: s.id };
  }).catch(() => null);
}

/** Deletes a shape (the placeholder a new chart took the place of). */
export async function deleteShape(slideId: string, shapeId: string): Promise<void> {
  await inPowerPoint(async (ctx) => {
    ctx.presentation.slides.getItem(slideId).shapes.getItem(shapeId).delete();
    await ctx.sync();
  });
}

let slideFrame: Frame | undefined;

/** Default position for a new chart: below the title area of a slide of this deck's size. */
async function defaultFrame(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide): Promise<Frame> {
  if (!slideFrame) {
    const exported = slide.exportAsBase64();
    await ctx.sync();
    slideFrame = new Deck(fromBase64(exported.value)).defaultFrame();
  }
  return slideFrame;
}

/**
 * Registers a callback for selection changes in the document.
 *
 * Args:
 *   fn: Called whenever the user selects something else.
 */
export function onSelectionChange(fn: () => void): void {
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, fn);
}

/** Decodes base64 into bytes. */
export function fromBase64(b64: string): Uint8Array {
  return Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
}

/** Encodes bytes as base64 (chunked to avoid call-stack limits). */
export function toBase64(bytes: Uint8Array): string {
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
}
