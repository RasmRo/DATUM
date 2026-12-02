/**
 * Bridge between the task pane and PowerPoint (Office.js).
 *
 * Charts are drawn in place with PowerPoint's shape API (see draw.ts). The
 * API can't draw free-form shapes, so pie and area charts are written by
 * round-tripping their slide instead: export it as a one-slide .pptx, update
 * the chart with the same code the CLI uses, insert the result after the
 * original and delete the original. Requires PowerPointApi 1.8.
 */
import { normalizeSpec } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, Frame, Theme } from '../core/types.ts';
import { CHART_TAG, Deck, THEME_TAG } from '../pptx/deck.ts';
import { currentFrame, drawPlans, planFor } from './draw.ts';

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
  return PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.getSelectedShapes();
    shapes.load('items/id');
    await ctx.sync();
    if (!shapes.items.length) return null;
    const shape = shapes.items[0];
    const own = shape.tags.getItemOrNullObject(CHART_TAG);
    own.load('value');
    await ctx.sync();
    if (!own.isNullObject) return JSON.parse(own.value) as ChartSpec;
    // Clicking into a group selects a child; its parent group carries the tag.
    // Top-level shapes have no parent group, which makes this sync throw.
    const parent = shape.parentGroup.tags.getItemOrNullObject(CHART_TAG);
    parent.load('value');
    await ctx.sync();
    return parent.isNullObject ? null : (JSON.parse(parent.value) as ChartSpec);
  }).catch(() => null);
}

/** Reads the theme stored in the presentation (empty when none). */
export async function deckTheme(): Promise<DeepPartial<Theme>> {
  return PowerPoint.run(async (ctx) => {
    const tag = ctx.presentation.tags.getItemOrNullObject(THEME_TAG);
    tag.load('value');
    await ctx.sync();
    return tag.isNullObject ? {} : JSON.parse(tag.value);
  });
}

/** Stores a theme in the presentation. */
export async function saveDeckTheme(theme: DeepPartial<Theme>): Promise<void> {
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.tags.add(THEME_TAG, JSON.stringify(theme));
    await ctx.sync();
  });
}

/** A chart group on a slide and the spec in its tag. */
interface Found {
  shape: PowerPoint.Shape;
  spec: ChartSpec;
}

/** Loads every slide with the DATUM charts among its top-level shapes. */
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
 * Inserts a chart on the current slide, or updates it in place.
 *
 * Args:
 *   spec: Chart spec; an `id` already on the slide updates that chart.
 *   theme: Deck theme overrides to render with.
 *
 * Returns:
 *   The stored spec (with id and frame filled in).
 */
export async function writeChart(spec: ChartSpec, theme: DeepPartial<Theme>): Promise<ChartSpec> {
  const full = mergeTheme(DEFAULT_THEME, theme);
  return PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.getSelectedSlides().getItemAt(0);
    slide.load('id');
    const [{ charts }] = await scan(ctx, slide);
    const existing = spec.id ? charts.find((c) => c.spec.id === spec.id) : undefined;
    let next: ChartSpec;
    if (existing) {
      // Keep the position the user dragged the chart to.
      next = normalizeSpec({ ...spec, frame: await currentFrame(ctx, existing.shape, existing.spec, full) });
    } else {
      // A chart pasted twice (or copied from elsewhere) gets its own id.
      const taken = spec.id ? (await scan(ctx)).some((s) => s.charts.some((c) => c.spec.id === spec.id)) : false;
      next = normalizeSpec({ ...spec, id: taken ? undefined : spec.id, frame: spec.frame ?? (await defaultFrame(ctx, slide)) });
    }
    const plans = planFor(next, full);
    if (plans) {
      const id = await drawPlans(ctx, slide, next, plans, existing?.shape);
      slide.setSelectedShapes([id]);
      await ctx.sync();
    } else {
      await replaceSlide(ctx, slide, [next], theme, next.id);
    }
    return next;
  });
}

/** A DATUM chart found in the presentation. */
export interface DeckChart {
  /** 1-based slide number. */
  slide: number;
  spec: ChartSpec;
}

/** Lists all DATUM charts in the presentation. */
export async function deckCharts(): Promise<DeckChart[]> {
  return PowerPoint.run(async (ctx) => (await scan(ctx)).flatMap(({ charts }, i) => charts.map(({ spec }) => ({ slide: i + 1, spec }))));
}

/**
 * Redraws DATUM charts across the presentation: in place where possible,
 * otherwise one slide round-trip per slide.
 *
 * Args:
 *   theme: Deck theme overrides to render with.
 *   change: Returns the new spec for a chart, or null to leave it alone.
 *     Omit to redraw every chart (e.g. after a theme change).
 *
 * Returns:
 *   Number of charts redrawn.
 */
export async function rewriteCharts(theme: DeepPartial<Theme>, change?: (spec: ChartSpec) => ChartSpec | null): Promise<number> {
  const full = mergeTheme(DEFAULT_THEME, theme);
  return PowerPoint.run(async (ctx) => {
    let count = 0;
    for (const { slide, charts } of await scan(ctx)) {
      const todo: Array<{ found: Found; spec: ChartSpec }> = [];
      for (const found of charts) {
        const next = change ? change(found.spec) : found.spec;
        if (next) todo.push({ found, spec: normalizeSpec({ ...next, frame: await currentFrame(ctx, found.shape, found.spec, full) }) });
      }
      if (!todo.length) continue;
      const plans = todo.map((t) => planFor(t.spec, full));
      if (plans.every(Boolean)) {
        for (const [i, t] of todo.entries()) await drawPlans(ctx, slide, t.spec, plans[i]!, t.found.shape);
      } else {
        await replaceSlide(
          ctx,
          slide,
          todo.map((t) => t.spec),
          theme,
        );
      }
      count += todo.length;
    }
    return count;
  });
}

/**
 * Stores a changed spec on a chart without redrawing it (for settings that
 * don't change the drawing, such as automatic updates).
 */
export async function retagChart(spec: ChartSpec): Promise<void> {
  await PowerPoint.run(async (ctx) => {
    for (const { charts } of await scan(ctx)) {
      const hit = charts.find((c) => c.spec.id === spec.id);
      if (!hit) continue;
      hit.shape.tags.add(CHART_TAG, JSON.stringify({ ...spec, frame: hit.spec.frame }));
      await ctx.sync();
      return;
    }
  });
}

/** Selects a chart and shows its slide. */
export async function showChart(id: string): Promise<void> {
  await PowerPoint.run(async (ctx) => {
    for (const { slide, charts } of await scan(ctx)) {
      const hit = charts.find((c) => c.spec.id === id);
      if (!hit) continue;
      ctx.presentation.setSelectedSlides([slide.id]);
      slide.setSelectedShapes([hit.shape.id]);
      await ctx.sync();
      return;
    }
  });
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
