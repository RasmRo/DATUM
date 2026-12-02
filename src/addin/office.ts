/**
 * Bridge between the task pane and PowerPoint (Office.js).
 *
 * The PowerPoint JavaScript API cannot draw free-form shapes, so charts are
 * written by round-tripping the current slide: export it as a one-slide
 * .pptx, update the chart with the same code the CLI uses, insert the result
 * after the original and delete the original. Requires PowerPointApi 1.8.
 */
import type { ChartSpec, DeepPartial, Theme } from '../core/types.ts';
import { CHART_TAG, Deck, THEME_TAG } from '../pptx/deck.ts';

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

/**
 * Inserts or updates a chart on the current slide.
 *
 * Args:
 *   spec: Chart spec; an `id` already on the slide updates that chart.
 *   theme: Deck theme overrides to render with.
 *
 * Returns:
 *   The stored spec (with id and frame filled in).
 */
export async function writeChart(spec: ChartSpec, theme: DeepPartial<Theme>): Promise<ChartSpec> {
  return PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.getSelectedSlides().getItemAt(0);
    slide.load('id,index');
    const exported = slide.exportAsBase64();
    await ctx.sync();

    const deck = new Deck(fromBase64(exported.value));
    deck.themeOverrides = theme;
    // Keep the position the user dragged the chart to; an id that is not on
    // this slide (e.g. a chart copied from elsewhere) becomes a new chart.
    const existing = spec.id ? deck.chart(spec.id) : undefined;
    const ref = deck.upsertChart(existing ? { ...spec, frame: existing.spec.frame } : { ...spec, id: undefined, frame: undefined }, 1);

    ctx.presentation.insertSlidesFromBase64(toBase64(deck.save()), {
      formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme,
      targetSlideId: slide.id,
    });
    await ctx.sync();
    const index = slide.index;
    slide.delete();
    await ctx.sync();

    const fresh = ctx.presentation.slides.getItemAt(index);
    fresh.load('id');
    fresh.shapes.load('items/id');
    await ctx.sync();
    ctx.presentation.setSelectedSlides([fresh.id]);
    const tags = fresh.shapes.items.map((s) => {
      const t = s.tags.getItemOrNullObject(CHART_TAG);
      t.load('value');
      return [s, t] as const;
    });
    await ctx.sync();
    const group = tags.find(([, t]) => !t.isNullObject && JSON.parse(t.value).id === ref.id)?.[0];
    if (group) fresh.setSelectedShapes([group.id]);
    await ctx.sync();
    return ref.spec;
  });
}

/** A DATUM chart found in the presentation. */
export interface DeckChart {
  /** 1-based slide number. */
  slide: number;
  spec: ChartSpec;
}

/** Loads every slide with the chart specs tagged on its top-level shapes. */
async function scan(ctx: PowerPoint.RequestContext) {
  const slides = ctx.presentation.slides;
  slides.load('items/id');
  await ctx.sync();
  slides.items.forEach((slide) => slide.shapes.load('items/id'));
  await ctx.sync();
  const tags = slides.items.map((slide) => slide.shapes.items.map((s) => s.tags.getItemOrNullObject(CHART_TAG)));
  tags.flat().forEach((t) => t.load('value'));
  await ctx.sync();
  return slides.items.map((slide, i) => ({
    slide,
    specs: tags[i].filter((t) => !t.isNullObject).map((t) => JSON.parse(t.value) as ChartSpec),
  }));
}

/** Lists all DATUM charts in the presentation. */
export async function deckCharts(): Promise<DeckChart[]> {
  return PowerPoint.run(async (ctx) => (await scan(ctx)).flatMap(({ specs }, i) => specs.map((spec) => ({ slide: i + 1, spec }))));
}

/**
 * Redraws DATUM charts across the presentation, one slide round-trip per
 * slide that has a chart to change.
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
  return PowerPoint.run(async (ctx) => {
    let count = 0;
    for (const { slide, specs } of await scan(ctx)) {
      const next = specs.map((s) => (change ? change(s) : s)).filter((s): s is ChartSpec => s !== null);
      if (!next.length) continue;
      const exported = slide.exportAsBase64();
      await ctx.sync();
      const deck = new Deck(fromBase64(exported.value));
      deck.themeOverrides = theme;
      // Keep positions the user dragged charts to (the tag may be older).
      for (const spec of next) deck.upsertChart({ ...spec, frame: deck.chart(spec.id!)?.spec.frame });
      count += next.length;
      ctx.presentation.insertSlidesFromBase64(toBase64(deck.save()), {
        formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme,
        targetSlideId: slide.id,
      });
      slide.delete();
      await ctx.sync();
    }
    return count;
  });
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
