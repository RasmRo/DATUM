/**
 * High-level presentation API used by the CLI, the MCP server and the add-in.
 *
 * Each DATUM chart is a group shape on a slide. Its spec is stored as JSON in
 * a PowerPoint tag named `DATUM` on that group, and the deck theme in a
 * presentation tag named `DATUM_THEME`. PowerPoint keeps tags when shapes are
 * copied, moved or resized, so the spec travels with the chart.
 */
import { layout } from '../charts/index.ts';
import { normalizeSpec } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, Frame, Theme } from '../core/types.ts';
import { blankDeck, slideXml } from './blank.ts';
import { groupXml } from './drawingml.ts';
import { chartName } from './native.ts';
import { readOfficeFonts, readOfficeTheme } from './officetheme.ts';
import { Package, REL } from '../ooxml/package.ts';
import { children, els, fragment, NS, parseXml } from '../ooxml/xml.ts';

export const CHART_TAG = 'DATUM';
export const THEME_TAG = 'DATUM_THEME';
const TAGS_CT = 'application/vnd.openxmlformats-officedocument.presentationml.tags+xml';
const SLIDE_CT = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
const EMU = 12700;

/** A chart found in a deck. */
export interface ChartRef {
  id: string;
  /** 1-based slide number. */
  slide: number;
  /** The spec, with `frame` reflecting the chart's current position on the slide. */
  spec: ChartSpec;
}

/** A presentation opened for reading and editing. */
export class Deck {
  pkg: Package;
  /** Partial theme stored in the deck (may be empty). */
  themeOverrides: DeepPartial<Theme>;

  /**
   * Opens a presentation.
   *
   * Args:
   *   bytes: The .pptx file contents.
   */
  constructor(bytes: Uint8Array) {
    this.pkg = new Package(bytes);
    const raw = this.readTag('ppt/presentation.xml', this.presentationDoc().documentElement, THEME_TAG);
    this.themeOverrides = raw ? JSON.parse(raw) : {};
  }

  /**
   * Creates a new, empty presentation.
   *
   * Args:
   *   theme: Optional partial theme; stored in the deck and used for the Office theme.
   *
   * Returns:
   *   The new deck.
   */
  static create(theme: DeepPartial<Theme> = {}): Deck {
    const deck = new Deck(blankDeck(mergeTheme(DEFAULT_THEME, theme)));
    if (Object.keys(theme).length) deck.setTheme(theme, false);
    return deck;
  }

  /** The effective theme: defaults merged with the deck's overrides. */
  get theme(): Theme {
    return mergeTheme(DEFAULT_THEME, this.themeOverrides);
  }

  /**
   * The presentation's own Office theme (its colours and fonts, as the
   * Design tab sets them), as a DATUM theme; see `readOfficeTheme`. Empty
   * when the deck has none.
   */
  officeTheme(): DeepPartial<Theme> {
    const part = this.officeThemePart();
    return part ? readOfficeTheme(this.pkg.xml(part)) : {};
  }

  /** The heading and body fonts of the presentation's design (its Office theme). */
  officeFonts(): { heading?: string; body?: string } {
    const part = this.officeThemePart();
    return part ? readOfficeFonts(this.pkg.xml(part)) : {};
  }

  private officeThemePart(): string | undefined {
    const part = this.pkg.rels(this.firstMaster()).find((r) => r.type.endsWith('/theme'))?.target;
    return part && this.pkg.has(part) ? part : undefined;
  }

  /** Serialises the deck to .pptx bytes. */
  save(): Uint8Array {
    return this.pkg.toBytes();
  }

  /** Slide size in points. */
  slideSize(): { w: number; h: number } {
    const sz = els(this.presentationDoc(), NS.p, 'sldSz')[0];
    return { w: Number(sz.getAttribute('cx')) / EMU, h: Number(sz.getAttribute('cy')) / EMU };
  }

  /** Slide part paths in presentation order. */
  slidePaths(): string[] {
    const rels = new Map(this.pkg.rels('ppt/presentation.xml').map((r) => [r.id, r.target]));
    return els(this.presentationDoc(), NS.p, 'sldId').map((s) => rels.get(s.getAttributeNS(NS.r, 'id')!)!);
  }

  /** Lists every DATUM chart in the deck. */
  charts(): ChartRef[] {
    return this.slidePaths().flatMap((path, i) => {
      const doc = this.pkg.xml(path);
      return chartGroups(doc).flatMap((g) => {
        const raw = this.readTag(path, g, CHART_TAG);
        if (!raw) return [];
        const spec = JSON.parse(raw) as ChartSpec;
        spec.frame = currentFrame(g, spec.frame);
        return [{ id: spec.id!, slide: i + 1, spec }];
      });
    });
  }

  /** Finds a chart by id. */
  chart(id: string): ChartRef | undefined {
    return this.charts().find((c) => c.id === id);
  }

  /**
   * Inserts a chart or updates the chart with the same `id`.
   *
   * Args:
   *   input: Chart spec. Without `frame`, an existing chart keeps its current
   *     position and a new chart gets a default frame below the slide title.
   *   slide: 1-based slide number for new charts; defaults to a new slide.
   *
   * Returns:
   *   The stored chart.
   *
   * Raises:
   *   SpecError: If the spec is invalid.
   */
  upsertChart(input: ChartSpec, slide?: number): ChartRef {
    const existing = input.id ? this.chart(input.id) : undefined;
    const spec = normalizeSpec({ ...input, frame: input.frame ?? existing?.spec.frame ?? this.defaultFrame() });
    const index = existing?.slide ?? slide ?? this.addSlide();
    const path = this.slidePaths()[index - 1];
    if (!path) throw new Error(`Slide ${index} does not exist (deck has ${this.slidePaths().length})`);
    const doc = this.pkg.xml(path);
    const old = existing ? chartGroups(doc).find((g) => JSON.parse(this.readTag(path, g, CHART_TAG) ?? '{}').id === spec.id) : undefined;

    const relId = (old && tagRelId(old)) || this.pkg.addRel(path, REL.tags, this.newTagPart());
    this.writeTag(this.tagPart(path, relId), CHART_TAG, JSON.stringify(spec));

    const scene = layout(spec, this.theme);
    const xml = groupXml(scene, { frame: spec.frame!, firstId: maxShapeId(doc) + 1, name: chartName(spec), tagRelId: relId });
    const group = fragment(doc, xml);
    const tree = els(doc, NS.p, 'spTree')[0];
    if (old) old.parentNode!.replaceChild(group, old);
    else tree.appendChild(group);
    this.pkg.write(path, doc);
    return { id: spec.id!, slide: index, spec };
  }

  /**
   * Deletes a chart.
   *
   * Args:
   *   id: Chart id.
   *
   * Returns:
   *   True if a chart was removed.
   */
  removeChart(id: string): boolean {
    for (const path of this.slidePaths()) {
      const doc = this.pkg.xml(path);
      for (const g of chartGroups(doc)) {
        const raw = this.readTag(path, g, CHART_TAG);
        if (!raw || JSON.parse(raw).id !== id) continue;
        const relId = tagRelId(g)!;
        const part = this.tagPart(path, relId);
        g.parentNode!.removeChild(g);
        this.pkg.write(path, doc);
        this.pkg.removeRel(path, relId);
        this.pkg.remove(part);
        this.pkg.removeContentType(part);
        return true;
      }
    }
    return false;
  }

  /** Re-renders every chart, e.g. after a theme change. Returns the count. */
  renderAll(): number {
    const all = this.charts();
    for (const c of all) this.upsertChart(c.spec);
    return all.length;
  }

  /**
   * Stores a (partial) theme in the deck.
   *
   * Args:
   *   theme: Partial theme; replaces any previously stored overrides.
   *   rerender: Re-render all charts with the new theme.
   */
  setTheme(theme: DeepPartial<Theme>, rerender = true): void {
    this.themeOverrides = theme;
    const pres = 'ppt/presentation.xml';
    const doc = this.presentationDoc();
    let relId = tagRelId(doc.documentElement);
    if (!relId) {
      relId = this.pkg.addRel(pres, REL.tags, this.newTagPart());
      const lst = fragment(doc, `<p:custDataLst><p:tags r:id="${relId}"/></p:custDataLst>`);
      // Schema order: custDataLst precedes kinsoku, defaultTextStyle, modifyVerifier and extLst.
      const before = Array.from(doc.documentElement.childNodes).find(
        (n) => n.nodeType === 1 && ['kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst'].includes((n as Element).localName),
      );
      doc.documentElement.insertBefore(lst, before ?? null);
      this.pkg.write(pres, doc);
    }
    this.writeTag(this.tagPart(pres, relId), THEME_TAG, JSON.stringify(theme));
    if (rerender) this.renderAll();
  }

  /**
   * Appends a slide using the deck's "Title Only" (or blank) layout.
   *
   * Args:
   *   title: Optional slide title.
   *
   * Returns:
   *   The new 1-based slide number.
   */
  addSlide(title?: string): number {
    const layouts = this.pkg.rels(this.firstMaster()).filter((r) => r.type === REL.layout).map((r) => r.target);
    const typeOf = (p: string) => this.pkg.xml(p).documentElement.getAttribute('type');
    const chosen = layouts.find((p) => typeOf(p) === 'titleOnly') ?? layouts.find((p) => typeOf(p) === 'blank') ?? layouts[0];
    const hasTitle = els(this.pkg.xml(chosen), NS.p, 'ph').some((ph) => ph.getAttribute('type') === 'title');
    const path = this.pkg.freeName('ppt/slides/slide#.xml');
    this.pkg.write(path, slideXml(title, hasTitle));
    this.pkg.addRel(path, REL.layout, chosen);
    this.pkg.setContentType(path, SLIDE_CT);

    const pres = this.presentationDoc();
    const relId = this.pkg.addRel('ppt/presentation.xml', REL.slide, path);
    let list = els(pres, NS.p, 'sldIdLst')[0];
    if (!list) {
      list = fragment(pres, '<p:sldIdLst/>');
      pres.documentElement.insertBefore(list, els(pres, NS.p, 'sldSz')[0]);
    }
    const ids = els(pres, NS.p, 'sldId').map((s) => Number(s.getAttribute('id')));
    list.appendChild(fragment(pres, `<p:sldId id="${Math.max(255, ...ids) + 1}" r:id="${relId}"/>`));
    this.pkg.write('ppt/presentation.xml', pres);
    return ids.length + 1;
  }

  /** Default chart frame: below the title area, scaled to the slide size. */
  defaultFrame(): Frame {
    const { w, h } = this.slideSize();
    return { x: round(w * 0.0625), y: round(h * 0.2), w: round(w * 0.875), h: round(h * 0.7) };
  }

  private presentationDoc(): Document {
    return this.pkg.xml('ppt/presentation.xml');
  }

  private firstMaster(): string {
    return this.pkg.rels('ppt/presentation.xml').find((r) => r.type.endsWith('/slideMaster'))!.target;
  }

  private newTagPart(): string {
    const part = this.pkg.freeName('ppt/tags/tag#.xml');
    this.pkg.write(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:tagLst xmlns:p="${NS.p}"/>`);
    this.pkg.setContentType(part, TAGS_CT);
    return part;
  }

  private tagPart(source: string, relId: string): string {
    const rel = this.pkg.rels(source).find((r) => r.id === relId);
    if (!rel) throw new Error(`Broken tag relationship ${relId} in ${source}`);
    return rel.target;
  }

  private readTag(source: string, owner: Element, name: string): string | undefined {
    const relId = tagRelId(owner);
    if (!relId) return undefined;
    const rel = this.pkg.rels(source).find((r) => r.id === relId);
    if (!rel || !this.pkg.has(rel.target)) return undefined;
    const tag = els(this.pkg.xml(rel.target), NS.p, 'tag').find((t) => t.getAttribute('name')?.toUpperCase() === name);
    return tag?.getAttribute('val') ?? undefined;
  }

  private writeTag(part: string, name: string, value: string): void {
    const doc = this.pkg.has(part) ? this.pkg.xml(part) : parseXml(`<p:tagLst xmlns:p="${NS.p}"/>`);
    let tag = els(doc, NS.p, 'tag').find((t) => t.getAttribute('name')?.toUpperCase() === name);
    if (!tag) {
      tag = doc.createElementNS(NS.p, 'p:tag');
      tag.setAttribute('name', name);
      doc.documentElement.appendChild(tag);
    }
    tag.setAttribute('val', value);
    this.pkg.write(part, doc);
  }
}

/** Group shapes that carry tags (candidates for DATUM charts). */
function chartGroups(doc: Document): Element[] {
  return els(doc, NS.p, 'grpSp').filter((g) => tagRelId(g));
}

/** Relationship id of the tags attached to a shape (or the presentation). */
function tagRelId(owner: Element): string | undefined {
  const nv = owner.localName === 'presentation' ? owner : children(owner, NS.p, 'nvGrpSpPr')[0];
  if (!nv) return undefined;
  const nvPr = owner.localName === 'presentation' ? owner : children(nv, NS.p, 'nvPr')[0];
  const lst = nvPr && children(nvPr, NS.p, 'custDataLst')[0];
  const tags = lst && children(lst, NS.p, 'tags')[0];
  return tags?.getAttributeNS(NS.r, 'id') ?? undefined;
}

function maxShapeId(doc: Document): number {
  return Math.max(1, ...els(doc, NS.p, 'cNvPr').map((c) => Number(c.getAttribute('id')) || 0));
}

/**
 * Maps the chart's stored layout frame through the group's transform, so a
 * chart the user moved or resized in PowerPoint reports its new frame.
 */
function currentFrame(group: Element, stored: Frame | undefined): Frame | undefined {
  const xfrm = els(group, NS.a, 'xfrm')[0];
  const get = (local: string) => children(xfrm, NS.a, local)[0];
  const [off, ext, chOff, chExt] = ['off', 'ext', 'chOff', 'chExt'].map(get);
  if (!stored || !off || !ext || !chOff || !chExt) return stored;
  const n = (el: Element, a: string) => Number(el.getAttribute(a)) / EMU;
  const sx = n(ext, 'cx') / (n(chExt, 'cx') || 1);
  const sy = n(ext, 'cy') / (n(chExt, 'cy') || 1);
  return {
    x: round(n(off, 'x') + (stored.x - n(chOff, 'x')) * sx),
    y: round(n(off, 'y') + (stored.y - n(chOff, 'y')) * sy),
    w: round(stored.w * sx),
    h: round(stored.h * sy),
  };
}

function round(v: number): number {
  return Math.round(v * 10) / 10;
}
