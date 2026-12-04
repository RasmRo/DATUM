/**
 * File-based operations shared by the CLI and the MCP server.
 *
 * Every function takes file paths, so agents can work on decks on disk
 * without PowerPoint running.
 */
import { existsSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { dirname, relative, resolve, sep } from 'node:path';
import { layout } from '../charts/index.ts';
import { applyDesign, polish } from '../core/design.ts';
import { normalizeSpec, summarize } from '../core/spec.ts';
import type { ChartSpec, ChartType, DataLink, DeepPartial, Theme } from '../core/types.ts';
import { applyLink, rangeName, readTable } from '../data/source.ts';
import { specToTable, tableToData, toDelimited } from '../data/table.ts';
import { tableRange, writeXlsx } from '../data/xlsx.ts';
import { resolveSource } from '../desktop/paths.ts';
import { type ChartRef, Deck } from '../pptx/deck.ts';
import { toSvg } from '../render/svg.ts';

/** A whole deck as one editable JSON document (`datum export` / `datum apply`). */
export interface DeckDoc {
  theme: DeepPartial<Theme>;
  charts: Array<{ slide: number; spec: ChartSpec }>;
}

/** Reads and parses a JSON file. */
export function readJson<T>(path: string): T {
  try {
    return JSON.parse(readFileSync(path, 'utf8')) as T;
  } catch (e) {
    throw new Error(`Cannot read JSON from ${path}: ${(e as Error).message}`);
  }
}

/** Opens a deck from disk. */
export function openDeck(path: string): Deck {
  if (!existsSync(path)) throw new Error(`Deck not found: ${path} (create one with: datum new ${path})`);
  return new Deck(readFileSync(path));
}

/**
 * Saves a deck atomically (write to a temp file, then rename).
 *
 * Raises:
 *   Error: With a hint when the file is locked, e.g. open in PowerPoint.
 */
export function saveDeck(path: string, deck: Deck): void {
  const tmp = `${path}.datum-tmp`;
  try {
    writeFileSync(tmp, deck.save());
    renameSync(tmp, path);
  } catch (e) {
    const code = (e as NodeJS.ErrnoException).code;
    if (code === 'EBUSY' || code === 'EPERM') throw new Error(`${path} is locked. Close it in PowerPoint and try again.`);
    throw e;
  }
}

/** Creates a new empty deck, optionally with a theme file. */
export function newDeck(path: string, themePath?: string): void {
  if (existsSync(path)) throw new Error(`${path} already exists`);
  saveDeck(path, Deck.create(themePath ? readJson(themePath) : {}));
}

/** Lists charts with a short summary each. */
export function listCharts(path: string): Array<{ id: string; slide: number; type: ChartType; summary: string }> {
  return openDeck(path)
    .charts()
    .map(({ id, slide, spec }) => ({ id, slide, type: spec.type, summary: summarize(spec) }));
}

/** Returns one chart's spec. */
export function getChart(path: string, id: string): ChartRef {
  const ref = openDeck(path).chart(id);
  if (!ref) throw new Error(`No chart with id "${id}" in ${path}`);
  return ref;
}

/**
 * Inserts or updates a chart.
 *
 * Args:
 *   path: Deck path; created if missing.
 *   spec: Chart spec; an existing `id` updates that chart in place.
 *   opts: `slide` for the target slide of a new chart, `title` for a new
 *     slide, `polish` to choose good looks for what a new chart leaves open
 *     (agents' charts). A new chart starts with the deck's saved design.
 *
 * Returns:
 *   The stored chart reference.
 */
export function setChart(path: string, spec: ChartSpec, opts: { slide?: number; title?: string; polish?: boolean } = {}): ChartRef {
  const deck = existsSync(path) ? openDeck(path) : Deck.create();
  let slide = opts.slide;
  const exists = spec.id && deck.chart(spec.id);
  if (!slide && !exists) slide = deck.addSlide(opts.title);
  // A new chart starts with the deck's saved design for its kind.
  if (!exists) spec = applyDesign(spec, deck.theme);
  if (!exists && opts.polish) spec = polish(spec);
  const linked = spec.data ? applyLink(spec, readLinked(path, spec.data.source)) : spec;
  const ref = deck.upsertChart(linked, slide);
  saveDeck(path, deck);
  return ref;
}

/** Removes a chart; throws if it does not exist. */
export function removeChart(path: string, id: string): void {
  const deck = openDeck(path);
  if (!deck.removeChart(id)) throw new Error(`No chart with id "${id}" in ${path}`);
  saveDeck(path, deck);
}

/** Exports the deck theme and all chart specs as one JSON document. */
export function exportDeck(path: string): DeckDoc {
  const deck = openDeck(path);
  return { theme: deck.themeOverrides, charts: deck.charts().map(({ slide, spec }) => ({ slide, spec })) };
}

/**
 * Applies a JSON document: sets the theme and upserts every chart in it.
 * Charts that are not in the document are left untouched.
 *
 * Returns:
 *   Number of charts written.
 */
export function applyDoc(path: string, doc: DeckDoc): number {
  const deck = existsSync(path) ? openDeck(path) : Deck.create();
  if (doc.theme) deck.setTheme(doc.theme, false);
  for (const { slide, spec } of doc.charts ?? []) {
    while (deck.slidePaths().length < slide) deck.addSlide();
    deck.upsertChart(spec, slide);
  }
  deck.renderAll();
  saveDeck(path, deck);
  return doc.charts?.length ?? 0;
}

/**
 * Re-reads linked data sources (paths relative to the deck) and re-renders.
 *
 * Returns:
 *   Per linked chart: its id and either `ok` or an error message.
 */
export function refresh(path: string): Array<{ id: string; status: string }> {
  const deck = openDeck(path);
  const results = deck
    .charts()
    .filter((c) => c.spec.data)
    .map(({ id, spec }) => {
      try {
        deck.upsertChart(applyLink(spec, readLinked(path, (spec.data as DataLink).source)));
        return { id, status: 'ok' };
      } catch (e) {
        return { id, status: (e as Error).message };
      }
    });
  saveDeck(path, deck);
  return results;
}

/**
 * Reads a chart's linked file: relative to the deck, by absolute path, or via
 * the local OneDrive/SharePoint folder for workbook URLs.
 */
function readLinked(deckPath: string, source: string): Uint8Array {
  const file = resolveSource(source, resolve(deckPath));
  if (!file) throw new Error(`Linked file not found: ${source}`);
  return readFileSync(file);
}

/** Stores a theme in the deck and re-renders all charts. */
export function setTheme(path: string, theme: DeepPartial<Theme>): number {
  const deck = openDeck(path);
  deck.setTheme(theme);
  saveDeck(path, deck);
  return deck.charts().length;
}

/**
 * Renders a chart to SVG.
 *
 * Args:
 *   source: A .pptx deck (with `id`) or a spec .json file.
 *   id: Chart id when `source` is a deck.
 *
 * Returns:
 *   SVG markup.
 */
export function preview(source: string, id?: string): string {
  if (/\.pptx$/i.test(source)) {
    const deck = openDeck(source);
    const ref = id ? deck.chart(id) : deck.charts()[0];
    if (!ref) throw new Error(id ? `No chart with id "${id}"` : 'Deck has no charts');
    return toSvg(layout(ref.spec, deck.theme), '#FFFFFF');
  }
  return toSvg(layout(readJson<ChartSpec>(source)), '#FFFFFF');
}

/**
 * Builds a chart spec from a data file.
 *
 * Args:
 *   file: .xlsx, .csv or .tsv path.
 *   type: Chart type.
 *   opts: `name` (named range) or `sheet`/`range` for Excel, `transpose`, and `link` to keep a data
 *     link (relative to `deckDir`) for later `datum refresh`.
 *
 * Returns:
 *   A validated spec.
 */
export function importData(
  file: string,
  type: ChartType,
  opts: { sheet?: string; range?: string; name?: string; transpose?: boolean; link?: boolean; variant?: ChartSpec['variant']; deckDir?: string } = {},
): ChartSpec {
  const table = readTable(readFileSync(file), file, opts);
  const spec: ChartSpec = { type, variant: opts.variant, ...tableToData(table, type, opts.transpose) };
  if (opts.link) {
    const source = relative(resolve(opts.deckDir ?? '.'), resolve(file)).split(sep).join('/');
    spec.data = { source, sheet: opts.sheet, range: opts.range, name: opts.name, transpose: opts.transpose };
  }
  return normalizeSpec(spec);
}

/**
 * Writes a chart's data to an Excel or CSV file, the PowerPoint-to-Excel
 * direction. With `link`, the chart is linked to the file so that edits in
 * Excel come back with `datum refresh`.
 *
 * Args:
 *   path: Deck path.
 *   id: Chart id.
 *   out: Target .xlsx or .csv path.
 *   link: Link the chart to the written file (default).
 *
 * Returns:
 *   The written file and, for Excel, the named range holding the data.
 */
export function exportData(path: string, id: string, out: string, link = true): { file: string; name?: string } {
  const deck = openDeck(path);
  const ref = deck.chart(id);
  if (!ref) throw new Error(`No chart with id "${id}" in ${path}`);
  const { name } = writeData(ref.spec, out);
  if (link) {
    deck.upsertChart({ ...ref.spec, data: linkTo(out, name, path) });
    saveDeck(path, deck);
  }
  return { file: out, name };
}

/**
 * Writes a chart's data to an .xlsx (as the named range `DATUM_<id>`) or .csv file.
 *
 * Returns:
 *   The named range, for Excel.
 */
export function writeData(spec: ChartSpec, out: string): { name?: string } {
  const table = specToTable(spec);
  const excel = /\.xlsx$/i.test(out);
  const name = excel ? rangeName(spec.id!) : undefined;
  if (excel) writeFileSync(out, writeXlsx([{ name: 'Data', rows: table }], { [name!]: { sheet: 'Data', range: tableRange(table) } }));
  else writeFileSync(out, `\ufeff${toDelimited(table, ',')}\r\n`);
  return { name };
}

/**
 * A data link to a written file: relative to the deck when its folder is
 * known, so the two can move together.
 *
 * Args:
 *   out: The data file.
 *   name: Its named range (Excel).
 *   deck: The deck's local path, if known.
 */
export function linkTo(out: string, name: string | undefined, deck?: string | null): DataLink {
  const source = deck ? relative(dirname(resolve(deck)), resolve(out)).split(sep).join('/') : resolve(out);
  return { source, name, updated: new Date().toISOString() };
}

