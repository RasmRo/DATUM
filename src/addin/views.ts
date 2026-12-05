/**
 * Task pane views besides the editor: the start page (new chart, paste from
 * Excel, linked charts), the data links list and the theme page.
 */
import { layout } from '../charts/index.ts';
import type { ChartSpec, DeepPartial, ElementRole, ElementStyle, MarkerShape, Theme } from '../core/types.ts';
import { toSvg } from '../render/svg.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { Desktop } from './desktop.ts';
import { cellsLabel } from './excel.ts';
import { markerChoice } from './format.ts';
import { baseName } from './files.ts';
import { pasteBox, STATE_TEXT, stateDot } from './link.ts';
import type { LiveLinks } from './live.ts';
import { deckCharts, showChart } from './office.ts';
import { PRESETS } from './presets.ts';
import { NUMBER_STYLES } from '../core/locale.ts';
import { ago, button, cap, download, field, group, h, nudge, select, stepper, textInput } from './ui.ts';

/** The pane's pages. */
export type View = 'home' | 'edit' | 'theme' | 'links' | 'place';

/** What the views need from the pane (implemented in app.ts). */
export interface Pane {
  /** Running in PowerPoint (else the browser playground). */
  readonly office: boolean;
  readonly desktop: Desktop | null;
  readonly live: LiveLinks | null;
  /** The presentation's path or URL. */
  readonly doc: string;
  /** Editor page: Data, Format, or the JSON of the chart. */
  tab: 'data' | 'format' | 'json';
  /** Resolved theme. */
  theme(): Theme;
  /** The deck's theme overrides. */
  overrides(): DeepPartial<Theme>;
  company(): DeepPartial<Theme>;
  status(text: string, error?: boolean): void;
  show(view: View): void;
  /** Starts a chart: inserts it on the slide at once (playground: opens it). */
  insert(spec: ChartSpec): Promise<void>;
  /** Opens a chart in the editor, or the start page for null. */
  open(spec: ChartSpec | null): void;
  /** The chart in the editor. */
  spec(): ChartSpec;
  /** Takes an edit: redraws the chart on the slide shortly (when it can be drawn in place). */
  change(spec: ChartSpec): void;
  /** Whether the editor needs a button to apply its changes (playground, area charts). */
  needsButton(): string | null;
  /** Applies the editor's changes now. */
  commit(): Promise<void>;
  /** Takes back the editor's last change to the open chart (or brings it back again). */
  undo(): void;
  redo(): void;
  canUndo(): boolean;
  canRedo(): boolean;
  /** Updates linked charts with the newest data from Excel: all of them, or the ones given. */
  updateAll(ids?: string[]): Promise<void>;
  applyTheme(theme: DeepPartial<Theme>): Promise<void>;
  /** Makes a theme the one new presentations start with (on this computer). */
  saveMyTheme(theme: DeepPartial<Theme>): void;
  /** PowerPoint: the presentation's own colours and fonts (its Office theme); null in the browser. */
  officeTheme: (() => Promise<DeepPartial<Theme>>) | null;
  /** PowerPoint: the heading and body fonts of the presentation's design; null in the browser. */
  officeFonts: (() => Promise<{ heading?: string; body?: string }>) | null;
  /** Makes an element's look the default: every chart in this presentation, and new presentations. */
  makeDefault(role: ElementRole, style: ElementStyle): Promise<void>;
  /** Saves the open chart's design as the default for new charts of its kind. */
  saveDesign(): Promise<void>;
  /** Registers what redraws link status in the current view. */
  setLinkView(fn: (() => void) | null): void;
  /** A chart sent from Excel, waiting for the user to say where it goes. */
  placing(): ChartSpec | null;
  /** Puts the waiting chart on the current slide (in place of the selected empty shape, if any). */
  placeHere(): Promise<void>;
  /** Drops the waiting chart. */
  cancelPlace(): void;
}

/**
 * Page for a chart sent from Excel: the user clicks where it should go (an
 * empty placeholder, or a box they draw), and it goes there at that size.
 *
 * Args:
 *   p: The pane.
 *   note: Why the current selection can't take the chart, if it can't.
 */
export function placeView(p: Pane, note = ''): HTMLElement {
  const spec = p.placing()!;
  const preview = h('div', { class: 'preview', 'aria-label': 'Chart preview' });
  preview.innerHTML = toSvg(layout(spec, p.theme()));
  return h(
    'section',
    { class: 'place' },
    h('h2', {}, 'Where should the chart go?'),
    preview,
    h(
      'ol',
      { class: 'steps' },
      h('li', {}, 'Go to the slide.'),
      h('li', {}, 'Click an empty placeholder, or draw a box with Insert › Shapes, where the chart should be. It takes that place and size.'),
    ),
    note ? h('p', { class: 'hint warn' }, note) : '',
    h('div', { class: 'footer' }, button('Cancel', () => p.cancelPlace(), 'ghost'), button('Place on this slide', () => void p.placeHere(), 'primary dirty')),
  );
}

/** The user guide. */
export const HELP = 'https://github.com/aqentra-ai/DATUM/blob/main/docs/user-guide.md';

/** The help link. */
export function helpLink(): HTMLElement {
  return h('a', { href: HELP, target: '_blank', rel: 'noopener' }, 'Help');
}

/** A chart's name for lists: its title, else its type. */
export function chartLabel(spec: ChartSpec): string {
  if (spec.title) return spec.title;
  const type = spec.type === 'bar' ? (spec.orientation === 'horizontal' ? 'Bar' : 'Column') : cap(spec.type);
  return `${type} chart`;
}

/** Start page: new chart, paste from Excel, linked charts. */
export function homeView(p: Pane): HTMLElement {
  const tiles = PRESETS.map((preset) => {
    const b = h('button', { class: 'tile', type: 'button', title: `New ${preset.label.toLowerCase()} chart` });
    b.innerHTML = preset.icon;
    b.append(h('span', {}, preset.label));
    b.addEventListener('click', () => void p.insert(structuredClone(preset.spec)));
    return b;
  });
  const linked = h('div', { class: 'linked-list' });
  linkList(p, linked, true);
  return h(
    'section',
    {},
    h('h2', {}, 'New chart'),
    h('div', { class: 'tiles' }, ...tiles),
    pasteBox((spec) => void p.insert(spec), p.status),
    linked,
    h(
      'p',
      { class: 'hint' },
      p.office ? 'Select a chart on the slide to edit it. ' : 'Playground: not connected to PowerPoint. ',
      helpLink(),
    ),
  );
}

/** The data links page: every chart linked to Excel, to pick some (or all) for updating. */
export function linksView(p: Pane): HTMLElement {
  const list = h('div', { class: 'linked-list manager' });
  linkList(p, list, false);
  return h(
    'section',
    {},
    h('div', { class: 'row between' }, h('h2', {}, 'Data links'), button('Close', () => p.show(p.spec() ? 'edit' : 'home'), 'ghost')),
    h('p', { class: 'hint' }, 'The charts in this presentation that are linked to Excel: on which slide, to which workbook and cells. Tick charts to update them with the newest data.'),
    list,
  );
}

/** One linked chart in a list. */
interface LinkRow {
  id: string;
  slide: number;
  spec: ChartSpec;
  /** What the link is doing (live, new data, file missing, ...). */
  what: string;
  dot?: HTMLElement;
  /** Its new data waits for Update (live links). */
  pending?: boolean;
  /** The cells, e.g. `Data!A1:D4`. */
  cells: string;
}

/** The charts picked in the data links page (kept while its status redraws). */
const picked = new Set<string>();

/**
 * Fills a list of the deck's linked charts. With DATUM Desktop it shows live
 * status and redraws when that changes.
 *
 * Args:
 *   p: The pane.
 *   root: Container.
 *   compact: Start page: nothing when there are no links, no checkboxes.
 */
function linkList(p: Pane, root: HTMLElement, compact: boolean): void {
  if (p.live) {
    const live = p.live;
    const draw = () =>
      drawRows(
        p,
        root,
        compact,
        live.charts.map((c) => ({
          id: c.spec.id!,
          slide: c.slide,
          spec: c.spec,
          what: c.pending ? 'new data' : (c.error ?? STATE_TEXT[c.state]),
          dot: stateDot(c),
          pending: Boolean(c.pending),
          cells: cellsLabel(c.spec.data!) || c.address || '',
        })),
      );
    p.setLinkView(draw);
    draw();
  } else if (p.office) {
    void deckCharts()
      .catch(() => [])
      .then((charts) =>
        drawRows(
          p,
          root,
          compact,
          charts
            .filter((c) => c.spec.data)
            .map(({ slide, spec }) => ({ id: spec.id!, slide, spec, what: ago(spec.data!.updated), cells: cellsLabel(spec.data!) })),
        ),
      );
  } else if (!compact) root.replaceChildren(h('p', { class: 'hint' }, 'Open DATUM in PowerPoint to see the linked charts.'));
}

/** Draws linked charts: with checkboxes and "Update selected" in the data links page. */
function drawRows(p: Pane, root: HTMLElement, compact: boolean, rows: LinkRow[]): void {
  if (!rows.length) return void root.replaceChildren(...(compact ? [] : [h('p', { class: 'hint' }, 'No charts in this presentation are linked to Excel.')]));
  for (const id of [...picked]) if (!rows.some((r) => r.id === id)) picked.delete(id);
  const pending = rows.filter((r) => r.pending).length;
  const all = button(compact && pending ? `Update ${pending}` : 'Update all', () => void p.updateAll(), 'secondary', 'Update every linked chart with the newest data from Excel');
  if (compact) all.hidden = Boolean(p.live) && !pending;
  const chosen = button(`Update selected (${picked.size})`, () => void p.updateAll([...picked]), 'primary dirty', 'Update the ticked charts with the newest data from Excel');
  chosen.disabled = !picked.size;
  const items = rows.map((r) => {
    const d = r.spec.data!;
    const name = h('span', { class: 'name' }, chartLabel(r.spec));
    const head = h('div', { class: 'row' }, ...(r.dot ? [r.dot] : []), name);
    let box: HTMLInputElement | null = null;
    if (!compact) {
      box = h('input', { type: 'checkbox', 'aria-label': `Select ${chartLabel(r.spec)}` }) as HTMLInputElement;
      box.checked = picked.has(r.id);
      box.addEventListener('change', () => {
        if (box!.checked) picked.add(r.id);
        else picked.delete(r.id);
        chosen.textContent = `Update selected (${picked.size})`;
        chosen.disabled = !picked.size;
      });
      head.prepend(box);
    }
    const update = button('Update', () => void p.updateAll([r.id]), 'ghost', 'Update this chart with the newest data from Excel');
    update.hidden = compact && !r.pending;
    const item = h(
      'div',
      { class: 'linked-item live' },
      h('div', { class: 'row between' }, head, update),
      h('span', { class: 'muted', title: d.source }, [`slide ${r.slide}`, baseName(d.source), r.cells, r.what].filter(Boolean).join(' · ')),
      ...(compact ? [] : [h('span', { class: 'muted path', title: d.source }, folderOf(d.source))]),
    );
    item.addEventListener('click', (e) => {
      if (!(e.target as Element).closest('button, input')) void showChart(r.id);
    });
    return item;
  });
  const every = h('input', { type: 'checkbox', 'aria-label': 'Select all' }) as HTMLInputElement;
  every.checked = picked.size === rows.length;
  every.addEventListener('change', () => {
    for (const r of rows) every.checked ? picked.add(r.id) : picked.delete(r.id);
    drawRows(p, root, compact, rows);
  });
  const title = h('h3', {}, `Linked to Excel (${rows.length})`);
  const manage = button('Manage…', () => p.show('links'), 'ghost', 'Data links: pick charts to update');
  root.replaceChildren(
    h('div', { class: 'row between' }, compact ? title : h('label', { class: 'row' }, every, title), h('div', { class: 'row' }, ...(compact ? [manage] : []), all)),
    ...items,
    ...(compact ? [] : [h('div', { class: 'row end manager-foot' }, chosen)]),
  );
}

/** The folder of a workbook path or URL, for showing where it is. */
function folderOf(source: string): string {
  const cut = Math.max(source.lastIndexOf('/'), source.lastIndexOf('\\'));
  return cut > 0 ? source.slice(0, cut) : '';
}

/** The theme being changed on the Theme page until it is applied; null while nothing is changed. */
let draft: DeepPartial<Theme> | null = null;
/** The presentation's theme the draft started from: a draft of an older one is dropped. */
let draftBase = '';

/** Fonts to pick from without DATUM Desktop; any font on the computer can be typed in. */
const FONTS = ['Aptos', 'Aptos Narrow', 'Calibri', 'Arial', 'Arial Narrow', 'Segoe UI', 'Helvetica', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Georgia', 'Times New Roman', 'Roboto', 'Open Sans', 'Lato', 'Inter', 'Source Sans Pro', 'Plus Jakarta Sans', 'Sora'];

/** Most colours a palette can have. */
const MAX_PALETTE = 12;

/** The theme's named colours on the Theme page: key, name and what it colours. */
const NAMED_COLOURS: Array<[keyof Theme['colors'], string, string]> = [
  ['positive', 'Increase', 'Waterfall: bars that add'],
  ['negative', 'Decrease', 'Waterfall: bars that subtract'],
  ['total', 'Total', 'Waterfall: totals'],
  ['axis', 'Axis', 'Axis and baseline'],
  ['grid', 'Gridlines', 'Gridlines'],
  ['muted', 'Muted', 'Subtitle, note, axis numbers and value lines'],
  ['background', 'Background', 'The slide behind the chart: axis breaks and annotation labels'],
];

/** The font list of the Theme page, read once per presentation. */
let fontList: { doc: string; list: Promise<Array<[string, string]>> } | null = null;

/**
 * Fonts for the Theme page, as PowerPoint lists them: the presentation's
 * heading and body fonts first, then Office's cloud fonts (Aptos, ...), then
 * the fonts installed on the computer.
 *
 * Returns:
 *   Font names, each with what it is (empty for installed fonts).
 */
function fontChoices(p: Pane): Promise<Array<[string, string]>> {
  if (fontList?.doc !== p.doc) fontList = { doc: p.doc, list: readFonts(p) };
  return fontList.list;
}

async function readFonts(p: Pane): Promise<Array<[string, string]>> {
  const out = new Map<string, string>();
  const design: { heading?: string; body?: string } = (await p.officeFonts?.().catch(() => ({}))) ?? {};
  if (design.heading) out.set(design.heading, design.heading === design.body ? 'Headings and body of this presentation' : 'Headings of this presentation');
  if (design.body && !out.has(design.body)) out.set(design.body, 'Body of this presentation');
  const local = await p.desktop?.fonts().catch(() => null);
  for (const f of local?.office ?? []) if (!out.has(f)) out.set(f, 'Office font');
  const installed = local?.installed.length ? local.installed : FONTS;
  for (const f of installed) if (!out.has(f)) out.set(f, '');
  return [...out];
}

/**
 * A colour well: a swatch that opens the colour picker.
 *
 * Args:
 *   value: The colour, `#RRGGBB`.
 *   label: Accessible name and tooltip.
 *   onInput: Receives the colour while it is picked.
 */
function colourWell(value: string, label: string, onInput: (hex: string) => void): HTMLElement {
  const input = h('input', { type: 'color', value: value.toLowerCase(), 'aria-label': label, title: `${label}: ${value.toUpperCase()}` }) as HTMLInputElement;
  input.addEventListener('input', () => {
    input.title = `${label}: ${input.value.toUpperCase()}`;
    onInput(input.value.toUpperCase());
  });
  return h('span', { class: 'well' }, input);
}

/** Takes the presentation's own colours and fonts (its Office theme) into the theme being changed. */
async function usePresentation(p: Pane, edit: (t: DeepPartial<Theme>) => void): Promise<void> {
  try {
    const office = await p.officeTheme!();
    if (!office.palette && !office.font) return p.status("This presentation's design has no colours to take.", true);
    edit(office);
    p.status(`Took the colours${office.font?.family ? ` and ${office.font.family}` : ''} of this presentation. Apply to use them.`);
  } catch (e) {
    p.status(`Couldn't read the presentation's design: ${(e as Error).message}`, true);
  }
}

/**
 * Saves a theme as a JSON file: next to the presentation (or in
 * Documents\DATUM) with DATUM Desktop, else as a download.
 */
async function saveThemeFile(p: Pane, theme: DeepPartial<Theme>): Promise<void> {
  const name = `${(theme.name ?? 'DATUM theme').replace(/[<>:"/\\|?*]/g, '').trim() || 'DATUM theme'}.json`;
  const bytes = new TextEncoder().encode(`${JSON.stringify(theme, null, 2)}\n`);
  try {
    if (p.desktop) return p.status(`Theme saved as ${await p.desktop.exportBook(p.doc, name, bytes, false)}.`);
    download(bytes, name, 'application/json');
    p.status('Theme file downloaded.');
  } catch (e) {
    p.status(`Couldn't save the theme file: ${(e as Error).message}`, true);
  }
}

/**
 * Theme page: the presentation's colours, font, number format and shapes,
 * changed in a preview and applied to every chart at once; theme files and
 * the theme new presentations start with.
 */
export function themeView(p: Pane): HTMLElement {
  const own = p.overrides();
  if (JSON.stringify(own) !== draftBase) draft = null;
  draftBase = JSON.stringify(own);
  const work = (draft ??= structuredClone(own));
  const resolved = () => mergeTheme(DEFAULT_THEME, work);
  const t = resolved();
  const changed = () => JSON.stringify(work) !== JSON.stringify(own);
  const preview = h('div', { class: 'preview' });
  const apply = button('Apply to presentation', () => {
    draft = null;
    void p.applyTheme(work);
  }, 'primary', 'Store the theme in this presentation and redraw all its DATUM charts');
  const discard = button('Discard', () => {
    draft = null;
    p.show('theme');
  }, 'ghost', 'Go back to the theme the presentation has');
  /** Redraws the preview and the Apply button after a change. */
  const refresh = () => {
    preview.innerHTML = toSvg(layout(PRESETS[0].spec, resolved()));
    const dirty = changed();
    apply.classList.toggle('dirty', dirty);
    apply.disabled = !dirty;
    discard.hidden = !dirty;
  };
  /** A change that needs the page drawn again (colours added or removed, a theme loaded). */
  const rebuild = () => p.show('theme');
  /** Puts a whole theme (a file, the company's) in place of the one being changed. */
  const replace = (next: DeepPartial<Theme>) => {
    draft = structuredClone(next);
    rebuild();
  };
  /** Takes some settings into the theme being changed. */
  const take = (part: DeepPartial<Theme>) => {
    draft = { ...work, ...part, ...(part.font && { font: { ...work.font, ...part.font } }) };
    rebuild();
  };

  // Colours: the palette in order (accent1, accent2, ...), then the named ones.
  const palette = [...t.palette];
  const setPalette = () => {
    work.palette = [...palette];
    refresh();
  };
  const wells = palette.map((c, i) =>
    colourWell(c, `Colour ${i + 1} (accent${i + 1})`, (hex) => {
      palette[i] = hex;
      setPalette();
    }),
  );
  const fewer = button('−', () => {
    work.palette = palette.slice(0, -1);
    rebuild();
  }, 'ghost icon', 'Remove the last colour');
  fewer.disabled = palette.length <= 1;
  const more = button('+', () => {
    // A new colour starts as a lighter copy of the one it repeats.
    work.palette = [...palette, mix(palette[palette.length % Math.min(palette.length, 6)], 0.45)];
    rebuild();
  }, 'ghost icon', 'Add a colour');
  more.disabled = palette.length >= MAX_PALETTE;
  const named = NAMED_COLOURS.map(([key, label, what]) =>
    h(
      'label',
      { class: 'named', title: what },
      colourWell(t.colors[key], label, (hex) => {
        work.colors = { ...work.colors, [key]: hex };
        refresh();
      }),
      h('span', {}, label),
    ),
  );

  // Text: font, size and colour.
  const fonts = h('datalist', { id: 'theme-fonts' }, ...FONTS.map((f) => h('option', { value: f })));
  const known = new Set(FONTS);
  void fontChoices(p).then((list) => {
    known.clear();
    list.forEach(([f]) => known.add(f));
    fonts.replaceChildren(...list.map(([value, label]) => h('option', { value, ...(label && { label }) })));
  });
  const family = h('input', { class: 'wide', list: 'theme-fonts', value: t.font.family, 'aria-label': 'Font', placeholder: 'Font' }) as HTMLInputElement;
  const setFamily = () => {
    const f = family.value.trim();
    if (!f || f === resolved().font.family) return;
    work.font = { ...work.font, family: f };
    refresh();
  };
  // The list shows every font while the box is empty: it empties on focus and gets its font back if nothing was picked.
  family.addEventListener('focus', () => {
    family.placeholder = family.value;
    family.value = '';
  });
  family.addEventListener('blur', () => {
    if (!family.value.trim()) family.value = family.placeholder;
    family.placeholder = 'Font';
  });
  // A font picked from the list applies at once; a typed one when the box is left.
  family.addEventListener('input', () => known.has(family.value) && setFamily());
  family.addEventListener('change', setFamily);
  const size = (v: number): HTMLElement =>
    nudge(v, 0.5, 6, 28, ' pt', (n) => {
      work.font = { ...work.font, size: n };
      sizeBox.replaceChildren(size(n));
      refresh();
    }, 'Font size');
  const sizeBox = h('span', {}, size(t.font.size));
  const textColour = colourWell(t.font.color, 'Text colour', (hex) => {
    work.font = { ...work.font, color: hex };
    refresh();
  });

  // Numbers: separators and decimals.
  const current = NUMBER_STYLES.find((n) => n.decimal === t.number.decimal && n.thousands === t.number.thousands)?.key ?? 'other';
  const styles: Array<[string, string]> = NUMBER_STYLES.map((n) => [n.key, n.example]);
  if (current === 'other') styles.push(['other', `1${t.number.thousands}234${t.number.decimal}5`]);
  const numbers = select(styles, current, (key) => {
    const n = NUMBER_STYLES.find((x) => x.key === key);
    if (n) work.number = { ...work.number, decimal: n.decimal, thousands: n.thousands };
    refresh();
  }, 'Number format');
  const decimals = (v: number): HTMLElement =>
    stepper(v, (n) => {
      work.number = { ...work.number, decimals: n };
      decimalsBox.replaceChildren(decimals(n));
      refresh();
    });
  const decimalsBox = h('span', {}, decimals(t.number.decimals));

  // Shapes: the chart settings worth changing by hand.
  const shape = (key: 'gap' | 'lineWidth' | 'marker' | 'axisWidth', label: string, step: number, min: number, max: number, unit: string, scale = 1) => {
    const box = h('span', {});
    const draw = (v: number): HTMLElement =>
      nudge(Math.round(v * scale * 100) / 100, step, min, max, unit, (n) => {
        work.chart = { ...work.chart, [key]: n / scale };
        box.replaceChildren(draw(n / scale));
        refresh();
      }, label);
    box.append(draw(t.chart[key]));
    return field(label, box);
  };

  // Markers on lines: shape (or none) and size.
  const markerSize = h('span', {});
  const sizeNudge = (v: number): HTMLElement =>
    nudge(v, 1, 2, 16, ' pt', (n) => {
      work.chart = { ...work.chart, marker: n };
      markerSize.replaceChildren(sizeNudge(n));
      refresh();
    }, 'Marker size');
  markerSize.append(sizeNudge(t.chart.marker || DEFAULT_THEME.chart.marker));
  const markersBox = h('span', {});
  const shapes = (m: MarkerShape): HTMLElement =>
    markerChoice(m, (next) => {
      work.chart = { ...work.chart, markerShape: next };
      // A theme that hid markers by their size (0) gets them back at the usual size.
      if (next !== 'none' && !(resolved().chart.marker > 0)) work.chart.marker = DEFAULT_THEME.chart.marker;
      markersBox.replaceChildren(shapes(next));
      markerSize.hidden = next === 'none';
      refresh();
    });
  const shapeNow: MarkerShape = t.chart.marker > 0 ? (t.chart.markerShape ?? 'circle') : 'none';
  markersBox.append(shapes(shapeNow));
  markerSize.hidden = shapeNow === 'none';
  const markers = markersBox;

  const file = h('input', { type: 'file', accept: '.json,application/json', hidden: '' }) as HTMLInputElement;
  file.addEventListener('change', async () => {
    const f = file.files?.[0];
    if (!f) return;
    try {
      const loaded = JSON.parse(await f.text()) as DeepPartial<Theme>;
      if (!loaded || typeof loaded !== 'object' || Array.isArray(loaded)) throw new Error('not a theme');
      replace(loaded);
      p.status(`Loaded ${loaded.name ?? f.name}. Apply to use it in this presentation.`);
    } catch (e) {
      p.status(`Invalid theme file: ${(e as Error).message}`, true);
    }
  });
  const name = textInput('Theme name', t.name, (v) => {
    work.name = v.trim() || t.name;
    refresh();
  }, 'wide');

  refresh();
  return h(
    'section',
    { class: 'theme-page' },
    h('div', { class: 'row between' }, h('h2', {}, 'Theme'), button('Close', () => p.show(p.spec() ? 'edit' : 'home'), 'ghost')),
    name,
    preview,
    group(
      'Colours',
      true,
      field('Series', h('div', { class: 'row wrap palette' }, ...wells, h('span', { class: 'row tight' }, fewer, more))),
      field('Named colours', h('div', { class: 'named-colours' }, ...named)),
    ),
    group('Text', true, field('Font', family, fonts), h('div', { class: 'row wrap fields' }, field('Size', sizeBox), field('Colour', textColour))),
    group('Numbers', true, h('div', { class: 'row wrap fields' }, field('Format', numbers), field('Decimals', decimalsBox))),
    group(
      'Shapes',
      false,
      h(
        'div',
        { class: 'row wrap fields' },
        shape('gap', 'Gap between bars', 5, 0, 90, ' %', 100),
        shape('lineWidth', 'Line width', 0.25, 0.25, 8, ' pt'),
        shape('axisWidth', 'Axis lines', 0.25, 0.25, 4, ' pt'),
      ),
      field('Markers on lines', h('div', { class: 'row wrap' }, markers, markerSize)),
    ),
    group(
      'Load and save',
      true,
      h(
        'div',
        { class: 'row wrap' },
        ...(p.officeTheme ? [button('Use presentation colours', () => void usePresentation(p, take), 'secondary', "Take the colours (accents 1 to 6) and the body font of this presentation's design")] : []),
        button('Load theme file…', () => file.click(), 'secondary'),
        button('Save theme file', () => void saveThemeFile(p, work), 'secondary', 'Save this theme as a file to share or load into other presentations'),
        button('Use for new presentations', () => {
          p.saveMyTheme(work);
          p.status('New presentations will start with this theme (on this computer).');
        }, 'secondary', 'New presentations start with this theme instead of the company theme'),
        button('Company default', () => {
          replace(p.company());
          p.status('Company theme loaded. Apply to use it in this presentation.');
        }, 'secondary', 'Start again from the company theme'),
        file,
      ),
    ),
    h('p', { class: 'hint' }, 'Changes show in the preview first. Apply to presentation stores the theme in this presentation and redraws every DATUM chart in it.'),
    h('div', { class: 'footer' }, apply, discard),
  );
}

/**
 * A colour mixed with white.
 *
 * Args:
 *   hex: `#RRGGBB`.
 *   amount: How much white, 0 to 1.
 */
function mix(hex: string, amount: number): string {
  const n = parseInt(hex.slice(1), 16);
  const c = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((v) => Math.round(v + (255 - v) * amount));
  return `#${c.map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}
