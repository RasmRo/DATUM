/**
 * DATUM task pane.
 *
 * - In PowerPoint: new charts (also from the DATUM tab), paste from Excel,
 *   an editor whose changes go to the slide as you make them, click menus on
 *   the preview, data links and themes. With DATUM Desktop, linked charts
 *   follow Excel live (see live.ts).
 * - In Excel: turn the selected range into a linked chart for PowerPoint.
 * - In a plain browser: a playground that downloads a .pptx.
 */
import { applyDesign, designKey, designOf, restyle } from '../core/design.ts';
import { numberTheme } from '../core/locale.ts';
import { normalizeSpec } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme, resolveColor } from '../core/theme.ts';
import type { ChartDesign, ChartSpec, DeepPartial, ElementRole, ElementStyle, Theme } from '../core/types.ts';
import { sameBook } from '../data/links.ts';
import type { DesktopEvent } from '../desktop/protocol.ts';
import { Deck } from '../pptx/deck.ts';
import { type AgentEnv, runAgent } from './agent.ts';
import { initAppearance } from './appearance.ts';
import { answerCopilot } from './copilot.ts';
import { connectDesktop } from './desktop.ts';
import { planFor as shapesOf } from './draw.ts';
import { editView, showPart } from './editor.ts';
import * as edits from './edits.ts';
import { excelPane, excelReady } from './excel.ts';
import { choiceOf, choose } from './format.ts';
import { type LinkEnv, loadSources } from './link.ts';
import { LiveLinks } from './live.ts';
import {
  deckCharts,
  deckTheme,
  deleteShape,
  drawsInPlace,
  officeFonts,
  officeTheme,
  officeReady,
  onSelectionChange,
  type PlaceTarget,
  placeTarget,
  rewriteCharts,
  ChartGone,
  saveDeckTheme,
  selectedChart,
  type Selection,
  selection,
  separateCopies,
  settleMoves,
  storedChart,
  writeChart,
} from './office.ts';
import { groupLabel, partOf } from './parts.ts';
import { PRESETS } from './presets.ts';
import { commandsReady, onCommand, paneShown, showPane } from './ribbon.ts';
import { ask, download, h } from './ui.ts';
import { homeView, linksView, type Pane, placeView, themeView, type View } from './views.ts';

const state = {
  spec: null as ChartSpec | null,
  /** The chart as it is on the slide (JSON); empty for a chart not inserted yet. */
  saved: '',
  theme: {} as DeepPartial<Theme>,
  company: {} as DeepPartial<Theme>,
  office: false,
  /** Whether the open presentation already stores a theme. */
  deckHasTheme: false,
  view: 'home' as View,
  linkView: null as (() => void) | null,
  /** A chart sent from Excel, waiting for the user to click where it goes. */
  placing: null as ChartSpec | null,
  /** Why the selected shape can't take it. */
  placeNote: '',
};

const $ = (id: string) => document.getElementById(id)!;
const fullTheme = () => mergeTheme(DEFAULT_THEME, state.theme);
const dirty = () => state.spec !== null && JSON.stringify(state.spec) !== state.saved;

const pane: Pane = {
  office: false,
  desktop: null,
  live: null,
  doc: '',
  tab: 'data',
  theme: fullTheme,
  overrides: () => state.theme,
  company: () => state.company,
  status,
  show,
  insert,
  open: (spec) => edit(spec),
  spec: () => state.spec!,
  change,
  needsButton,
  commit,
  undo: () => step(true),
  redo: () => step(false),
  canUndo: () => Boolean(historyOf()?.undo.length),
  canRedo: () => Boolean(historyOf()?.redo.length),
  updateAll,
  applyTheme,
  officeTheme: null,
  officeFonts: null,
  saveMyTheme,
  makeDefault,
  saveDesign,
  setLinkView: (fn) => (state.linkView = fn),
  placing: () => state.placing,
  placeHere: async () => {
    const target = await placeTarget();
    await place(target?.empty ? target : null);
  },
  cancelPlace: () => {
    state.placing = null;
    status('The chart from Excel was not placed. Send it again to place it.');
    show(state.spec ? 'edit' : 'home');
  },
};
const mutable = pane as { -readonly [K in keyof Pane]: Pane[K] };

/** Boots the pane once Office (or the plain browser) is ready. */
async function init(): Promise<void> {
  if (typeof Office !== 'undefined') await Office.onReady();
  initAppearance(document.getElementById('appearance-btn'));
  state.company = await fetch('theme.json')
    .then((r) => (r.ok ? r.json() : {}))
    .catch(() => ({}));
  if (excelReady()) {
    $('theme-btn').hidden = true;
    document.documentElement.style.setProperty('--theme-accent', resolveColor(mergeTheme(DEFAULT_THEME, state.company), 'accent1'));
    // Previews write numbers the way Excel does here (unless the company theme says otherwise).
    const company = state.company.number?.decimal ? state.company : { ...state.company, number: { ...state.company.number, ...(await excelNumbers()) } };
    await excelPane($('main'), company, status);
    return commandsReady((m) => status(m, true));
  }
  state.office = mutable.office = officeReady();
  const stored = state.office ? await deckTheme() : {};
  state.deckHasTheme = Object.keys(stored).length > 0;
  // A presentation without a theme of its own starts with the company theme
  // and the looks and designs the user made their default.
  const mine = myDefaults();
  const designs = myDesigns();
  const start = { ...state.company, ...myTheme() };
  state.theme = state.deckHasTheme
    ? stored
    : {
        ...start,
        ...(Object.keys(mine).length && { elements: { ...start.elements, ...mine } }),
        ...(Object.keys(designs).length && { defaults: { ...start.defaults, ...designs } }),
      };
  if (state.office) {
    // Microsoft 365 Copilot's DATUM actions run here (where Office offers them).
    answerCopilot(agentEnv);
    mutable.doc = Office.context.document.url ?? '';
    mutable.officeTheme = officeTheme;
    mutable.officeFonts = officeFonts;
    mutable.desktop = await connectDesktop('powerpoint', pane.doc);
    // A new presentation writes numbers and dates like this computer (Windows'
    // region, else Office's language), unless the company theme sets them.
    if (!state.deckHasTheme) state.theme = { ...state.theme, ...computerFormats(state.theme) };
    if (pane.desktop) startLive();
    // Starts the helper that selects a whole series on the slide, so the first click is quick.
    void pane.desktop?.select({ chart: '', names: [] });
    registerCommands();
    let rescan = 0;
    onSelectionChange(() => {
      selectionChanged();
      pane.desktop?.active();
      // Charts may have been pasted, copied or deleted: re-read them when idle.
      clearTimeout(rescan);
      rescan = window.setTimeout(() => void rescanDeck(), 2500);
    });
    await syncSelection();
  } else if (typeof Office !== 'undefined' && Office.context?.host) {
    status('This Office version is too old for DATUM (needs Microsoft 365, 2025 or later).', true);
  }
  $('theme-btn').addEventListener('click', () => show(state.view === 'theme' ? (state.spec ? 'edit' : 'home') : 'theme'));
  document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') void commit();
    // Ctrl+Z / Ctrl+Y in the pane undo the editor's changes (text fields keep their own undo).
    const typing = (e.target as Element | null)?.closest?.('input, textarea, select, [contenteditable]');
    if (!(e.ctrlKey || e.metaKey) || typing || state.view !== 'edit') return;
    const key = e.key.toLowerCase();
    if (key === 'z' || key === 'y') {
      e.preventDefault();
      step(key === 'z' && !e.shiftKey);
    }
  });
  if (state.office) window.setInterval(() => void followSlide(), 1500);
  show(state.view);
  commandsReady((m) => status(m, true));
}

/**
 * The computer's number format and language for a theme that has none: from
 * Windows' regional settings (via DATUM Desktop), else Office's language.
 *
 * Args:
 *   theme: The theme so far; what it sets is kept.
 */
function computerFormats(theme: DeepPartial<Theme>): DeepPartial<Theme> {
  const r = pane.desktop?.region ?? {};
  const language = Office.context.displayLanguage || undefined;
  const out: DeepPartial<Theme> = {};
  if (!theme.number?.decimal) {
    const found = r.decimal ? { decimal: r.decimal, thousands: r.thousands ?? '' } : numberTheme(r.locale ?? language);
    out.number = { ...theme.number, ...found };
  }
  if (!theme.locale) out.locale = r.locale ?? language;
  return out;
}

/** Excel's decimal and thousands separators (ExcelApi 1.11); empty when unknown. */
async function excelNumbers(): Promise<{ decimal?: string; thousands?: string }> {
  if (!Office.context.requirements.isSetSupported('ExcelApi', '1.11')) return {};
  return Excel.run(async (ctx) => {
    const f = ctx.application.cultureInfo.numberFormat;
    f.load('numberDecimalSeparator,numberGroupSeparator');
    await ctx.sync();
    return { decimal: f.numberDecimalSeparator, thousands: /\s/.test(f.numberGroupSeparator) ? ' ' : f.numberGroupSeparator };
  }).catch(() => ({}));
}

async function rescanDeck(): Promise<void> {
  // Copies of a chart (Ctrl+D) get their own id, so editing one leaves the other alone.
  await separateCopies().catch(() => 0);
  await pane.live?.scan();
}

// ---------------------------------------------------------------- selection

let selectionTimer = 0;

/** Selection events come in bursts (clicking into a group fires several): react once they settle. */
/** The chart selected at the last look at the selection ('' for none). */
let lastPicked = '';

function selectionChanged(): void {
  clearTimeout(selectionTimer);
  selectionTimer = window.setTimeout(() => void syncSelection(), 150);
}

/**
 * Follows the selection in PowerPoint: a selected chart opens in the editor;
 * clicking beside it goes back to the overview. Hand edits on the chart (a
 * shape deleted, the legend dragged) are taken in on the way.
 */
async function syncSelection(): Promise<void> {
  if (state.placing) return pickPlace();
  if (writing || writeTimer) return;
  if (dirty() && state.saved) return;
  const sel = await selection(state.saved ? state.spec?.id : undefined, state.theme);
  const { chart, absorbed, part } = sel;
  // Clicking a chart opens the pane (closed, it stays closed until another click on a chart).
  const picked = chart?.id ?? '';
  if (picked && picked !== lastPicked && !paneShown()) void showPane();
  lastPicked = picked;
  watchDrags(Boolean(part));
  await openSelected(chart, absorbed);
  await followPart(sel);
}

/** Opens the chart selected on the slide in the editor (or the overview when none is). */
async function openSelected(chart: ChartSpec | null, absorbed: boolean): Promise<void> {
  // The user may have restyled the chart's shapes meanwhile: show it as it is now.
  if (chart && chart.id === state.spec?.id && state.saved) {
    if (absorbed && !dirty()) edit(chart);
    return;
  }
  if (chart) {
    clearError('select');
    if (copied.has(chart.id!)) return adopt(chart);
    return edit(chart);
  }
  // Nothing (or something else) selected: back to the overview, unless a new chart waits to be inserted.
  if (state.view !== 'edit' || (state.spec && !state.saved)) return;
  edit(null);
}

/** The group inside a chart that was selected at the last look, to tell a click into a group from one within it. */
let lastGroup = { chart: '', group: '' };
/** The shape clicked before DATUM selected its whole group: "Only this one" goes back to it. */
let clickedShape = '';

/**
 * Follows a selection inside a chart on the slide. A click into a group (a
 * series' bars, its labels, the legend) selects all of it, as the second
 * click into a native chart selects a series: PowerPoint itself goes
 * straight to the one shape. Clicks within that group then stay with single
 * shapes. The pane shows the menu for what is selected.
 */
async function followPart(sel: Selection): Promise<void> {
  const { chart, inside } = sel;
  const before = lastGroup;
  lastGroup = { chart: chart?.id ?? '', group: inside?.group ?? '' };
  if (!chart || !inside || chart.id !== state.spec?.id || state.view !== 'edit') {
    if (!chart || chart.id !== state.spec?.id) showPart(null);
    return;
  }
  const members = inside.members ?? [];
  const one = inside.names.length === 1 ? inside.names[0] : '';
  const desktop = pane.desktop;
  const select = (names: string[]) => desktop?.select({ slide: sel.slide, chart: chart.id!, names }) ?? Promise.resolve(false);
  const into = inside.group && !(before.chart === chart.id && before.group === inside.group);
  if (one && into && members.length > 1 && desktop) {
    clickedShape = one;
    // The selection that follows shows the group's menu; shown here only if PowerPoint refused.
    if (await select(members)) return;
  }
  const plans = drawnShapes(chart);
  const part = plans && partOf(plans, inside.names, inside.group);
  if (!part) return showPart(null);
  const actions: Array<[string, () => void, string]> = [];
  if (desktop && inside.group && members.length > 1) {
    const name = groupLabel(inside.group);
    if (!one && members.includes(clickedShape)) actions.push(['Only this one', () => void select([clickedShape]), `Select just the shape you clicked, not all of ${name}`]);
    if (one) actions.push(['Select all', () => void select(members), `Select all of ${name} on the slide`]);
  }
  showPart({ key: `${chart.id} ${inside.names.join('|')}`, ...part, actions });
}

/** The chart's shapes as drawn on the slide (names and elements), for reading what is selected. */
function drawnShapes(chart: ChartSpec): ReturnType<typeof shapesOf> {
  try {
    return shapesOf(normalizeSpec(chart), fullTheme());
  } catch {
    return null;
  }
}

let dragTimer = 0;

/**
 * While a part of a chart is selected (the legend, a step arrow), looks
 * whether the user dragged it: PowerPoint reports no event when shapes move.
 * The chart is then drawn around it, e.g. the step's level lines and label
 * to where its arrow was dropped.
 */
function watchDrags(on: boolean): void {
  clearInterval(dragTimer);
  dragTimer = 0;
  if (!on) return;
  let busy = false;
  dragTimer = window.setInterval(async () => {
    if (busy || writing || writeTimer || (dirty() && state.saved)) return;
    busy = true;
    try {
      const moved = await settleMoves(state.theme);
      if (moved && moved.id === state.spec?.id && !dirty()) edit(moved);
    } finally {
      busy = false;
    }
  }, 1000);
}

function edit(spec: ChartSpec | null, isNew = false): void {
  // Changed elsewhere (Excel, PowerPoint's Undo, by hand): the editor's undo
  // steps would bring back more than the user did here.
  if (spec && spec.id === state.spec?.id && canon(spec) !== canon(state.spec)) histories.delete(spec.id!);
  // Normalise so the controls show the defaults the renderer applies.
  try {
    state.spec = spec ? normalizeSpec(spec) : null;
  } catch (e) {
    status((e as Error).message, true);
    state.spec = null;
  }
  state.saved = state.spec && !isNew ? JSON.stringify(state.spec) : '';
  show(state.spec ? 'edit' : 'home');
}

function show(view: View): void {
  state.view = view;
  state.linkView = null;
  document.documentElement.style.setProperty('--theme-accent', resolveColor(fullTheme(), 'accent1'));
  const main = $('main');
  if (view === 'theme') main.replaceChildren(themeView(pane));
  else if (view === 'links') main.replaceChildren(linksView(pane));
  else if (view === 'edit' && state.spec) main.replaceChildren(editView(pane, linkEnv()));
  else if (view === 'place' && state.placing) main.replaceChildren(placeView(pane, state.placeNote));
  else main.replaceChildren(homeView(pane));
}

let statusTimer = 0;
/** What the error on show is about, so it goes away once that is fixed. */
let errorSource = '';

/** A button in the status line, e.g. "Apply to all". */
interface StatusAction {
  label: string;
  run: () => void;
}

/**
 * Shows a message in the status line. Confirmations fade after a few
 * seconds; errors stay until the user closes them (×), the next message
 * comes, or what they are about is fixed (`clearError`).
 *
 * Args:
 *   text: The message.
 *   error: Show it as an error.
 *   opts: `source` names what an error is about (`save`, `select`,
 *     `links`); `action` adds a button.
 */
function status(text: string, error = false, opts: { source?: string; action?: StatusAction } = {}): void {
  const el = $('status');
  clearTimeout(statusTimer);
  errorSource = error ? (opts.source ?? 'other') : '';
  const parts: Array<Node | string> = [h('span', {}, text)];
  if (opts.action) {
    const { label, run } = opts.action;
    const b = h('button', { type: 'button', class: 'link' }, label);
    b.addEventListener('click', () => {
      clearStatus();
      run();
    });
    parts.push(b);
  }
  if (error || opts.action) {
    const close = h('button', { type: 'button', class: 'close', title: 'Close', 'aria-label': 'Close' }, '×');
    close.addEventListener('click', clearStatus);
    parts.push(close);
  }
  el.replaceChildren(...(text ? parts : []));
  el.className = error ? 'error' : '';
  if (!error && !text.endsWith('…')) statusTimer = window.setTimeout(clearStatus, opts.action ? 15000 : 6000);
}

function clearStatus(): void {
  clearTimeout(statusTimer);
  errorSource = '';
  $('status').replaceChildren();
  $('status').className = '';
}

/** Takes away the error on show if it is about `source` (it has been fixed). */
function clearError(source: string): void {
  if (errorSource === source) clearStatus();
}

// ---------------------------------------------------------------- writing

let writeTimer = 0;
let writing = false;
/** The last automatic save failed (e.g. PowerPoint was busy): offer the button. */
let unsaved = false;

/** Takes an edit from the editor; charts drawn in place follow on the slide shortly. */
function change(next: ChartSpec): void {
  if (state.spec && !stepping) remember(state.spec);
  state.spec = next;
  if (state.office && state.saved && drawsInPlace(next, state.theme)) {
    clearTimeout(writeTimer);
    writeTimer = window.setTimeout(() => void save(), 400);
  }
}

// ---------------------------------------------------------------- undo

/** Earlier versions of each chart (JSON) for the editor's Undo, and undone ones for Redo. */
const histories = new Map<string, { undo: string[]; redo: string[]; at: number }>();
/** True while Undo or Redo puts a version back (not a change to remember). */
let stepping = false;

const historyOf = () => (state.spec?.id ? histories.get(state.spec.id) : undefined);

/** JSON with sorted keys, to compare charts whatever order their fields are in. */
function canon(v: unknown): string {
  return JSON.stringify(v, (_, x) => (x && typeof x === 'object' && !Array.isArray(x) ? Object.fromEntries(Object.entries(x).sort(([a], [b]) => a.localeCompare(b))) : x));
}

/** Remembers the chart before an edit; quick successive edits (typing, dragging) are one step. */
function remember(before: ChartSpec): void {
  if (!before.id) return;
  const h = histories.get(before.id) ?? { undo: [], redo: [], at: 0 };
  const now = Date.now();
  if (now - h.at > 700 || !h.undo.length) h.undo.push(JSON.stringify(before));
  if (h.undo.length > 50) h.undo.shift();
  h.redo = [];
  h.at = now;
  histories.set(before.id, h);
}

/**
 * Takes back the editor's last change to the open chart, or brings back
 * the last change taken back. The slide follows like after any edit.
 *
 * Args:
 *   back: Undo (else Redo).
 */
function step(back: boolean): void {
  const h = historyOf();
  const from = back ? h?.undo : h?.redo;
  if (!h || !from?.length || !state.spec) return;
  (back ? h.redo : h.undo).push(JSON.stringify(state.spec));
  const spec = JSON.parse(from.pop()!) as ChartSpec;
  h.at = 0;
  stepping = true;
  try {
    change({ ...spec, frame: state.spec.frame });
  } finally {
    stepping = false;
  }
  const y = window.scrollY;
  show('edit');
  window.scrollTo(0, y);
  status(back ? 'Undone.' : 'Redone.');
}

/**
 * Follows PowerPoint's own Undo and Redo on the open chart: when its stored
 * spec changed on the slide, the editor shows it as it is now.
 */
async function followSlide(): Promise<void> {
  if (state.view !== 'edit' || !state.saved || !state.spec?.id || writing || writeTimer || dirty() || document.visibilityState !== 'visible') return;
  const id = state.spec.id;
  const stored = await storedChart(id);
  if (!stored || state.spec?.id !== id || writing || writeTimer || dirty()) return;
  const next = normalizeSpec(stored);
  if (canon(next) === canon(JSON.parse(state.saved))) return;
  const y = window.scrollY;
  edit(next);
  window.scrollTo(0, y);
}

/** The editor's button, when edits don't go to the slide by themselves. */
function needsButton(): string | null {
  if (!state.office) return 'Download .pptx';
  if (!state.saved) return 'Insert chart';
  return dirty() && (unsaved || !drawsInPlace(state.spec!, state.theme)) ? 'Update chart' : null;
}

/** Writes the editor's chart to the slide, one write at a time, always the latest edit. */
async function save(): Promise<void> {
  writeTimer = 0;
  if (writing || !state.spec || !dirty()) return;
  writing = true;
  try {
    while (state.spec && dirty()) {
      const spec: ChartSpec = state.spec;
      // The user may be working elsewhere on the slide: leave the selection
      // alone (a selected chart stays selected), and don't bring back a
      // chart the user deleted.
      const stored = await writeChart(spec, state.theme, { select: false, insert: false });
      state.saved = JSON.stringify(stored);
      // Keep later edits; take the frame the user may have dragged the chart to.
      state.spec = state.spec === spec ? stored : { ...state.spec, frame: stored.frame };
      if (state.spec === stored) state.saved = JSON.stringify(state.spec);
    }
    unsaved = false;
    clearError('save');
  } catch (e) {
    if (e instanceof ChartGone) {
      writing = false;
      status('The chart was deleted from the slide.');
      return edit(null);
    }
    unsaved = true;
    status(`Not on the slide yet: ${(e as Error).message}`, true, { source: 'save' });
  } finally {
    writing = false;
  }
  if (state.view === 'edit') refreshButton();
  void pane.live?.scan();
}

/** Shows or hides the editor's button after a save without redrawing the editor. */
function refreshButton(): void {
  const footer = document.querySelector<HTMLElement>('.editor .footer');
  if (!footer) return;
  const label = needsButton();
  footer.hidden = !label;
  const b = footer.querySelector('button');
  if (b) b.textContent = label ?? '';
}

/** Writes the current chart now (or downloads it in the playground). */
async function commit(): Promise<void> {
  const spec = state.spec;
  if (!spec) return;
  if (!state.office) return downloadDeck(spec);
  clearTimeout(writeTimer);
  writeTimer = 0;
  const inserting = !state.saved;
  try {
    status(inserting ? 'Inserting chart…' : 'Updating chart…');
    await pinTheme();
    const stored = await writeChart(spec, state.theme);
    state.spec = stored;
    state.saved = JSON.stringify(stored);
    unsaved = false;
    status(inserting ? 'Chart inserted.' : 'Chart updated.');
    show('edit');
    await pane.live?.scan();
  } catch (e) {
    status((e as Error).message, true);
  }
}

/** Starts a chart: on the slide at once in PowerPoint, in the editor in the playground. */
async function insert(spec: ChartSpec): Promise<void> {
  if (!state.office) return edit(spec, true);
  try {
    status('Inserting chart…');
    await pinTheme();
    const stored = await writeChart(applyDesign({ ...spec, id: undefined, frame: undefined }, fullTheme()), state.theme);
    edit(stored);
    status('Chart inserted. Type your numbers in the datasheet.');
    await pane.live?.scan();
  } catch (e) {
    status((e as Error).message, true);
  }
}

/**
 * Stores the company theme in the deck with its first chart, so the CLI and
 * colleagues without the same add-in configuration render it identically.
 */
async function pinTheme(): Promise<void> {
  if (state.deckHasTheme || !Object.keys(state.theme).length) return;
  await saveDeckTheme(state.theme);
  state.deckHasTheme = true;
}

function downloadDeck(spec: ChartSpec): void {
  const deck = Deck.create(state.theme);
  deck.upsertChart(spec, deck.addSlide());
  download(deck.save(), `datum-${spec.type}.pptx`, 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
  status('Downloaded.');
}

/** What the link controls need. */
function linkEnv(): LinkEnv {
  return { desktop: pane.desktop, live: pane.live, doc: pane.doc, commit };
}

// ---------------------------------------------------------------- links

/** Starts live links: charts follow Excel, and charts sent from Excel arrive on the slide. */
function startLive(): void {
  mutable.live = new LiveLinks(pane.desktop!, {
    theme: () => state.theme,
    busy: (id) => dirty() && state.spec?.id === id,
    status,
    resolved: clearError,
    changed: (redrawn) => {
      const mine = redrawn.find((s) => s.id === state.spec?.id);
      if (mine && !dirty()) {
        state.spec = normalizeSpec(mine);
        state.saved = JSON.stringify(state.spec);
        return show('edit');
      }
      state.linkView?.();
    },
  });
  pane.desktop!.on((e) => {
    if (e.type === 'insert') void fromExcel(e.spec);
    if (e.type === 'agent') void answer(e);
    if (e.type === 'copied') {
      // Copied in Excel: when it is pasted here, it gets this deck's look.
      copied.add(e.id);
      setTimeout(() => copied.delete(e.id), 30 * 60_000);
    }
    if (e.type === 'unlink') void unlink(e.source, e.name, e.relink);
  });
}

/** Links dropped because their frame was deleted in Excel, by name: back when the frame is (undo). */
const dropped = new Map<string, NonNullable<ChartSpec['data']>>();

/**
 * Cells stopped (or started again) feeding charts, their frame deleted in
 * Excel: those charts keep their data and drop the link, or get it back.
 *
 * Args:
 *   source: The workbook.
 *   name: The cells' name.
 *   relink: The frame is back.
 */
async function unlink(source: string, name: string, relink = false): Promise<void> {
  const id = name.slice('DATUM_'.length);
  const r = await rewriteCharts(state.theme, (s) => {
    if (relink) {
      // The chart's id is in the name: its link comes back even when this pane has forgotten it.
      const link = dropped.get(name) ?? { source, name };
      return !s.data && s.id === id ? { ...s, data: link } : null;
    }
    if (!s.data?.name || s.data.name !== name || !sameBook(s.data.source, source)) return null;
    dropped.set(name, s.data);
    return { ...s, data: undefined };
  }).catch(() => null);
  if (!r?.done.length) return;
  if (relink) dropped.delete(name);
  if (r.done.some((s) => s.id === state.spec?.id)) edit(r.done.find((s) => s.id === state.spec?.id)!);
  status(relink ? 'The chart follows its cells in Excel again.' : 'Unlinked from Excel (its frame was deleted): the chart keeps its data.');
  await pane.live?.scan();
}

/** Charts copied in Excel and not pasted here yet, by id. */
const copied = new Set<string>();

/**
 * A chart pasted from Excel (Copy chart, then Ctrl+V): drawn again with
 * this presentation's theme and the user's default design, where it was
 * pasted, and opened in the editor. Its link starts following the cells.
 */
async function adopt(chart: ChartSpec): Promise<void> {
  copied.delete(chart.id!);
  try {
    await pinTheme();
    edit(await writeChart(applyDesign(chart, fullTheme()), state.theme));
    status('Chart pasted from Excel. It follows the cells as they change.');
    await pane.live?.scan();
  } catch (e) {
    edit(chart);
    status((e as Error).message, true);
  }
}

/** Carries out an AI agent's request (agent.ts) and sends the answer back. */
async function answer(e: Extract<DesktopEvent, { type: 'agent' }>): Promise<void> {
  const desktop = pane.desktop!;
  try {
    // The user's edits still on their way to the slide go first.
    await save();
    const result = await runAgent(e.op, e.args, agentEnv);
    await desktop.reply(e.id, result ?? null);
    // New or changed data links start following their workbooks.
    if (e.op === 'set' || e.op === 'remove') void pane.live?.scan();
  } catch (err) {
    await desktop.reply(e.id, undefined, (err as Error).message).catch(() => undefined);
  }
}

/** What agent requests need from the pane. */
const agentEnv: AgentEnv = {
  theme: () => state.theme,
  setTheme: (theme) => applyTheme(theme, false),
  design: (spec) => applyDesign(spec, fullTheme()),
  writeCells: (spec, table) => pane.desktop?.write(spec.data!, table) ?? Promise.resolve(false),
  changed: (id, spec) => {
    // The editor follows when an agent changes the chart that is open in it.
    if (state.spec?.id !== id) return;
    status(spec ? 'Chart changed by an AI agent.' : 'Chart removed by an AI agent.');
    edit(spec);
  },
  refresh: updateAll,
  png: svgToPng,
};

/**
 * Draws an SVG into a PNG, so agents can look at a chart as a picture.
 *
 * Args:
 *   svg: The SVG.
 *   width: Its width in points.
 *   height: Its height in points.
 *
 * Returns:
 *   A `data:image/png;base64,...` URL at twice the size, for sharp text.
 */
async function svgToPng(svg: string, width: number, height: number): Promise<string> {
  const url = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml' }));
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(width * 2);
    canvas.height = Math.round(height * 2);
    const g = canvas.getContext('2d')!;
    g.fillStyle = '#FFFFFF';
    g.fillRect(0, 0, canvas.width, canvas.height);
    g.drawImage(img, 0, 0, canvas.width, canvas.height);
    return canvas.toDataURL('image/png');
  } finally {
    URL.revokeObjectURL(url);
  }
}

/**
 * Takes a chart sent from DATUM in Excel: updates the chart linked to the
 * same cells (keeping its titles, colours and annotations), or inserts it on
 * the current slide.
 */
async function fromExcel(sent: ChartSpec): Promise<void> {
  try {
    const charts = await deckCharts();
    const same =
      charts.find((c) => c.spec.id === sent.id) ??
      charts.find((c) => c.spec.data?.name && c.spec.data.name === sent.data?.name && sameBook(c.spec.data.source, sent.data!.source));
    // A new chart goes where the user clicks next (see pickPlace).
    if (!same) return startPlacing(sent);
    status('Updating chart from Excel…');
    await pinTheme();
    edit(await writeChart(merge(same.spec, sent), state.theme));
    status('Chart updated from Excel.');
    await pane.live?.scan();
  } catch (e) {
    status((e as Error).message, true);
  }
}

/** Shows the chart from Excel and waits for the user to click where it goes. */
function startPlacing(spec: ChartSpec): void {
  state.placing = spec;
  state.placeNote = '';
  show('place');
  void showPane();
  status('Click where the chart should go.');
}

/** The user selected something while a chart waits: an empty shape there takes it. */
async function pickPlace(): Promise<void> {
  const target = await placeTarget();
  if (!target || !state.placing) return;
  if (target.empty) return place(target);
  state.placeNote = 'That shape has content the chart would cover. Click an empty placeholder or a box you drew, or use Place on this slide.';
  show('place');
}

/**
 * Puts the waiting chart on the current slide.
 *
 * Args:
 *   target: An empty shape to take the place of; null for the usual place.
 */
async function place(target: PlaceTarget | null): Promise<void> {
  const spec = state.placing;
  if (!spec) return;
  // Selection events come in bursts: place once.
  state.placing = null;
  try {
    status('Placing chart from Excel…');
    await pinTheme();
    const designed = applyDesign(spec, fullTheme());
    const stored = await writeChart(target ? { ...designed, frame: target.frame } : designed, state.theme);
    if (target) await deleteShape(target.slideId, target.shapeId).catch(() => undefined);
    edit(stored);
    status('Chart from Excel placed. It follows the cells as they change.');
    await pane.live?.scan();
  } catch (e) {
    state.placing = spec;
    status((e as Error).message, true);
    show('place');
  }
}

/** A chart Excel sent again, applied to the chart already on a slide. */
function merge(old: ChartSpec, sent: ChartSpec): ChartSpec {
  const kind = choiceOf(normalizeSpec(sent)).key;
  const base = choiceOf(normalizeSpec(old)).key === kind ? old : choose(old, kind);
  const before = new Map((old.series ?? []).map((s) => [s.name, s]));
  const series = sent.series?.map((s) => {
    const o = before.get(s.name);
    return { ...s, color: o?.color, type: o?.type, pointColors: o?.pointColors?.slice(0, s.values.length) };
  });
  return { ...base, id: old.id, categories: sent.categories, series, tasks: sent.tasks, widths: sent.widths ?? base.widths, data: { ...old.data, ...sent.data! } };
}

/**
 * Updates linked charts with the newest data from Excel: with DATUM Desktop
 * from the open workbook (or the saved file), else by reading the saved files.
 *
 * Args:
 *   ids: The charts to update; every linked chart when left out.
 */
async function updateAll(ids?: string[]): Promise<void> {
  await save();
  if (pane.live) {
    try {
      status('Getting the newest data from Excel…');
      const { asked, changed } = await pane.live.refresh(ids);
      if (!asked) return status('No charts in this presentation are linked to Excel.');
      const waiting = pane.live.charts.filter((c) => c.pending && (!ids || ids.includes(c.spec.id!))).length;
      if (changed) status(`${changed} chart${changed === 1 ? '' : 's'} updated with the newest data from Excel${waiting ? `; ${waiting} not yet` : ''}.`, waiting > 0);
      else if (!waiting) status(`${asked === 1 ? 'The chart is' : `All ${asked} charts are`} up to date.`);
    } catch (e) {
      status((e as Error).message, true);
    }
    return;
  }
  try {
    const specs = (await deckCharts()).filter((c) => c.spec.data && (!ids || ids.includes(c.spec.id!))).map((c) => c.spec);
    if (!specs.length) return status('No charts in this presentation are linked to Excel.');
    const { update, skipped } = await loadSources(specs);
    status('Updating linked charts…');
    const r = await rewriteCharts(state.theme, update);
    const n = r.done.length;
    const notes = [...skipped.map((f) => `skipped ${f}`), ...r.failed.map((f) => f.error)];
    status(`${n} chart${n === 1 ? '' : 's'} updated${notes.length ? `; ${notes.join('; ')}` : ''}.`, r.failed.length > 0);
    const mine = r.done.find((x) => x.id === state.spec?.id);
    if (mine && !dirty()) edit(mine);
    else show(state.view);
  } catch (e) {
    status((e as Error).message, true);
  }
}

/** The DATUM tab's Update: all linked charts, a choice of them, or nothing. */
async function askUpdate(): Promise<void> {
  await showPane();
  const n = (await deckCharts().catch(() => [])).filter((c) => c.spec.data).length;
  if (!n) return status('No charts in this presentation are linked to Excel.');
  ask(`Update ${n} linked chart${n === 1 ? '' : 's'}?`, 'Each chart gets the newest data from its Excel workbook.', [
    { label: 'Update all', cls: 'primary', run: () => void updateAll() },
    { label: 'Choose…', cls: 'secondary', run: () => show('links') },
    { label: 'Cancel', run: () => undefined },
  ]);
}

// ---------------------------------------------------------------- theme

async function applyTheme(theme: DeepPartial<Theme>, page = true): Promise<void> {
  state.theme = theme;
  if (state.office) {
    status('Applying theme to all charts…');
    await save();
    await saveDeckTheme(theme);
    state.deckHasTheme = true;
    const r = await rewriteCharts(theme);
    const n = r.done.length;
    status(`Theme applied to ${n} chart${n === 1 ? '' : 's'}${r.failed.length ? `; ${r.failed.length} failed` : ''}.`, r.failed.length > 0);
  } else status('Theme applied.');
  if (page) show('theme');
}

const MY_DEFAULTS = 'datum.elements';
const MY_DESIGNS = 'datum.designs';
const MY_THEME = 'datum.theme';

/** The theme the user made the start of new presentations (kept by this computer's DATUM). */
function myTheme(): DeepPartial<Theme> {
  return stored(MY_THEME) as DeepPartial<Theme>;
}

/**
 * "Use for new presentations": new presentations start with this theme
 * instead of the company theme. Element looks and chart designs have their
 * own defaults, so they are left out.
 */
function saveMyTheme(theme: DeepPartial<Theme>): void {
  const mine = { ...theme };
  delete mine.elements;
  delete mine.defaults;
  localStorage.setItem(MY_THEME, JSON.stringify(mine));
}

/** Element looks the user made their default (kept by this computer's DATUM). */
function myDefaults(): Record<string, ElementStyle> {
  return stored(MY_DEFAULTS);
}

/** Chart designs the user saved as default, by kind (kept by this computer's DATUM). */
function myDesigns(): Record<string, ChartDesign> {
  return stored(MY_DESIGNS);
}

function stored<T>(key: string): Record<string, T> {
  try {
    return JSON.parse(localStorage.getItem(key) ?? '{}');
  } catch {
    return {};
  }
}

/**
 * "Save as default design": new charts of the open chart's kind (here and in
 * new presentations) start with its labels, legend, axes, colours and
 * element styles. Offers to restyle the presentation's other charts of that
 * kind too.
 */
async function saveDesign(): Promise<void> {
  if (!state.spec) return;
  const spec = normalizeSpec(state.spec);
  const key = designKey(spec);
  const design = designOf(spec);
  try {
    localStorage.setItem(MY_DESIGNS, JSON.stringify({ ...myDesigns(), [key]: design }));
  } catch {
    // No storage: the presentation still gets it.
  }
  state.theme = { ...state.theme, defaults: { ...state.theme.defaults, [key]: design } };
  if (state.office) {
    await saveDeckTheme(state.theme).catch(() => undefined);
    state.deckHasTheme = true;
  }
  const kind = choiceOf(spec).label.toLowerCase();
  const others = state.office ? (await deckCharts().catch(() => [])).filter((c) => c.spec.id !== spec.id && designKey(c.spec) === key) : [];
  status(`Saved: new ${kind} charts start with this design.`, false, {
    action: others.length ? { label: `Apply to ${others.length} other${others.length === 1 ? '' : 's'}`, run: () => void applyDesignToAll(key, design, spec.id!) } : undefined,
  });
}

/** Restyles the presentation's charts of one kind with a design. */
async function applyDesignToAll(key: string, design: ChartDesign, except: string): Promise<void> {
  status('Applying the design…');
  await save();
  const r = await rewriteCharts(state.theme, (s) => (s.id !== except && designKey(s) === key ? restyle(s, design) : null));
  status(`Design applied to ${r.done.length} chart${r.done.length === 1 ? '' : 's'}${r.failed.length ? `; ${r.failed.length} failed` : ''}.`, r.failed.length > 0);
}

/** Makes an element's look the default here (the presentation's theme) and for new presentations. */
async function makeDefault(role: ElementRole, style: ElementStyle): Promise<void> {
  const look = { ...state.theme.elements?.[role], ...style } as ElementStyle;
  try {
    localStorage.setItem(MY_DEFAULTS, JSON.stringify({ ...myDefaults(), [role]: look }));
  } catch {
    // No storage: the presentation still gets it.
  }
  await applyTheme({ ...state.theme, elements: { ...state.theme.elements, [role]: look } }, false);
  status('Now the default for every chart.');
}

// ---------------------------------------------------------------- ribbon

/** The DATUM tab's buttons in PowerPoint. */
function registerCommands(): void {
  for (const p of PRESETS) {
    onCommand(`insert${p.key}`, async () => {
      await showPane();
      await insert(structuredClone(p.spec));
    });
  }
  onCommand('saveDesign', async () => {
    await save();
    const spec = await selectedChart();
    if (!spec) {
      status('Select a DATUM chart on the slide first.', true, { source: 'select' });
      return showPane();
    }
    if (spec.id !== state.spec?.id) edit(spec);
    await saveDesign();
  });
  const onSelected = (name: string, fn: (s: ChartSpec) => boolean | void, missing: string) =>
    onCommand(name, async () => {
      await save();
      const spec = await selectedChart();
      if (!spec) {
        status('Select a DATUM chart on the slide first.', true, { source: 'select' });
        return showPane();
      }
      const next = normalizeSpec(spec);
      if (fn(next) === false) return void status(missing, true);
      edit(await writeChart(next, state.theme, { select: false }));
    });
  onSelected('toggleLegend', edits.toggleLegend, 'This chart has no legend.');
  onSelected('toggleValueAxis', (s) => (edits.hasValueAxis(s) ? edits.toggleValueAxis(s) : false), 'This chart has no value axis.');
  onSelected('toggleGridlines', (s) => (edits.hasValueAxis(s) ? edits.toggleGridlines(s) : false), 'This chart has no gridlines.');
  onSelected('toggleLabels', edits.toggleLabels, '');
  onSelected('toggleTotals', (s) => (edits.canTotal(s) ? edits.toggleTotals(s) : false), 'Totals need stacked columns or bars, a Mekko or a doughnut.');
  onSelected('toggleCagr', (s) => edits.toggleDecoration(s, 'cagr'), 'CAGR needs a column, line, area or waterfall chart.');
  onSelected('toggleDifference', (s) => edits.toggleDecoration(s, 'difference'), 'Difference arrows need a column, line, area or waterfall chart.');
  onSelected('toggleValueLine', (s) => edits.toggleDecoration(s, 'valueLine'), 'A value line needs a value axis in units (not 100%).');
  onCommand('updateLinks', askUpdate);
  onCommand('showLinks', async () => {
    show('links');
    await showPane();
  });
  onCommand('showTheme', async () => {
    show('theme');
    await showPane();
  });
}

void init();
