/**
 * DATUM task pane.
 *
 * - In PowerPoint: insert gallery, paste from Excel, live preview with
 *   click-to-colour, datasheet with Excel link, Format tab, themes. With
 *   DATUM Desktop, linked charts follow Excel live (see live.ts).
 * - In Excel: turn the selected range into a linked chart for PowerPoint.
 * - In a plain browser: a playground that downloads a .pptx.
 */
import { layout } from '../charts/index.ts';
import { normalizeSpec, SpecError } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme, resolveColor } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, PointRef, Theme } from '../core/types.ts';
import { Deck } from '../pptx/deck.ts';
import { toSvg } from '../render/svg.ts';
import { connectDesktop, type Desktop } from './desktop.ts';
import { excelPane, excelReady } from './excel.ts';
import { baseName } from './files.ts';
import { formatControls, pointEditor } from './format.ts';
import { renderGrid } from './grid.ts';
import { type LinkEnv, linkBar, loadSources, pasteBox, STATE_TEXT, stateDot } from './link.ts';
import { LiveLinks } from './live.ts';
import { deckCharts, deckTheme, officeReady, onSelectionChange, rewriteCharts, saveDeckTheme, selectedChart, showChart, writeChart } from './office.ts';
import { PRESETS } from './presets.ts';
import { ago, button, cap, download, h, toggle } from './ui.ts';

type Tab = 'data' | 'format' | 'json';

const HELP = 'https://github.com/RasmRo/DATUM/blob/main/docs/user-guide.md';

const state = {
  spec: null as ChartSpec | null,
  saved: '',
  theme: {} as DeepPartial<Theme>,
  company: {} as DeepPartial<Theme>,
  tab: 'data' as Tab,
  office: false,
  /** Whether the open presentation already stores a theme. */
  deckHasTheme: false,
  view: 'home' as 'home' | 'edit' | 'theme',
  /** DATUM Desktop, when it serves this pane. */
  desktop: null as Desktop | null,
  live: null as LiveLinks | null,
  /** The presentation's path or URL. */
  doc: '',
  /** Redraws the parts of the current view that show link status. */
  linkView: null as (() => void) | null,
};

const $ = (id: string) => document.getElementById(id)!;
const fullTheme = () => mergeTheme(DEFAULT_THEME, state.theme);
const dirty = () => state.spec !== null && JSON.stringify(state.spec) !== state.saved;

/** Boots the pane once Office (or the plain browser) is ready. */
async function init(): Promise<void> {
  if (typeof Office !== 'undefined') await Office.onReady();
  state.company = await fetch('theme.json')
    .then((r) => (r.ok ? r.json() : {}))
    .catch(() => ({}));
  if (excelReady()) {
    $('theme-btn').hidden = true;
    document.documentElement.style.setProperty('--accent', resolveColor(mergeTheme(DEFAULT_THEME, state.company), 'accent1'));
    return excelPane($('main'), state.company, status);
  }
  state.office = officeReady();
  const stored = state.office ? await deckTheme() : {};
  state.deckHasTheme = Object.keys(stored).length > 0;
  state.theme = state.deckHasTheme ? stored : state.company;
  if (state.office) {
    state.doc = Office.context.document.url ?? '';
    state.desktop = await connectDesktop('powerpoint', state.doc);
    if (state.desktop) startLive(state.desktop);
    let rescan = 0;
    onSelectionChange(() => {
      void syncSelection();
      state.desktop?.active();
      // Charts may have been pasted, copied or deleted: re-read links when idle.
      clearTimeout(rescan);
      rescan = window.setTimeout(() => void state.live?.scan(), 2500);
    });
    await syncSelection();
  } else if (typeof Office !== 'undefined' && Office.context?.host) {
    status('This Office version is too old for DATUM (needs Microsoft 365, 2025 or later).', true);
  }
  $('theme-btn').addEventListener('click', () => show(state.view === 'theme' ? (state.spec ? 'edit' : 'home') : 'theme'));
  document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') void commit();
  });
  show(state.view);
}

/** Loads the chart selected in PowerPoint into the editor (keeps unsaved edits). */
async function syncSelection(): Promise<void> {
  if (dirty()) return;
  const spec = await selectedChart();
  if (spec && spec.id === state.spec?.id) return;
  edit(spec);
}

function edit(spec: ChartSpec | null, isNew = false): void {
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

function show(view: typeof state.view): void {
  state.view = view;
  state.linkView = null;
  document.documentElement.style.setProperty('--accent', resolveColor(fullTheme(), 'accent1'));
  const main = $('main');
  if (view === 'theme') main.replaceChildren(themeView());
  else if (view === 'edit' && state.spec) main.replaceChildren(editView());
  else main.replaceChildren(homeView());
}

let statusTimer = 0;

function status(text: string, error = false): void {
  const el = $('status');
  el.textContent = text;
  el.className = error ? 'error' : '';
  // Confirmations fade after a while; errors stay until the next message.
  clearTimeout(statusTimer);
  if (!error && !text.endsWith('…')) statusTimer = window.setTimeout(() => (el.textContent = ''), 8000);
}

// ---------------------------------------------------------------- home

function homeView(): HTMLElement {
  const tiles = PRESETS.map((p) => {
    const b = h('button', { class: 'tile', type: 'button', title: `Insert ${p.label.toLowerCase()} chart` });
    b.innerHTML = p.icon;
    b.append(h('span', {}, p.label));
    b.addEventListener('click', () => edit(structuredClone(p.spec), true));
    return b;
  });
  const linked = h('div', { class: 'linked-list' });
  if (state.live) {
    state.linkView = () => liveList(linked);
    liveList(linked);
  } else if (state.office) void fillLinked(linked);
  const intro = state.office
    ? h(
        'ol',
        { class: 'steps' },
        h('li', {}, 'Pick a chart type, or paste cells from Excel.'),
        h('li', {}, 'Type or paste your numbers; style it in Format.'),
        h('li', {}, 'Click Insert chart. Select it on the slide later to edit.'),
      )
    : h('p', { class: 'hint' }, 'Playground mode: not connected to PowerPoint. Build a chart and download it as .pptx.');
  return h(
    'section',
    {},
    h('h2', {}, 'Insert chart'),
    h('div', { class: 'tiles' }, ...tiles),
    pasteBox((spec) => edit(spec, true), status),
    linked,
    intro,
    h('p', { class: 'hint' }, h('a', { href: HELP, target: '_blank', rel: 'noopener' }, 'User guide'), ' · Ctrl+Enter inserts or updates the chart.'),
  );
}

/** Lists charts linked to Excel files, with "Update all". */
async function fillLinked(root: HTMLElement): Promise<void> {
  const charts = (await deckCharts().catch(() => [])).filter((c) => c.spec.data);
  if (!charts.length) return;
  const update = button('Update all', () => void updateAll(charts.map((c) => c.spec)), 'secondary', 'Read the saved Excel files again and redraw');
  root.replaceChildren(
    h('div', { class: 'row between' }, h('h3', {}, `Linked to Excel (${charts.length})`), update),
    ...charts.map(({ slide, spec }) =>
      h(
        'div',
        { class: 'linked-item' },
        h('span', {}, spec.title || `${cap(spec.type)} chart`),
        h('span', { class: 'muted' }, ` · slide ${slide} · ${baseName(spec.data!.source)} · ${ago(spec.data!.updated)}`),
      ),
    ),
  );
}

/**
 * Starts live links: charts follow Excel, and charts sent from Excel are
 * inserted on the current slide.
 */
function startLive(desktop: Desktop): void {
  state.live = new LiveLinks(desktop, {
    theme: () => state.theme,
    busy: (id) => dirty() && state.spec?.id === id,
    status,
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
  desktop.on((e) => {
    if (e.type === 'insert') void insertFromExcel(e.spec);
  });
}

/** Inserts a chart sent from DATUM in Excel on the current slide. */
async function insertFromExcel(spec: ChartSpec): Promise<void> {
  try {
    status('Inserting chart from Excel…');
    await pinTheme();
    const stored = await writeChart(spec, state.theme);
    edit(stored);
    status('Chart from Excel inserted on this slide. It updates as the cells change.');
    await state.live?.scan();
  } catch (e) {
    status((e as Error).message, true);
  }
}

/** The deck's linked charts with their live status (DATUM Desktop). */
function liveList(root: HTMLElement): void {
  const live = state.live!;
  if (!live.charts.length) return void root.replaceChildren();
  const pending = live.charts.filter((c) => c.pending).length;
  const all = button(`Update ${pending}`, () => live.update(), 'secondary', 'Apply the new data from Excel to these charts');
  all.hidden = !pending;
  const rows = live.charts.map((c) => {
    const d = c.spec.data!;
    const name = c.spec.title || `${cap(c.spec.type)} chart`;
    const what = c.pending ? 'update available' : (c.error ?? STATE_TEXT[c.state]);
    const update = button('Update', () => live.update(c.spec.id), 'ghost', 'Apply the new data from Excel');
    update.hidden = !c.pending;
    const auto = toggle('Auto', d.auto !== false, (on) => void live.setAuto(c.spec.id!, on), 'Update automatically when the data changes');
    const open = button('Open', () => void state.desktop!.open(d.source, state.doc).catch((e: Error) => status(e.message, true)), 'ghost', `Open ${baseName(d.source)} in Excel`);
    const go = button('Show', () => void showChart(c.spec.id!), 'ghost', 'Select this chart');
    return h(
      'div',
      { class: 'linked-item live' },
      h('div', { class: 'row' }, stateDot(c), h('span', {}, name)),
      h('span', { class: 'muted', title: d.source }, `slide ${c.slide} · ${baseName(d.source)} · ${what}`),
      h('div', { class: 'row wrap tools' }, update, auto, open, go),
    );
  });
  root.replaceChildren(h('div', { class: 'row between' }, h('h3', {}, `Data links (${live.charts.length})`), all), ...rows);
}

async function updateAll(specs: ChartSpec[]): Promise<void> {
  try {
    const { update, skipped } = await loadSources(specs);
    status('Updating linked charts…');
    const n = await rewriteCharts(state.theme, update);
    status(`${n} chart${n === 1 ? '' : 's'} updated${skipped.length ? `; skipped ${skipped.join(', ')}` : ''}.`);
    show('home');
  } catch (e) {
    status((e as Error).message, true);
  }
}

// ---------------------------------------------------------------- edit

function editView(): HTMLElement {
  const preview = h('div', { class: 'preview', 'aria-label': 'Chart preview. Click a bar to change its colour.' });
  const popover = h('div', { class: 'popover-wrap' });
  const body = h('div', { class: 'tab-body' });
  const action = h('button', { class: 'primary', type: 'button' }, buttonLabel());
  const revert = button('Revert', () => edit(JSON.parse(state.saved)), 'ghost', 'Discard changes since the last update');
  const pill = h('span', { class: 'pill' });

  const refresh = () => {
    try {
      preview.innerHTML = toSvg(layout(state.spec!, fullTheme()));
      action.removeAttribute('disabled');
    } catch (e) {
      const issues = e instanceof SpecError ? e.issues : [(e as Error).message];
      preview.replaceChildren(h('ul', { class: 'issues' }, ...issues.map((i) => h('li', {}, i))));
      action.setAttribute('disabled', '');
    }
    action.textContent = buttonLabel();
    action.classList.toggle('dirty', dirty() || !state.saved);
    revert.hidden = !state.saved || !dirty();
    const s = state.spec!;
    const name = s.orientation === 'horizontal' ? 'Bar' : s.type === 'bar' ? 'Column' : cap(s.type);
    pill.textContent = s.variant && s.variant !== s.type ? `${name} · ${s.variant}` : name;
  };
  const update = (next: ChartSpec, rerenderTab = false) => {
    state.spec = next;
    refresh();
    if (rerenderTab) renderTab();
  };
  const renderTab = () => {
    const s = state.spec!;
    state.linkView = null;
    if (state.tab === 'data') {
      const grid = h('div', {});
      renderGrid(grid, s, (x) => update(x));
      let bar = linkBar(() => state.spec!, (x) => update(x, true), status, linkEnv());
      // Link status changes (Excel opened or closed, new data) redraw only the bar.
      state.linkView = () => {
        const next = linkBar(() => state.spec!, (x) => update(x, true), status, linkEnv());
        bar.replaceWith(next);
        bar = next;
      };
      body.replaceChildren(bar, grid);
    } else if (state.tab === 'format') body.replaceChildren(formatControls(s, fullTheme(), (x) => update(x, true)));
    else body.replaceChildren(jsonEditor(s, (x) => update(x)));
  };

  // Click a shape in the preview to colour that bar, point or slice.
  preview.addEventListener('click', (e) => {
    const el = (e.target as Element).closest('[data-s]');
    if (!el) return popover.replaceChildren();
    const ref: PointRef = { s: Number(el.getAttribute('data-s')), p: Number(el.getAttribute('data-p')) };
    popover.replaceChildren(pointEditor(state.spec!, ref, fullTheme(), (x) => update(x, true), () => popover.replaceChildren()));
  });

  const labels: Record<Tab, string> = { data: 'Data', format: 'Format', json: 'Advanced' };
  const tabs = (['data', 'format', 'json'] as Tab[]).map((t) => {
    const b = h('button', { class: `tab${t === state.tab ? ' active' : ''}`, type: 'button', role: 'tab' }, labels[t]);
    b.addEventListener('click', () => {
      state.tab = t;
      tabs.forEach((x) => x.classList.toggle('active', x === b));
      renderTab();
    });
    return b;
  });

  action.addEventListener('click', () => void commit());
  const back = button('← Gallery', () => edit(null), 'ghost', 'Back to the chart gallery');

  refresh();
  renderTab();
  return h(
    'section',
    {},
    h('div', { class: 'row between' }, back, h('div', { class: 'row' }, revert, pill)),
    preview,
    popover,
    h('div', { class: 'tabs', role: 'tablist' }, ...tabs),
    body,
    h('div', { class: 'footer' }, action),
  );
}

function buttonLabel(): string {
  if (!state.office) return 'Download .pptx';
  return state.saved ? 'Update chart' : 'Insert chart';
}

/** Writes the current chart to the slide (or downloads it in the playground). */
async function commit(): Promise<void> {
  const spec = state.spec;
  if (!spec) return;
  try {
    if (!state.office) return downloadDeck(spec);
    const inserting = !state.saved;
    status(inserting ? 'Inserting chart…' : 'Updating chart…');
    await pinTheme();
    const stored = await writeChart(spec, state.theme);
    state.spec = stored;
    state.saved = JSON.stringify(stored);
    status(inserting ? 'Chart inserted. Select it on the slide later to edit it.' : 'Chart updated.');
    show('edit');
    await state.live?.scan();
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

/** What the link controls need. */
function linkEnv(): LinkEnv {
  return { desktop: state.desktop, live: state.live, doc: state.doc, commit };
}

function downloadDeck(spec: ChartSpec): void {
  const deck = Deck.create(state.theme);
  deck.upsertChart(spec, deck.addSlide());
  download(deck.save(), `datum-${spec.type}.pptx`, 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
  status('Downloaded.');
}

// ---------------------------------------------------------------- json

function jsonEditor(spec: ChartSpec, change: (s: ChartSpec) => void): HTMLElement {
  const area = h('textarea', { class: 'json', spellcheck: 'false', 'aria-label': 'Chart spec as JSON' }) as HTMLTextAreaElement;
  area.value = JSON.stringify(spec, null, 2);
  const msg = h('p', { class: 'hint' }, 'For power users and agents: the same format the CLI and AI agents use.');
  area.addEventListener('input', () => {
    try {
      change(JSON.parse(area.value));
      msg.textContent = 'Valid JSON.';
      msg.className = 'hint';
    } catch (e) {
      msg.textContent = (e as Error).message;
      msg.className = 'hint error';
    }
  });
  return h('div', {}, area, msg);
}

// ---------------------------------------------------------------- theme

function themeView(): HTMLElement {
  const t = fullTheme();
  const dots = h('div', { class: 'row wrap' }, ...t.palette.map((c) => h('span', { class: 'dot big', style: `background:${c}`, title: c })));
  const file = h('input', { type: 'file', accept: '.json,application/json', hidden: '' }) as HTMLInputElement;
  file.addEventListener('change', async () => {
    const f = file.files?.[0];
    if (!f) return;
    try {
      await applyTheme(JSON.parse(await f.text()));
    } catch (e) {
      status(`Invalid theme file: ${(e as Error).message}`, true);
    }
  });
  const preview = h('div', { class: 'preview' });
  preview.innerHTML = toSvg(layout(PRESETS[0].spec, t));
  return h(
    'section',
    {},
    h('h2', {}, 'Theme'),
    h('p', { class: 'muted' }, `${t.name} · ${t.font.family} ${t.font.size}pt`),
    dots,
    preview,
    h('div', { class: 'row wrap' }, button('Load theme file…', () => file.click()), button('Use company default', () => void applyTheme(state.company)), file),
    h('p', { class: 'hint' }, 'Themes are JSON files with fonts, palette and number format. Applying one redraws every DATUM chart in this deck.'),
  );
}

async function applyTheme(theme: DeepPartial<Theme>): Promise<void> {
  state.theme = theme;
  if (state.office) {
    status('Applying theme to all charts…');
    await saveDeckTheme(theme);
    state.deckHasTheme = true;
    const n = await rewriteCharts(theme);
    status(`Theme applied to ${n} chart${n === 1 ? '' : 's'}.`);
  } else status('Theme applied.');
  show('theme');
}

void init();
