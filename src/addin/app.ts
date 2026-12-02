/**
 * DATUM task pane: insert gallery, live preview, datasheet, style controls,
 * raw JSON and theme management.
 *
 * Inside PowerPoint it edits charts on the slide. Opened in a plain browser
 * it runs as a playground that downloads a .pptx.
 */
import { layout } from '../charts/index.ts';
import { normalizeSpec, SpecError } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme, resolveColor } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, Decoration, Theme, Variant } from '../core/types.ts';
import { Deck } from '../pptx/deck.ts';
import { toSvg } from '../render/svg.ts';
import { h, renderGrid } from './grid.ts';
import { deckTheme, officeReady, onSelectionChange, rerenderAll, saveDeckTheme, selectedChart, writeChart } from './office.ts';
import { PRESETS } from './presets.ts';

type Tab = 'data' | 'style' | 'json';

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
};

const $ = (id: string) => document.getElementById(id)!;
const fullTheme = () => mergeTheme(DEFAULT_THEME, state.theme);
const dirty = () => state.spec !== null && JSON.stringify(state.spec) !== state.saved;

/** Boots the pane once Office (or the plain browser) is ready. */
async function init(): Promise<void> {
  if (typeof Office !== 'undefined') await Office.onReady();
  state.office = officeReady();
  state.company = await fetch('theme.json')
    .then((r) => (r.ok ? r.json() : {}))
    .catch(() => ({}));
  const stored = state.office ? await deckTheme() : {};
  state.deckHasTheme = Object.keys(stored).length > 0;
  state.theme = state.deckHasTheme ? stored : state.company;
  if (state.office) {
    onSelectionChange(() => void syncSelection());
    await syncSelection();
  } else if (typeof Office !== 'undefined' && Office.context?.host) {
    status('This PowerPoint version is too old for DATUM (needs Microsoft 365, 2025 or later).', true);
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
  state.spec = spec ? normalizeSpec(spec) : null;
  state.saved = state.spec && !isNew ? JSON.stringify(state.spec) : '';
  show(spec ? 'edit' : 'home');
}

function show(view: typeof state.view): void {
  state.view = view;
  document.documentElement.style.setProperty('--accent', resolveColor(fullTheme(), 'accent1'));
  const main = $('main');
  if (view === 'theme') main.replaceChildren(themeView());
  else if (view === 'edit' && state.spec) main.replaceChildren(editView());
  else main.replaceChildren(homeView());
}

function status(text: string, error = false): void {
  const el = $('status');
  el.textContent = text;
  el.className = error ? 'error' : '';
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
  const note = state.office
    ? 'Pick a chart type, or select a DATUM chart on the slide to edit it.'
    : 'Playground mode: not connected to PowerPoint. Build a chart and download it as .pptx.';
  return h('section', {}, h('h2', {}, 'Insert chart'), h('div', { class: 'tiles' }, ...tiles), h('p', { class: 'hint' }, note));
}

// ---------------------------------------------------------------- edit

function editView(): HTMLElement {
  const spec = state.spec!;
  const preview = h('div', { class: 'preview', 'aria-label': 'Chart preview' });
  const body = h('div', { class: 'tab-body' });
  const action = h('button', { class: 'primary', type: 'button' }, buttonLabel());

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
  };
  const update = (next: ChartSpec, rerenderTab = false) => {
    state.spec = next;
    refresh();
    if (rerenderTab) renderTab();
  };
  const renderTab = () => {
    if (state.tab === 'data') renderGrid(body, state.spec!, (s) => update(s));
    else if (state.tab === 'style') body.replaceChildren(styleControls(state.spec!, (s) => update(s, true)));
    else body.replaceChildren(jsonEditor(state.spec!, (s) => update(s)));
  };

  const tabs = (['data', 'style', 'json'] as Tab[]).map((t) => {
    const b = h('button', { class: `tab${t === state.tab ? ' active' : ''}`, type: 'button', role: 'tab' }, t === 'json' ? 'JSON' : cap(t));
    b.addEventListener('click', () => {
      state.tab = t;
      tabs.forEach((x) => x.classList.toggle('active', x === b));
      renderTab();
    });
    return b;
  });

  action.addEventListener('click', () => void commit());
  const back = h('button', { class: 'ghost', type: 'button', title: 'Back to the chart gallery' }, '← Gallery');
  back.addEventListener('click', () => edit(null));

  refresh();
  renderTab();
  return h(
    'section',
    {},
    h('div', { class: 'row between' }, back, h('span', { class: 'pill' }, `${cap(spec.type)}${spec.variant ? ` · ${spec.variant}` : ''}`)),
    preview,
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
    if (!state.office) return download(spec);
    status('Updating slide…');
    // The first chart pins the company theme into the deck, so the CLI and
    // colleagues without the same add-in configuration render it identically.
    if (!state.deckHasTheme && Object.keys(state.theme).length) {
      await saveDeckTheme(state.theme);
      state.deckHasTheme = true;
    }
    const stored = await writeChart(spec, state.theme);
    state.spec = stored;
    state.saved = JSON.stringify(stored);
    status('Chart updated.');
    show('edit');
  } catch (e) {
    status((e as Error).message, true);
  }
}

function download(spec: ChartSpec): void {
  const deck = Deck.create(state.theme);
  deck.upsertChart(spec, deck.addSlide());
  const url = URL.createObjectURL(new Blob([deck.save() as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
  const a = h('a', { href: url, download: `datum-${spec.type}.pptx` });
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  status('Downloaded.');
}

// ---------------------------------------------------------------- style

const VARIANTS: Partial<Record<ChartSpec['type'], Array<[Variant, string]>>> = {
  bar: [['clustered', 'Clustered'], ['stacked', 'Stacked'], ['percent', '100%']],
  area: [['stacked', 'Stacked'], ['percent', '100%']],
  mekko: [['percent', '100%'], ['stacked', 'Units']],
};

function styleControls(spec: ChartSpec, change: (s: ChartSpec) => void): HTMLElement {
  const s = structuredClone(spec);
  const set = (fn: () => void) => () => {
    fn();
    change(structuredClone(s));
  };
  const theme = fullTheme();
  const parts: HTMLElement[] = [];

  const variants = VARIANTS[s.type];
  if (variants) {
    parts.push(
      field(
        'Layout',
        segmented(variants, s.variant ?? variants[0][0], (v) =>
          set(() => {
            s.variant = v;
            if (s.type === 'mekko' && v === 'stacked' && !s.widths) s.widths = (s.categories ?? []).map(() => 1);
          })(),
        ),
      ),
    );
  }

  if (s.type !== 'gantt') {
    s.labels ??= {};
    const toggles = [toggle('Values', s.labels.values !== false, (v) => set(() => (s.labels!.values = v))())];
    if (s.type === 'bar' || s.type === 'mekko') toggles.push(toggle('Totals', !!s.labels.totals, (v) => set(() => (s.labels!.totals = v))()));
    if (s.type !== 'mekko') toggles.push(toggle('Axis', !!s.axis, (v) => set(() => (s.axis = v))()));
    parts.push(field('Show', h('div', { class: 'row wrap' }, ...toggles)));
    parts.push(
      field(
        'Legend',
        segmented(
          [['none', 'Off'], ['bottom', 'Bottom'], ['right', 'Right']],
          s.legend ?? 'bottom',
          (v) => set(() => (s.legend = v))(),
        ),
      ),
    );
    parts.push(
      field(
        'Numbers',
        h(
          'div',
          { class: 'row' },
          small('Prefix', s.labels.prefix ?? '', (v) => set(() => (s.labels!.prefix = v || undefined))()),
          stepper(s.labels.decimals ?? theme.number.decimals, (v) => set(() => (s.labels!.decimals = v))()),
          small('Suffix', s.labels.suffix ?? '', (v) => set(() => (s.labels!.suffix = v || undefined))()),
        ),
      ),
    );
  }

  if (s.series && s.type !== 'waterfall') {
    const rows = s.series.map((se, i) =>
      h(
        'div',
        { class: 'row between series' },
        h('span', { class: 'name' }, se.name),
        swatches(theme, resolveColor(theme, se.color, i), (key) => set(() => (se.color = key))()),
      ),
    );
    parts.push(field('Colours', h('div', {}, ...rows)));
  }

  if (s.type !== 'gantt' && s.type !== 'mekko') parts.push(field('Annotations', decorationsEditor(s, set)));
  return h('div', { class: 'style' }, ...parts);
}

function decorationsEditor(s: ChartSpec, set: (fn: () => void) => () => void): HTMLElement {
  const cats = s.categories ?? [];
  const last = Math.max(0, cats.length - 1);
  const pick = (value: number, onPick: (v: number) => void) => {
    const sel = h('select', {}, ...cats.map((c, i) => h('option', { value: String(i), ...(i === value ? { selected: '' } : {}) }, c))) as HTMLSelectElement;
    sel.addEventListener('change', () => onPick(Number(sel.value)));
    return sel;
  };
  const list = (s.decorations ?? []).map((d, i) => {
    const remove = h('button', { class: 'ghost icon', type: 'button', title: 'Remove' }, '×');
    remove.addEventListener('click', set(() => s.decorations!.splice(i, 1)));
    const name = { cagr: 'CAGR', difference: 'Difference', valueLine: 'Line at' }[d.type];
    const controls =
      d.type === 'valueLine'
        ? [small('Value', String(d.value), (v) => set(() => (d.value = Number(v) || 0))()), small('Label', d.label ?? '', (v) => set(() => (d.label = v || undefined))())]
        : [pick(d.from, (v) => set(() => (d.from = v))()), h('span', { class: 'muted' }, '→'), pick(d.to, (v) => set(() => (d.to = v))())];
    return h('div', { class: 'row deco' }, h('span', { class: 'name' }, name), ...controls, remove);
  });
  const add = (label: string, make: () => Decoration) => {
    const b = h('button', { class: 'ghost', type: 'button' }, `+ ${label}`);
    b.addEventListener('click', set(() => (s.decorations = [...(s.decorations ?? []), make()])));
    return b;
  };
  return h(
    'div',
    {},
    ...list,
    h(
      'div',
      { class: 'row wrap' },
      add('CAGR', () => ({ type: 'cagr', from: 0, to: last })),
      add('Difference', () => ({ type: 'difference', from: 0, to: last })),
      add('Value line', () => ({ type: 'valueLine', value: 0, label: 'Target' })),
    ),
  );
}

// ---------------------------------------------------------------- json

function jsonEditor(spec: ChartSpec, change: (s: ChartSpec) => void): HTMLElement {
  const area = h('textarea', { class: 'json', spellcheck: 'false', 'aria-label': 'Chart spec as JSON' }) as HTMLTextAreaElement;
  area.value = JSON.stringify(spec, null, 2);
  const msg = h('p', { class: 'hint' }, 'Edit the spec directly. The same format is used by the CLI and agents.');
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
  const load = h('button', { class: 'ghost', type: 'button' }, 'Load theme file…');
  load.addEventListener('click', () => file.click());
  file.addEventListener('change', async () => {
    const f = file.files?.[0];
    if (!f) return;
    try {
      await applyTheme(JSON.parse(await f.text()));
    } catch (e) {
      status(`Invalid theme file: ${(e as Error).message}`, true);
    }
  });
  const reset = h('button', { class: 'ghost', type: 'button' }, 'Use company default');
  reset.addEventListener('click', () => void applyTheme(state.company));
  const sample = PRESETS[0].spec;
  const preview = h('div', { class: 'preview' });
  preview.innerHTML = toSvg(layout(sample, t));
  return h(
    'section',
    {},
    h('h2', {}, 'Theme'),
    h('p', { class: 'muted' }, `${t.name} · ${t.font.family} ${t.font.size}pt`),
    dots,
    preview,
    h('div', { class: 'row wrap' }, load, reset, file),
    h('p', { class: 'hint' }, 'Themes are JSON files with fonts, palette and number format. Applying one redraws every DATUM chart in this deck.'),
  );
}

async function applyTheme(theme: DeepPartial<Theme>): Promise<void> {
  state.theme = theme;
  if (state.office) {
    status('Applying theme to all charts…');
    await saveDeckTheme(theme);
    state.deckHasTheme = true;
    const n = await rerenderAll(theme);
    status(`Theme applied to ${n} chart${n === 1 ? '' : 's'}.`);
  } else status('Theme applied.');
  show('theme');
}

// ---------------------------------------------------------------- widgets

function field(label: string, control: HTMLElement): HTMLElement {
  return h('div', { class: 'field' }, h('label', {}, label), control);
}

function segmented<T extends string>(options: Array<[T, string]>, value: T, onPick: (v: T) => void): HTMLElement {
  return h(
    'div',
    { class: 'segmented', role: 'radiogroup' },
    ...options.map(([v, label]) => {
      const b = h('button', { type: 'button', role: 'radio', 'aria-checked': String(v === value), class: v === value ? 'on' : '' }, label);
      b.addEventListener('click', () => onPick(v));
      return b;
    }),
  );
}

function toggle(label: string, on: boolean, onToggle: (v: boolean) => void): HTMLElement {
  const b = h('button', { type: 'button', role: 'switch', 'aria-checked': String(on), class: `chip${on ? ' on' : ''}` }, label);
  b.addEventListener('click', () => onToggle(!on));
  return b;
}

function small(placeholder: string, value: string, onInput: (v: string) => void): HTMLElement {
  const el = h('input', { class: 'small', placeholder, value, 'aria-label': placeholder }) as HTMLInputElement;
  el.addEventListener('change', () => onInput(el.value));
  return el;
}

function stepper(value: number, onSet: (v: number) => void): HTMLElement {
  const minus = h('button', { class: 'ghost icon', type: 'button', title: 'Fewer decimals' }, '−');
  const plus = h('button', { class: 'ghost icon', type: 'button', title: 'More decimals' }, '+');
  minus.addEventListener('click', () => onSet(Math.max(0, value - 1)));
  plus.addEventListener('click', () => onSet(Math.min(6, value + 1)));
  return h('div', { class: 'stepper', title: 'Decimal places' }, minus, h('span', {}, value ? `0.${'0'.repeat(value)}` : '0'), plus);
}

function swatches(theme: Theme, current: string, onPick: (key: string) => void): HTMLElement {
  return h(
    'div',
    { class: 'row swatches' },
    ...theme.palette.map((c, i) => {
      const b = h('button', { type: 'button', class: `dot${c.toUpperCase() === current ? ' on' : ''}`, style: `background:${c}`, title: `accent${i + 1}` });
      b.addEventListener('click', () => onPick(`accent${i + 1}`));
      return b;
    }),
  );
}

function cap(s: string): string {
  return s.charAt(0).toUpperCase() + s.slice(1);
}

void init();
