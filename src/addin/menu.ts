/**
 * Element menus: click (or right-click) any part of the chart preview and
 * change it right there, as with think-cell's context menus: a bar's colour
 * and value, the number format of the labels, the legend's position, axis
 * titles, an annotation's range. The renderer marks every element with its
 * role (svg.ts), so the menu knows what was clicked.
 */
import { elementKeys, layout } from '../charts/index.ts';
import { resolveColor } from '../core/theme.ts';
import type { Axes, ChartSpec, ElementRole, ElementStyle, LegendPosition, PointRef, Theme } from '../core/types.ts';
import { editableNumber } from '../core/locale.ts';
import { parseNumber } from '../data/table.ts';
import {
  addDecoration,
  axesOf,
  canAnnotate,
  canBreak,
  canCombine,
  canLog,
  canNameSeries,
  canSecondary,
  canShowShares,
  canStep,
  canTotal,
  canValueLine,
  cutBar,
  hasAxes,
  hasValueAxis,
  legendKind,
  setHidden,
  sharesOnly,
  toggleLegend,
} from './edits.ts';
import { labelsShow } from '../charts/common.ts';
import { breakControls, contentChoice, lineStyleControls, patchLineStyle, rangeControls, SCALES, seriesLineStyle, setPointColor, setScale, setShow } from './format.ts';
import { button, h, nudge, segmented, select, stepper, swatches, textInput, toggle } from './ui.ts';

/** What was clicked in the preview. */
export interface Target {
  /** `point`: a bar, segment, slice, marker, line or area; `chart`: the background. */
  role: ElementRole | 'point' | 'chart';
  ref?: PointRef;
  index?: number;
}

/**
 * Reads what was clicked from the preview's SVG.
 *
 * Args:
 *   el: The clicked element.
 *
 * Returns:
 *   The element's target; the chart itself for the background.
 */
export function targetOf(el: Element | null): Target {
  const hit = el?.closest('[data-role],[data-s]');
  if (!hit) return { role: 'chart' };
  const num = (a: string) => (hit.hasAttribute(a) ? Number(hit.getAttribute(a)) : undefined);
  const [s, p] = [num('data-s'), num('data-p')];
  return {
    role: (hit.getAttribute('data-role') as ElementRole | null) ?? 'point',
    ref: s !== undefined && p !== undefined ? { s, p } : undefined,
    index: num('data-i'),
  };
}

/** Applies an edit to a copy of the chart; `done` closes the menu (e.g. after removing the element). */
type Edit = (fn: (s: ChartSpec) => void, done?: boolean) => void;

/** A menu's heading and controls. */
export interface Menu {
  title: string;
  body: HTMLElement[];
}

/** What menus can do beyond the chart itself. */
export interface MenuActions {
  /** Makes a look the default for every chart (this presentation and new ones). */
  makeDefault?: (role: ElementRole, style: ElementStyle) => void;
  /** Starts a step arrow here; the next click in the preview picks where it goes. */
  startStep?: (from: PointRef) => void;
}

/**
 * Builds the menu for a clicked element.
 *
 * Args:
 *   spec: Current chart (not mutated).
 *   target: What was clicked.
 *   theme: Resolved theme, for colours and defaults.
 *   change: Receives the changed chart, and whether the menu should close.
 *
 * Returns:
 *   The menu.
 */
export function elementMenu(spec: ChartSpec, target: Target, theme: Theme, change: (s: ChartSpec, done: boolean) => void, actions: MenuActions = {}): Menu {
  const edit: Edit = (fn, done = false) => {
    const s = structuredClone(spec);
    fn(s);
    change(s, done);
  };
  const menu = baseMenu(spec, target, theme, edit, actions);
  const kind = LOOKS[target.role as ElementRole];
  if (kind) menu.body.push(...lookSection(spec, theme, target, kind, edit, actions));
  return menu;
}

function baseMenu(spec: ChartSpec, target: Target, theme: Theme, edit: Edit, actions: MenuActions): Menu {
  const { role, ref, index } = target;
  if (role === 'point' && ref) return pointMenu(spec, ref, theme, edit, actions);
  if (role === 'label' && ref && spec.type !== 'pie' && spec.type !== 'waterfall') return labelsMenu(spec, theme, edit, false, ref);
  if (role === 'label') return labelsMenu(spec, theme, edit, false, ref);
  if (role === 'total') return labelsMenu(spec, theme, edit, true, undefined, index);
  if (role === 'value-axis' && index === 1) return secondaryMenu(spec, edit);
  if (role === 'value-axis' || role === 'gridline') return valueAxisMenu(spec, theme, edit);
  if (role === 'category-axis' || role === 'baseline') return categoryAxisMenu(spec, edit, role === 'category-axis' ? index : undefined);
  if (role === 'legend') return legendMenu(spec, edit);
  if (role === 'title' || role === 'subtitle' || role === 'note') return textMenu(spec, role, edit);
  if (role === 'axis-title' && index === 2) return secondaryMenu(spec, edit);
  if (role === 'axis-title') return axisTitleMenu(spec, index ?? 0, edit);
  if (role === 'decoration' && index !== undefined && spec.decorations?.[index]) return decorationMenu(spec, index, edit);
  if (role === 'connector') return { title: 'Connectors', body: [] };
  if (role === 'center') return centreMenu(spec, edit);
  return chartMenu(spec, edit);
}

/** Elements with a look of their own: their lines or their text. */
const LOOKS: Partial<Record<ElementRole, 'line' | 'text'>> = {
  gridline: 'line',
  baseline: 'line',
  connector: 'line',
  decoration: 'line',
  'value-axis': 'text',
  'category-axis': 'text',
  legend: 'text',
  title: 'text',
  subtitle: 'text',
  note: 'text',
  'axis-title': 'text',
  label: 'text',
  total: 'text',
  center: 'text',
};

/** Whether the look applies to every element of its kind, to its series' or to the clicked one (kept while the menu is redrawn). */
const scopes = new Map<string, 'all' | 'series' | 'one'>();

/** Sets what a menu's looks change for one kind of element, e.g. a series' labels after they were selected on the slide. */
export function setScope(role: string, scope: 'all' | 'series' | 'one'): void {
  scopes.set(role, scope);
}

/**
 * Line or text controls for an element: width and pattern, or size and bold,
 * and a colour; then "Use as default" and "Reset".
 */
function lookSection(spec: ChartSpec, theme: Theme, target: Target, kind: 'line' | 'text', edit: Edit, actions: MenuActions): HTMLElement[] {
  const role = target.role as ElementRole;
  const keys = elementKeys({ role, ref: target.ref, index: target.index });
  const chosen = keys.length > 1 ? (scopes.get(role) ?? 'all') : 'all';
  const scopeOf = chosen === 'series' && keys.length < 3 ? 'all' : chosen;
  const one = scopeOf === 'one';
  const key = one ? keys[keys.length - 1] : scopeOf === 'series' ? keys[1] : role;
  const now = currentLook(spec, theme, keys[keys.length - 1], role);
  const own = spec.style?.elements?.[key];
  const set = (patch: ElementStyle) =>
    edit((s) => {
      s.style ??= {};
      s.style.elements ??= {};
      s.style.elements[key] = { ...s.style.elements[key], ...patch };
    });
  const rows: HTMLElement[] = [h('div', { class: 'menu-sep' })];
  if (kind === 'line') {
    rows.push(
      row('Line', lineStyleControls(now.width ?? 0.75, now.dash ?? 'solid', (v) => set({ width: v }), (v) => set({ dash: v }))),
      row('Colour', swatches(theme, now.color ?? theme.colors.axis, (k) => set({ color: k }), ['axis', 'grid', 'muted'])),
    );
  } else {
    const bold = h('button', { type: 'button', class: `chip${now.bold ? ' on' : ''}`, title: 'Bold', 'aria-pressed': String(Boolean(now.bold)) }, h('b', {}, 'B'));
    bold.addEventListener('click', () => set({ bold: !now.bold }));
    rows.push(
      row('Text', h('div', { class: 'row' }, nudge(now.size ?? theme.font.size, 1, 5, 40, ' pt', (v) => set({ size: v }), 'Text size'), bold)),
      row('Colour', swatches(theme, now.color ?? theme.font.color, (k) => set({ color: k }), ['muted'])),
    );
  }
  const choices: Array<['all' | 'series' | 'one', string]> = keys.length > 2 ? [['all', 'All'], ['series', 'This series'], ['one', 'This one']] : [['all', 'All'], ['one', 'This one']];
  const scope =
    keys.length > 1 &&
    segmented(choices, scopeOf, (v) => {
      scopes.set(role, v);
      edit(() => undefined);
    });
  const makeDefault =
    scopeOf === 'all' && own && actions.makeDefault && button('Use as default', () => actions.makeDefault!(role, own), 'ghost', 'Use this look for every chart, here and in new presentations');
  const reset =
    own &&
    button('Reset', () =>
      edit((s) => {
        delete s.style!.elements![key];
      }),
    );
  // Delete the element (one, or all of its kind): think-cell's select and Delete.
  const hide = button(
    one ? 'Hide this one' : scopeOf === 'series' ? 'Hide for this series' : 'Hide',
    () => edit((s) => setHidden(s, key, true), true),
    'ghost',
    one ? 'Leave out just this element' : scopeOf === 'series' ? "Leave out this series' elements of this kind" : 'Leave out every element of this kind',
  );
  rows.push(chips(scope || null, hide, makeDefault || null, reset || null));
  return rows;
}

/** How an element looks now (its first drawn node with that key). */
export function currentLook(spec: ChartSpec, theme: Theme, key: string, role: ElementRole): ElementStyle {
  try {
    const nodes = layout(spec, theme).nodes;
    const n = nodes.find((x) => elementKeys(x).includes(key)) ?? nodes.find((x) => x.role === role);
    if (n?.kind === 'line' || (n?.kind === 'path' && !n.closed && n.stroke)) return { color: n.stroke, width: n.width, dash: n.dash === 'dot' ? 'dot' : n.dash ? 'dash' : 'solid' };
    if (n?.kind === 'text') return { color: n.color, size: n.size, bold: Boolean(n.bold) };
  } catch {
    // An invalid chart shows the defaults.
  }
  return {};
}

const row = (label: string, ...controls: HTMLElement[]) => h('div', { class: 'menu-row' }, h('span', { class: 'menu-label' }, label), ...controls);
const chips = (...items: Array<HTMLElement | null | false | undefined | ''>) => h('div', { class: 'row wrap' }, ...items.filter((x): x is HTMLElement => Boolean(x)));
const clean = (v: string) => v.trim() || undefined;

function pointMenu(spec: ChartSpec, ref: PointRef, theme: Theme, edit: Edit, actions: MenuActions): Menu {
  const se = spec.series?.[ref.s];
  if (!se) return chartMenu(spec, edit);
  const whole = ref.p < 0;
  const pie = spec.type === 'pie';
  const waterfall = spec.type === 'waterfall';
  const cat = spec.categories?.[ref.p] ?? '';
  const body: HTMLElement[] = [];
  if (!whole) {
    const own = se.pointColors?.[ref.p];
    const current = resolveColor(theme, own ?? (pie ? undefined : se.color), pie ? ref.p : ref.s);
    const name = pie ? 'Slice' : waterfall ? 'Bar' : spec.type === 'line' || spec.type === 'area' ? 'Point' : 'This bar';
    body.push(row(name, swatches(theme, current, (k) => edit((s) => setPointColor(s, ref, k)), ['positive', 'negative', 'total', 'muted'])));
    if (own) body.push(chips(button('Reset colour', () => edit((s) => setPointColor(s, ref, null)))));
  }
  if (!pie && !waterfall) {
    body.push(row(whole ? 'Colour' : 'Series', swatches(theme, resolveColor(theme, se.color, ref.s), (k) => edit((s) => (s.series![ref.s].color = k)))));
  }
  // A line: its width and pattern.
  if (spec.type === 'line' || se.type === 'line') body.push(row('Line', seriesLineStyle(spec, se, theme, (p) => edit((s) => patchLineStyle(s.series![ref.s], p)))));
  const v = whole ? undefined : se.values[ref.p];
  if (!whole && v !== '=') {
    const dec = theme.number.decimal;
    body.push(row('Value', textInput('Value', typeof v === 'number' ? editableNumber(v, dec) : '', (x) => edit((s) => (s.series![ref.s].values[ref.p] = parseNumber(x, dec))))));
  }
  body.push(
    chips(
      toggle('Labels', spec.labels?.values !== false, (on) => edit((s) => (s.labels = { ...s.labels, values: on }))),
      canCombine(spec) && toggle('As line', se.type === 'line', (on) => edit((s) => (s.series![ref.s].type = on ? 'line' : undefined)), 'Draw this series as a line over the columns'),
      canSecondary(spec, ref.s) &&
        toggle('Right axis', se.axis === 'secondary', (on) => edit((s) => (s.series![ref.s].axis = on ? 'secondary' : undefined)), 'Measure this series on a second axis at the right'),
    ),
  );
  const brackets = canAnnotate(spec) && (spec.categories?.length ?? 0) > 1;
  const cut = !whole && canBreak(spec) && cutBar(structuredClone(spec), ref);
  if (!whole && (brackets || canValueLine(spec) || cut)) {
    body.push(
      chips(
        brackets && button('+ CAGR', () => edit((s) => addDecoration(s, 'cagr', ref.p), true), 'ghost', 'Growth rate from this column to the last'),
        brackets && button('+ Difference', () => edit((s) => addDecoration(s, 'difference', ref.p), true), 'ghost', 'Difference from this column to the last'),
        canStep(spec) && actions.startStep && button('+ Step', () => actions.startStep!(ref), 'ghost', 'Arrow from this bar or segment to another: click it next'),
        canValueLine(spec) && button('+ Line here', () => edit((s) => addDecoration(s, 'valueLine', ref.p, ref.s), true), 'ghost', 'Dashed line at this value'),
        cut && button('Cut this bar', () => edit((s) => cutBar(s, ref), true), 'ghost', 'Shorten this bar with an axis break, so the others get the room'),
      ),
    );
  }
  return { title: whole ? se.name : pie || waterfall ? cat : `${se.name} · ${cat}`, body };
}

function labelsMenu(spec: ChartSpec, theme: Theme, edit: Edit, totals: boolean, ref?: PointRef, index?: number): Menu {
  const l = spec.labels ?? {};
  const labels = (fn: (l: NonNullable<ChartSpec['labels']>) => void) => edit((s) => fn((s.labels ??= {})));
  const decimals = stepper(l.decimals ?? theme.number.decimals, (v) => labels((x) => (x.decimals = v)));
  // Shares only: the number format is just their decimals.
  const body =
    !totals && sharesOnly(spec)
      ? [row('Decimals', decimals)]
      : [
          row(
            'Format',
            h(
              'div',
              { class: 'row' },
              textInput('Prefix', l.prefix ?? '', (v) => labels((x) => (x.prefix = v || undefined))),
              decimals,
              textInput('Suffix', l.suffix ?? '', (v) => labels((x) => (x.suffix = v || undefined))),
            ),
          ),
          row('Divide by', select(SCALES.map(([k, name]) => [k, name] as [string, string]), l.scale ?? 'none', (k) => labels((x) => setScale(x, k)), 'Divide by')),
          spec.type !== 'mekko' && row('Negative', segmented([['minus', '−5'], ['parentheses', '(5)']], l.negative ?? 'minus', (v) => labels((x) => (x.negative = v === 'minus' ? undefined : v)))),
        ].filter((x): x is HTMLElement => !!x);
  if (canShowShares(spec)) {
    body.push(
      totals
        ? row('Show', contentChoice(l.totalsShow ?? 'value', (v) => labels((x) => (x.totalsShow = v === 'value' ? undefined : v)), 'totals'))
        : row('Show', contentChoice(labelsShow(spec), (v) => labels((x) => setShow(x, v)), 'labels')),
    );
  }
  const se = ref ? spec.series?.[ref.s] : undefined;
  const v = se && ref ? se.values[ref.p] : undefined;
  if (se && ref && typeof v === 'number') {
    const dec = theme.number.decimal;
    body.unshift(row('Value', textInput('Value', editableNumber(v, dec), (x) => edit((s) => (s.series![ref.s].values[ref.p] = parseNumber(x, dec))))));
  }
  const one = totals ? (index !== undefined ? `total:${index}` : '') : ref ? `label:${ref.s}:${ref.p}` : '';
  const role = totals ? 'total' : 'label';
  const hiddenOnes = Object.entries(spec.style?.elements ?? {}).filter(([k, v]) => v.hidden && k.startsWith(`${role}:`));
  body.push(
    chips(
      one && button(totals ? 'Hide this total' : 'Hide this label', () => edit((s) => setHidden(s, one, true), true), 'ghost', 'Leave out just this one'),
      button(totals ? 'Hide totals' : 'Hide labels', () => labels((x) => (totals ? (x.totals = false) : (x.values = false))), 'ghost'),
      hiddenOnes.length > 0 && button(`Show ${hiddenOnes.length} hidden`, () => edit((s) => hiddenOnes.forEach(([k]) => setHidden(s, k, false))), 'ghost'),
    ),
  );
  return { title: totals ? 'Totals' : 'Value labels', body };
}

function valueAxisMenu(spec: ChartSpec, theme: Theme, edit: Edit): Menu {
  const a = axesOf(structuredClone(spec));
  const axis = (fn: (a: ReturnType<typeof axesOf>) => void) => edit((s) => fn(axesOf(s)));
  return {
    title: 'Value axis',
    body: [
      chips(toggle('Axis', !!a.value, (on) => axis((x) => (x.value = on))), toggle('Gridlines', !!a.gridlines, (on) => axis((x) => (x.gridlines = on)))),
      row('Title', textInput('e.g. EUR m', a.title ?? '', (v) => axis((x) => (x.title = clean(v))), 'wide')),
      // 100% charts always run from 0 to 100%.
      spec.variant !== 'percent' && row('Range', rangeControls(spec, theme, (k, v) => axis((x) => (x[k] = v)))),
      canLog(spec) && row('Scale', segmented([['linear', 'Linear'], ['log', 'Log']], a.scale ?? 'linear', (v) => axis((x) => (x.scale = v === 'log' ? 'log' : undefined)))),
      // Leave out a range of values; or click a very tall bar and choose "Cut this bar".
      canBreak(spec) && a.scale !== 'log' && row('Break', breakControls(spec, theme, (b) => axis((x) => (x.break = b)))),
    ].filter((x): x is HTMLElement => !!x),
  };
}

/** The axis at the right, for series measured on it. */
function secondaryMenu(spec: ChartSpec, edit: Edit): Menu {
  const a = axesOf(structuredClone(spec));
  const axis = (fn: (a: Axes) => void) => edit((s) => fn(axesOf(s)));
  return {
    title: 'Right axis',
    body: [
      chips(toggle('Axis labels', !!a.value, (on) => axis((x) => (x.value = on)), 'Tick labels on both value axes')),
      row('Title', textInput('e.g. Margin %', a.secondaryTitle ?? '', (v) => axis((x) => (x.secondaryTitle = clean(v))), 'wide')),
      chips(
        button('Move series back', () => edit((s) => s.series!.forEach((x) => (x.axis = undefined)), true), 'ghost', 'Measure every series on the left axis again'),
      ),
    ],
  };
}

function categoryAxisMenu(spec: ChartSpec, edit: Edit, index?: number): Menu {
  const a = axesOf(structuredClone(spec));
  const axis = (fn: (a: ReturnType<typeof axesOf>) => void) => edit((s) => fn(axesOf(s)));
  const body: HTMLElement[] = [];
  const cat = index !== undefined && spec.type !== 'mekko' ? spec.categories?.[index] : undefined;
  if (cat !== undefined) body.push(row('Label', textInput('Category', cat, (v) => edit((s) => (s.categories![index!] = v.trim() || cat)), 'wide')));
  body.push(
    chips(toggle('Labels', a.categories !== false, (on) => axis((x) => (x.categories = on))), toggle('Baseline', a.line !== false, (on) => axis((x) => (x.line = on)))),
    row('Title', textInput('e.g. Fiscal year', a.categoryTitle ?? '', (v) => axis((x) => (x.categoryTitle = clean(v))), 'wide')),
  );
  return { title: 'Category axis', body };
}

function legendMenu(spec: ChartSpec, edit: Edit): Menu {
  return { title: 'Legend', body: legendControls(spec, (fn, done) => edit(fn, done)) };
}

/** Legend positions offered for a chart. */
export function legendOptions(spec: ChartSpec): Array<[LegendPosition, string]> {
  const out: Array<[LegendPosition, string]> = [['none', 'Off'], ['top', 'Top'], ['bottom', 'Bottom'], ['right', 'Right']];
  if (canNameSeries(spec)) out.push(['series', 'Beside']);
  out.push(['free', 'Free']);
  return out;
}

/**
 * Where the legend goes and how many entries per row: position, then
 * Auto / 1 (a column) / 2 / 3 / 4 (a grid).
 */
export function legendControls(spec: ChartSpec, edit: (fn: (s: ChartSpec) => void, done?: boolean) => void): HTMLElement[] {
  const pos = spec.legend ?? 'bottom';
  const rows: HTMLElement[] = [
    segmented(legendOptions(spec), pos, (v) => edit((s) => (s.legend = v), v === 'none')),
  ];
  if (pos !== 'none' && pos !== 'series') {
    const n = (spec.series?.length ?? 0) || (spec.categories?.length ?? 0);
    const counts = [['', 'Auto'], ...[1, 2, 3, 4].filter((k) => k < n).map((k) => [String(k), k === 1 ? '1 (a column)' : String(k)])] as Array<[string, string]>;
    rows.push(row('Per row', select(counts, String(spec.legendColumns ?? ''), (v) => edit((s) => (s.legendColumns = v ? Number(v) : undefined)), 'Entries per row')));
  }
  const beside = spec.type === 'pie' ? 'Each slice is named next to it.' : 'Series are named beside the last column or line end.';
  rows.push(h('p', { class: 'hint' }, pos === 'series' ? beside : pos === 'none' ? 'No legend and no names.' : 'Drag the legend (here or on the slide) to place it anywhere.'));
  return rows;
}

const TEXTS = { title: ['Title', 'Chart title'], subtitle: ['Subtitle', 'Unit, e.g. EUR m'], note: ['Footnote', 'Source: …'] } as const;

function textMenu(spec: ChartSpec, key: 'title' | 'subtitle' | 'note', edit: Edit): Menu {
  const [title, hint] = TEXTS[key];
  return {
    title,
    body: [textInput(hint, spec[key] ?? '', (v) => edit((s) => (s[key] = clean(v))), 'wide'), chips(button('Remove', () => edit((s) => (s[key] = undefined), true)))],
  };
}

/** The middle of a pie or doughnut: the total and a text of one's own. */
function centreMenu(spec: ChartSpec, edit: Edit): Menu {
  return {
    title: 'Centre',
    body: [
      chips(toggle('Total', !!spec.labels?.totals, (on) => edit((s) => (s.labels = { ...s.labels, totals: on })), 'The sum of all slices')),
      ...(spec.labels?.totals
        ? [row('Shows', contentChoice(spec.labels.totalsShow ?? 'value', (v) => edit((s) => (s.labels = { ...s.labels, totalsShow: v === 'value' ? undefined : v })), 'totals'))]
        : []),
      row('Text', textInput('e.g. Revenue 2025', spec.center ?? '', (v) => edit((s) => (s.center = clean(v))), 'wide')),
      chips(button('Clear', () => edit((s) => ((s.center = undefined), (s.labels = { ...s.labels, totals: false })), true), 'ghost', 'Leave the middle empty')),
    ],
  };
}

function axisTitleMenu(spec: ChartSpec, index: number, edit: Edit): Menu {
  const key = index === 0 ? 'title' : 'categoryTitle';
  const a = axesOf(structuredClone(spec));
  return {
    title: index === 0 ? 'Value axis title' : 'Category axis title',
    body: [
      textInput('Axis title', a[key] ?? '', (v) => edit((s) => (axesOf(s)[key] = clean(v))), 'wide'),
      chips(button('Remove', () => edit((s) => (axesOf(s)[key] = undefined), true))),
    ],
  };
}

function decorationMenu(spec: ChartSpec, index: number, edit: Edit): Menu {
  const d = spec.decorations![index];
  const cats = spec.categories ?? [];
  const set = (fn: (d: NonNullable<ChartSpec['decorations']>[number]) => void) => edit((s) => fn(s.decorations![index]));
  const pick = (value: number, onPick: (v: number) => void) => select(cats.map((c, i) => [String(i), c] as [string, string]), String(value), (v) => onPick(Number(v)));
  const remove = chips(button('Remove', () => edit((s) => (s.decorations = s.decorations!.filter((_, i) => i !== index)), true)));
  if (d.type === 'valueLine') {
    return {
      title: 'Value line',
      body: [
        row('Value', textInput('Value', String(d.value), (v) => set((x) => x.type === 'valueLine' && (x.value = parseNumber(v) ?? 0)))),
        row('Label', textInput('Label', d.label ?? '', (v) => set((x) => x.type === 'valueLine' && (x.label = clean(v))), 'wide')),
        remove,
      ],
    };
  }
  const from = pick(d.from, (v) => set((x) => x.type !== 'valueLine' && (x.from = v)));
  const to = pick(d.to, (v) => set((x) => x.type !== 'valueLine' && (x.to = v)));
  if (d.type === 'step') {
    const names = [['', 'Whole column'], ...(spec.series ?? []).map((x, i) => [String(i), x.name])] as Array<[string, string]>;
    const series = (k: 'fromSeries' | 'toSeries') =>
      spec.type === 'waterfall' ? '' : select(names, String(d[k] ?? ''), (v) => set((x) => x.type === 'step' && (x[k] = v === '' ? undefined : Number(v))), 'Series');
    return {
      title: 'Step',
      body: [row('From', h('div', { class: 'row wrap' }, from, series('fromSeries'))), row('To', h('div', { class: 'row wrap' }, to, series('toSeries'))), remove],
    };
  }
  return { title: d.type === 'cagr' ? 'CAGR' : 'Difference', body: [row('From', h('div', { class: 'row' }, from, h('span', { class: 'muted' }, 'to'), to)), remove] };
}

function chartMenu(spec: ChartSpec, edit: Edit): Menu {
  const a = axesOf(structuredClone(spec));
  const axis = (fn: (a: ReturnType<typeof axesOf>) => void) => edit((s) => fn(axesOf(s)));
  const gantt = spec.type === 'gantt';
  const body = [
    row('Title', textInput('Chart title', spec.title ?? '', (v) => edit((s) => (s.title = clean(v))), 'wide')),
    row('Subtitle', textInput('Unit, e.g. EUR m', spec.subtitle ?? '', (v) => edit((s) => (s.subtitle = clean(v))), 'wide')),
    chips(
      legendKind(spec) !== 'none' && toggle('Legend', spec.legend !== 'none', () => edit(toggleLegend)),
      !gantt && toggle('Labels', spec.labels?.values !== false, (on) => edit((s) => (s.labels = { ...s.labels, values: on }))),
      canTotal(spec) && toggle(spec.type === 'pie' ? 'Total' : 'Totals', !!spec.labels?.totals, (on) => edit((s) => (s.labels = { ...s.labels, totals: on }))),
      hasValueAxis(spec) && toggle('Value axis', !!a.value, (on) => axis((x) => (x.value = on))),
      hasValueAxis(spec) && toggle('Gridlines', !!a.gridlines, (on) => axis((x) => (x.gridlines = on))),
    ),
  ];
  const adds = [
    canAnnotate(spec) && (spec.categories?.length ?? 0) > 1 && button('+ CAGR', () => edit((s) => addDecoration(s, 'cagr'), true)),
    canAnnotate(spec) && (spec.categories?.length ?? 0) > 1 && button('+ Difference', () => edit((s) => addDecoration(s, 'difference'), true)),
    canValueLine(spec) && button('+ Value line', () => edit((s) => addDecoration(s, 'valueLine'), true)),
    hasAxes(spec) && !a.title && !a.categoryTitle && button('+ Axis titles', () => axis((x) => ((x.title = 'Value'), (x.categoryTitle = 'Category'))), 'ghost', 'Click a title in the preview to change it'),
    !spec.note && button('+ Footnote', () => edit((s) => (s.note = 'Source: '))),
  ];
  if (adds.some(Boolean)) body.push(chips(...adds));
  return { title: 'Chart', body };
}
