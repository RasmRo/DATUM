/**
 * Format tab: titles, labels and number format, axes, legend, colours and
 * annotations, all without touching JSON. The chart type is picked above the
 * preview (`CHOICES`).
 */
import { SCALES as DIVISORS } from '../core/format.ts';
import { editableNumber } from '../core/locale.ts';
import { normalizeSpec } from '../core/spec.ts';
import { resolveColor } from '../core/theme.ts';
import type { Axes, ChartSpec, Decoration, ElementRole, ElementStyle, LabelContent, Labels, MarkerShape, PointRef, Series, Theme, Variant } from '../core/types.ts';
import { usesSecondary } from '../core/spec.ts';
import { parseNumber } from '../data/table.ts';
import { labelsShow } from '../charts/common.ts';
import { layout } from '../charts/index.ts';
import { addBreak, addDecoration, addStep, axesOf, canAnnotate, canBreak, canLog, canShowShares, canStep, canTotal, canValueLine, legendKind, sharesOnly } from './edits.ts';
import { currentLook, legendControls } from './menu.ts';
import { PRESETS } from './presets.ts';
import { button, field, group, h, nudge, segmented, select, stepper, swatches, textInput, toggle } from './ui.ts';

type Change = (s: ChartSpec) => void;

/** Number scales: key, label and the suffix that usually goes with it. */
export const SCALES: Array<[NonNullable<Labels['scale']>, string, string]> = [
  ['none', 'None', ''],
  ['thousands', 'Thousands', 'k'],
  ['millions', 'Millions', 'm'],
  ['billions', 'Billions', 'bn'],
];

/** The type key: `column` or `bar` (both `type: "bar"`), else the type. */
function typeKey(s: ChartSpec): string {
  return s.type === 'bar' && s.orientation === 'horizontal' ? 'bar' : s.type === 'bar' ? 'column' : s.type;
}

/** A chart type with its layout, as offered by the type picker. */
export interface Choice {
  key: string;
  label: string;
  /** Heading the choice is listed under. */
  group: string;
  /** Type key: `column`, `bar` (horizontal), `line`, `area`, `waterfall`, `mekko`, `pie` or `gantt`. */
  base: string;
  variant?: Variant;
}

/** Every chart type and layout, in the order the type picker lists them. */
export const CHOICES: Choice[] = [
  { key: 'stacked', label: 'Stacked', group: 'Column', base: 'column', variant: 'stacked' },
  { key: 'clustered', label: 'Clustered', group: 'Column', base: 'column', variant: 'clustered' },
  { key: 'percent', label: '100%', group: 'Column', base: 'column', variant: 'percent' },
  { key: 'bar', label: 'Clustered', group: 'Bar', base: 'bar', variant: 'clustered' },
  { key: 'bar-stacked', label: 'Stacked', group: 'Bar', base: 'bar', variant: 'stacked' },
  { key: 'bar-percent', label: '100%', group: 'Bar', base: 'bar', variant: 'percent' },
  { key: 'line', label: 'Line', group: 'Line and area', base: 'line' },
  { key: 'area', label: 'Area', group: 'Line and area', base: 'area', variant: 'stacked' },
  { key: 'area-percent', label: 'Area 100%', group: 'Line and area', base: 'area', variant: 'percent' },
  { key: 'waterfall', label: 'Waterfall', group: 'More', base: 'waterfall' },
  { key: 'mekko', label: 'Mekko 100%', group: 'More', base: 'mekko', variant: 'percent' },
  { key: 'mekko-units', label: 'Mekko', group: 'More', base: 'mekko', variant: 'stacked' },
  { key: 'pie', label: 'Pie', group: 'More', base: 'pie', variant: 'pie' },
  { key: 'doughnut', label: 'Doughnut', group: 'More', base: 'pie', variant: 'doughnut' },
  { key: 'gantt', label: 'Gantt', group: 'More', base: 'gantt' },
];

/** The picker entry for a (normalised) chart. */
export function choiceOf(s: ChartSpec): Choice {
  const base = typeKey(s);
  return CHOICES.find((c) => c.base === base && (!c.variant || c.variant === s.variant)) ?? CHOICES.find((c) => c.base === base) ?? CHOICES[0];
}

/**
 * Changes a chart's type and layout, keeping what fits (see `switchType`).
 *
 * Args:
 *   spec: Current spec.
 *   key: `Choice.key`.
 *
 * Returns:
 *   The converted, normalised spec.
 */
export function choose(spec: ChartSpec, key: string): ChartSpec {
  const c = CHOICES.find((x) => x.key === key) ?? CHOICES[0];
  const next = typeKey(spec) === c.base ? structuredClone(spec) : switchType(spec, c.base);
  // Another layout gets its own default for totals (stacked: on, 100%: off).
  if (c.variant && next.variant !== c.variant && next.labels) delete next.labels.totals;
  if (c.variant) next.variant = c.variant;
  if (next.type === 'mekko' && next.variant === 'stacked' && !next.widths) next.widths = (next.categories ?? []).map(() => 1);
  return normalizeSpec(next);
}

/**
 * Sets the number scale and suggests its suffix (`m` for millions) unless the
 * user typed their own.
 *
 * Args:
 *   labels: Label options, mutated.
 *   key: Scale key from `SCALES`.
 */
export function setScale(labels: Labels, key: string): void {
  const old = SCALES.find(([k]) => k === (labels.scale ?? 'none'))![2];
  labels.scale = key === 'none' ? undefined : (key as Labels['scale']);
  if (!labels.suffix || labels.suffix === old) labels.suffix = SCALES.find(([k]) => k === key)?.[2] || undefined;
}

/** Series set aside when switching to a one-series type, per chart id, so switching back restores them. */
const stash = new Map<string, Series[]>();

/**
 * Converts a chart to another type, keeping as much as fits: data, titles,
 * number format and colours.
 *
 * Args:
 *   spec: Current spec.
 *   key: Type key (see `Choice.base`).
 *
 * Returns:
 *   The converted, normalised spec. Pie and waterfall show the first series;
 *   the others come back when switching to a multi-series type again. Gantt
 *   uses sample tasks because its data has another shape.
 */
export function switchType(spec: ChartSpec, key: string): ChartSpec {
  const type = (key === 'column' ? 'bar' : key) as ChartSpec['type'];
  const keep = { id: spec.id, title: spec.title, subtitle: spec.subtitle, note: spec.note, frame: spec.frame, style: spec.style };
  if (type === 'gantt' || spec.type === 'gantt') {
    const sample = PRESETS.find((p) => p.spec.type === type)!.spec;
    return normalizeSpec({ ...structuredClone(sample), ...keep });
  }
  const single = type === 'pie' || type === 'waterfall';
  let all = spec.series!;
  const kept = stash.get(spec.id ?? '');
  if (!single && kept && all.length === 1 && kept.every((k) => k.values.length === all[0].values.length)) all = [...all, ...kept];
  if (single && all.length > 1) stash.set(spec.id ?? '', all.slice(1));
  const series = (single ? all.slice(0, 1) : all).map((s) => ({
    ...s,
    values: s.values.map((v) => (v === '=' && type !== 'waterfall' ? null : v)),
  }));
  // Drop the totals choice so the new type gets its own default.
  const { totals: _, ...labels } = spec.labels ?? {};
  const next: ChartSpec = {
    ...keep,
    type,
    orientation: key === 'bar' ? 'horizontal' : undefined,
    categories: spec.categories,
    series,
    labels,
    axis: spec.axis,
    data: spec.data,
    decorations: type === 'pie' || type === 'mekko' ? undefined : spec.decorations,
  };
  return normalizeSpec(next);
}

/**
 * Renders the Format tab.
 *
 * Args:
 *   spec: Current spec (not mutated).
 *   theme: Resolved theme, for colour swatches and defaults.
 *   change: Receives an updated copy.
 *
 * Returns:
 *   The tab content.
 */
export function formatControls(spec: ChartSpec, theme: Theme, change: Change, saveDesign?: () => void): HTMLElement {
  const s = structuredClone(spec);
  const set = (fn: () => void) => {
    fn();
    change(structuredClone(s));
  };
  const isGantt = s.type === 'gantt';
  const isPie = s.type === 'pie';
  const parts: HTMLElement[] = [];
  if (saveDesign) {
    parts.push(
      h(
        'div',
        { class: 'row between design' },
        h('span', { class: 'muted' }, 'Like this look?'),
        button('Save as default design', saveDesign, 'secondary', 'New charts of this kind start with this look: labels, legend, axes, colours and element styles'),
      ),
    );
  }

  // Chart: line markers, text size, bar width (the type is picked above the preview).
  const chart: HTMLElement[] = [];
  const chartStyle = (patch: Partial<Theme['chart']>) => set(() => (s.style = { ...s.style, chart: { ...s.style?.chart, ...patch } }));
  if (s.type === 'line' || s.series?.some((x) => x.type === 'line')) {
    const fallback = s.style?.chart?.markerShape ?? theme.chart.markerShape ?? 'circle';
    const shape: MarkerShape = s.markers === false ? 'none' : typeof s.markers === 'string' ? s.markers : fallback;
    const markerSize = s.style?.chart?.marker ?? theme.chart.marker;
    const pick = (m: MarkerShape) =>
      set(() => {
        // The theme's shape isn't stored, so the chart follows a theme change.
        if (m === fallback) delete s.markers;
        else s.markers = m === 'none' ? false : m;
      });
    const controls: HTMLElement[] = [markerChoice(shape, pick)];
    if (shape !== 'none') controls.push(nudge(markerSize, 1, 2, 16, ' pt', (v) => chartStyle({ marker: v }), 'Marker size'));
    chart.push(field('Markers', h('div', { class: 'row wrap' }, ...controls)));
  }
  const size = s.style?.font?.size ?? theme.font.size;
  const sizes = [...new Set([7, 8, 9, 10, 11, 12, 14, 16, 18, size])].sort((x, y) => x - y).map((n) => [String(n), `${n} pt`] as [string, string]);
  chart.push(field('Text size', select(sizes, String(size), (v) => set(() => (s.style = { ...s.style, font: { ...s.style?.font, size: Number(v) } })), 'Text size')));
  if (s.type === 'bar' || s.type === 'waterfall') {
    const gap = s.style?.chart?.gap ?? theme.chart.gap;
    const across = s.orientation === 'horizontal' ? 'bars' : 'columns';
    chart.push(field(`Gap between ${across}`, slider(gap, 0, 0.9, 0.05, (v) => `${Math.round(v * 100)}%`, (v) => chartStyle({ gap: v }), `Gap between ${across}`)));
    if (s.variant === 'clustered' && (s.series?.length ?? 0) > 1) {
      const inner = s.style?.chart?.seriesGap ?? theme.chart.seriesGap ?? 0.04;
      chart.push(field('Gap within a group', slider(inner, 0, 0.6, 0.02, (v) => `${Math.round(v * 100)}%`, (v) => chartStyle({ seriesGap: v }), 'Gap between the bars of one category')));
    }
  }
  if (s.type === 'mekko') {
    const gap = s.style?.chart?.mekkoGap ?? theme.chart.mekkoGap;
    chart.push(field('Gap between columns', slider(gap, 0, 12, 0.5, (v) => `${v} pt`, (v) => chartStyle({ mekkoGap: v }), 'Gap between columns')));
  }
  parts.push(group('Chart', true, ...chart));

  // Titles.
  parts.push(
    group(
      'Title and notes',
      true,
      field('Title', textInput('Chart title', s.title ?? '', (v) => set(() => (s.title = v.trim() || undefined)), 'wide')),
      field('Subtitle', textInput('Unit, e.g. EUR m', s.subtitle ?? '', (v) => set(() => (s.subtitle = v.trim() || undefined)), 'wide')),
      field('Footnote', textInput('Source: …', s.note ?? '', (v) => set(() => (s.note = v.trim() || undefined)), 'wide')),
    ),
  );

  if (!isGantt) parts.push(labelControls(s, theme, set));
  if (!isGantt) parts.push(axisControls(s, theme, set));
  parts.push(colourControls(s, theme, set));
  const lines = lineControls(s, theme, set);
  if (lines) parts.push(lines);
  if (canAnnotate(s) || canValueLine(s) || canTotal(s)) parts.push(group('Annotations', (s.decorations?.length ?? 0) > 0 || Boolean(s.labels?.totals), decorationsEditor(s, set)));
  if (isPie) parts.push(h('p', { class: 'hint' }, 'Pies show the first series.'));
  return h('div', { class: 'format' }, ...parts);
}

function labelControls(s: ChartSpec, theme: Theme, set: (fn: () => void) => void): HTMLElement {
  const labels = (s.labels ??= {});
  const toggles = [toggle('Values', labels.values !== false, (v) => set(() => (labels.values = v)))];
  if (canTotal(s)) toggles.push(totalsToggle(s, set));
  // Value, share in % or both: for the labels, and for the totals when shown.
  const contents = [
    ...(canShowShares(s) && labels.values !== false ? [field('Labels show', contentChoice(labelsShow(s), (v) => set(() => setShow(labels, v)), 'labels'))] : []),
    ...(canShowShares(s) && canTotal(s) && labels.totals
      ? [field(s.type === 'pie' ? 'Centre total shows' : 'Totals show', contentChoice(labels.totalsShow ?? 'value', (v) => set(() => (labels.totalsShow = v === 'value' ? undefined : v)), 'totals'))]
      : []),
  ];
  const centre =
    s.type === 'pie'
      ? [field('Centre text', textInput(s.variant === 'doughnut' ? 'In the hole, e.g. Revenue' : 'In the middle, e.g. Revenue', s.center ?? '', (v) => set(() => (s.center = v.trim() || undefined)), 'wide'))]
      : [];

  const scale = select(
    SCALES.map(([k, label]) => [k, label] as [string, string]),
    labels.scale ?? 'none',
    (k) => set(() => setScale(labels, k)),
    'Scale',
  );
  const decimals = stepper(labels.decimals ?? theme.number.decimals, (v) => set(() => (labels.decimals = v)));
  const show = field('Show', h('div', { class: 'row wrap' }, ...toggles));
  // Shares only (100% charts, pies): the number format is just their decimals.
  if (sharesOnly(s)) return group('Labels and numbers', true, show, ...contents, ...centre, field('Decimals', decimals));
  return group(
    'Labels and numbers',
    true,
    show,
    ...contents,
    ...centre,
    field(
      'Number format',
      h(
        'div',
        { class: 'row wrap' },
        textInput('Prefix', labels.prefix ?? '', (v) => set(() => (labels.prefix = v || undefined))),
        decimals,
        textInput('Suffix', labels.suffix ?? '', (v) => set(() => (labels.suffix = v || undefined))),
      ),
    ),
    field('Divide by', scale),
    // Mekkos and pies count negative numbers as zero.
    ...(s.type === 'mekko' || s.type === 'pie'
      ? []
      : [
          field(
            'Negative numbers',
            segmented(
              [['minus', '−5'], ['parentheses', '(5)']],
              labels.negative ?? 'minus',
              (v) => set(() => (labels.negative = v === 'minus' ? undefined : v)),
            ),
          ),
        ]),
  );
}

function axisControls(s: ChartSpec, theme: Theme, set: (fn: () => void) => void): HTMLElement {
  const kind = legendKind(s);
  const legend = kind === 'placed' ? field('Legend', ...legendControls(s, (fn) => set(() => fn(s)))) : null;
  if (s.type === 'pie') return group('Legend', true, legend!);
  const a = (s.axis ??= {}) as Axes;
  const valueAxis = s.type !== 'mekko';
  const parts = [
    toggle('Category labels', a.categories !== false, (v) => set(() => (a.categories = v))),
    toggle('Baseline', a.line !== false, (v) => set(() => (a.line = v))),
  ];
  if (valueAxis) {
    parts.unshift(
      toggle('Value axis', !!a.value, (v) => set(() => (a.value = v))),
      toggle('Gridlines', !!a.gridlines, (v) => set(() => (a.gridlines = v))),
    );
  }
  const text = (v: string) => v.trim() || undefined;
  const horizontal = s.orientation === 'horizontal';
  return group(
    'Axes and legend',
    true,
    field('Show', h('div', { class: 'row wrap' }, ...parts)),
    field(
      'Axis titles',
      h(
        'div',
        { class: 'row wrap' },
        textInput(horizontal ? 'Categories, e.g. Region' : 'Values, e.g. EUR m', (horizontal ? a.categoryTitle : a.title) ?? '', (v) =>
          set(() => (horizontal ? (a.categoryTitle = text(v)) : (a.title = text(v)))),
        ),
        textInput(horizontal ? 'Values, e.g. EUR m' : 'Categories, e.g. Year', (horizontal ? a.title : a.categoryTitle) ?? '', (v) =>
          set(() => (horizontal ? (a.title = text(v)) : (a.categoryTitle = text(v)))),
        ),
      ),
    ),
    // 100% charts always run from 0 to 100%.
    ...(valueAxis && s.variant !== 'percent' ? [field('Value range', rangeControls(s, theme, (k, v) => set(() => (a[k] = v))))] : []),
    ...(valueAxis && canLog(s) ? [field('Scale', segmented([['linear', 'Linear'], ['log', 'Logarithmic']], a.scale ?? 'linear', (v) => set(() => (a.scale = v === 'log' ? 'log' : undefined))))] : []),
    ...(valueAxis && canBreak(s) && a.scale !== 'log' ? [field('Axis break', breakControls(s, theme, (b) => set(() => (a.break = b))))] : []),
    ...(usesSecondary(s) ? [field('Right axis title', textInput('e.g. Margin %', a.secondaryTitle ?? '', (v) => set(() => (a.secondaryTitle = text(v)))))] : []),
    ...(legend ? [legend] : []),
  );
}

/**
 * Reads and shows value axis numbers as the labels show them: in millions
 * when the labels are in millions, with the presentation's decimal sign.
 */
function axisNumbers(s: ChartSpec, theme: Theme): { show: (v: number | undefined) => string; read: (text: string) => number | null; unit: string } {
  const by = DIVISORS[s.labels?.scale ?? 'none'];
  const dec = theme.number.decimal;
  return {
    show: (v) => (v === undefined ? '' : editableNumber(v / by, dec)),
    read: (text) => {
      const n = parseNumber(text, dec);
      return n === null ? null : Number((n * by).toPrecision(12));
    },
    unit: by === 1 ? '' : ` (${SCALES.find(([k]) => k === s.labels?.scale)?.[1].toLowerCase()})`,
  };
}

/**
 * The value axis' minimum and maximum, typed as the labels show numbers;
 * empty for automatic.
 *
 * Args:
 *   s: The chart.
 *   theme: For the decimal sign.
 *   onSet: Receives `min` or `max` and its value (undefined: automatic).
 */
export function rangeControls(s: ChartSpec, theme: Theme, onSet: (end: 'min' | 'max', v: number | undefined) => void): HTMLElement {
  const a = typeof s.axis === 'object' ? s.axis : {};
  const n = axisNumbers(s, theme);
  const end = (k: 'min' | 'max', hint: string) => textInput(`${hint}: auto${n.unit}`, n.show(a[k]), (v) => onSet(k, v.trim() ? (n.read(v) ?? undefined) : undefined));
  return h('div', { class: 'row' }, end('min', 'Min'), h('span', { class: 'muted' }, 'to'), end('max', 'Max'));
}

/**
 * The axis break: its two ends, typed as the labels show numbers, "Auto" to
 * let DATUM place it (across the tallest column, or below the shortest) and
 * × to remove it. Only a complete break (from below to) reaches the chart;
 * until then a hint says what is missing.
 *
 * Args:
 *   s: The chart.
 *   theme: For the decimal sign.
 *   onSet: Receives the new break (undefined: none).
 */
export function breakControls(s: ChartSpec, theme: Theme, onSet: (b: Axes['break']) => void): HTMLElement {
  const b = typeof s.axis === 'object' ? s.axis.break : undefined;
  const n = axisNumbers(s, theme);
  const hint = h('span', { class: 'hint warn', role: 'status' });
  const take = () => {
    const [f, t] = [from.value.trim(), to.value.trim()];
    if (!f && !t) return onSet(undefined);
    const [x, y] = [n.read(f), n.read(t)];
    if (x === null || y === null) hint.textContent = x === null && f ? 'Type a number in "From".' : y === null && t ? 'Type a number in "To".' : 'Type both ends.';
    else if (!(x < y)) hint.textContent = '"From" must be lower than "To".';
    else onSet({ from: x, to: y });
  };
  const from = textInput(`From${n.unit}`, n.show(b?.from), take);
  const to = textInput(`To${n.unit}`, n.show(b?.to), take);
  const auto = button(
    'Auto',
    () => {
      const next = structuredClone(s);
      if (addBreak(next)) onSet(axesOf(next).break);
      else hint.textContent = 'No break fits: the chart needs positive columns.';
    },
    'ghost',
    'Cut the tallest column short, or start the axis just below the shortest one',
  );
  const remove = b ? button('×', () => onSet(undefined), 'ghost icon', 'Remove the break') : null;
  return h('div', { class: 'row wrap' }, from, h('span', { class: 'muted' }, 'to'), to, auto, ...(remove ? [remove] : []), hint);
}

function colourControls(s: ChartSpec, theme: Theme, set: (fn: () => void) => void): HTMLElement {
  const row = (name: string, current: string, pick: (key: string) => void) =>
    h('div', { class: 'row between series' }, h('span', { class: 'name', title: name }, name), swatches(theme, current, pick));
  let rows: HTMLElement[];
  if (s.type === 'gantt') {
    rows = (s.tasks ?? []).map((t, i) => row(t.name, resolveColor(theme, t.color, i), (k) => set(() => (t.color = k))));
  } else if (s.type === 'pie') {
    const se = s.series![0];
    rows = (s.categories ?? []).map((c, i) =>
      row(c, resolveColor(theme, se.pointColors?.[i] ?? undefined, i), (k) => set(() => setPointColor(s, { s: 0, p: i }, k))),
    );
  } else if (s.type === 'waterfall') {
    rows = [h('p', { class: 'hint' }, 'Up, down and total colours come from the theme. Click a bar in the preview to recolour it.')];
  } else {
    // Column charts can show any series as a line (combination chart).
    const combo = s.type === 'bar' && s.orientation !== 'horizontal' && s.variant !== 'percent' && s.series!.length > 1;
    rows = s.series!.flatMap((se, i) => {
      const r = row(se.name, resolveColor(theme, se.color, i), (k) => set(() => (se.color = k)));
      if (combo) r.insertBefore(toggle('Line', se.type === 'line', (v) => set(() => (se.type = v ? 'line' : undefined)), 'Show this series as a line'), r.lastChild);
      // A line series: its width and pattern under its colour.
      if (s.type !== 'line' && se.type !== 'line') return [r];
      return [r, h('div', { class: 'row series-line' }, seriesLineStyle(s, se, theme, (p) => set(() => patchLineStyle(se, p))))];
    });
    if (combo) rows.push(h('p', { class: 'hint' }, '"Line" draws a series as a line over the columns.'));
  }
  return group('Colours', true, ...rows);
}

/**
 * Width and pattern of a line series (e.g. dashed for a forecast).
 *
 * Args:
 *   s: The chart.
 *   se: The series.
 *   theme: For the default line width.
 *   apply: Receives the change (see `patchLineStyle`).
 */
export function seriesLineStyle(s: ChartSpec, se: Series, theme: Theme, apply: (p: NonNullable<Series['lineStyle']>) => void): HTMLElement {
  const ls = se.lineStyle ?? {};
  const width = ls.width ?? s.style?.chart?.lineWidth ?? theme.chart.lineWidth;
  // The series' own markers, or the chart's.
  const markers = select<MarkerShape | ''>(
    [['', 'Chart markers'], ...MARKER_CHOICES.map(([m, glyph]) => [m, m === 'none' ? 'No markers' : `${glyph} ${MARKER_NAMES[m]}`] as [MarkerShape, string])],
    ls.marker ?? '',
    (m) => apply({ marker: m || undefined }),
    'Markers of this line',
  );
  markers.classList.add('marker-pick');
  return h('div', { class: 'row wrap' }, lineStyleControls(width, ls.dash ?? 'solid', (w) => apply({ width: w }), (d) => apply({ dash: d })), markers);
}

/** Changes a series' line style; solid and the chart's markers are the defaults and aren't stored. */
export function patchLineStyle(se: Series, p: NonNullable<Series['lineStyle']>): void {
  const next: NonNullable<Series['lineStyle']> = { ...se.lineStyle, ...p };
  if (next.dash === 'solid') delete next.dash;
  for (const k of Object.keys(next) as Array<keyof typeof next>) if (next[k] === undefined) delete next[k];
  se.lineStyle = Object.keys(next).length ? next : undefined;
}

/** Marker shapes as the pane shows them. */
export const MARKER_CHOICES: Array<[MarkerShape, string]> = [
  ['none', 'None'],
  ['circle', '●'],
  ['square', '■'],
  ['diamond', '◆'],
  ['triangle', '▲'],
];

const MARKER_NAMES: Record<MarkerShape, string> = { none: 'None', circle: 'Circle', square: 'Square', diamond: 'Diamond', triangle: 'Triangle' };

/**
 * Marker shape buttons: none, circle, square, diamond, triangle.
 *
 * Args:
 *   value: The shape now.
 *   onPick: Receives the shape picked.
 */
export function markerChoice(value: MarkerShape, onPick: (m: MarkerShape) => void): HTMLElement {
  const el = segmented(MARKER_CHOICES, value, onPick);
  el.querySelectorAll('button').forEach((b, i) => {
    const shape = MARKER_CHOICES[i][0];
    b.title = MARKER_NAMES[shape];
    b.setAttribute('aria-label', MARKER_NAMES[shape]);
    // The shapes drawn, as the text glyphs differ in size from font to font.
    if (MARKER_ICONS[shape]) b.innerHTML = `<svg class="marker-icon" viewBox="0 0 12 12" aria-hidden="true">${MARKER_ICONS[shape]}</svg>`;
  });
  return el;
}

const MARKER_ICONS: Record<MarkerShape, string> = {
  none: '',
  circle: '<circle cx="6" cy="6" r="4.2"/>',
  square: '<rect x="2.2" y="2.2" width="7.6" height="7.6"/>',
  diamond: '<path d="M6 1 11 6 6 11 1 6Z"/>',
  triangle: '<path d="M6 1.6 11 10.4H1Z"/>',
};

/** Line width (−/+) and pattern (solid, dashed, dotted). */
export function lineStyleControls(width: number, dash: NonNullable<ElementStyle['dash']>, onWidth: (w: number) => void, onDash: (d: NonNullable<ElementStyle['dash']>) => void): HTMLElement {
  return h(
    'div',
    { class: 'row' },
    nudge(width, 0.25, 0.25, 6, ' pt', onWidth, 'Line width'),
    segmented<NonNullable<ElementStyle['dash']>>([['solid', '—'], ['dash', '- -'], ['dot', '···']], dash, onDash),
  );
}

/** The kinds of lines a chart can draw besides its series, as the Lines section names them. */
const LINE_KINDS: Array<[ElementRole, string]> = [
  ['baseline', 'Baseline'],
  ['gridline', 'Gridlines'],
  ['connector', 'Connectors'],
  ['decoration', 'Annotations'],
];

/**
 * The Lines section: width, pattern and colour of each kind of line the
 * chart draws (baseline, gridlines, connectors between stacks, annotation
 * arrows), for the whole chart. One element alone: click it in the preview.
 */
function lineControls(s: ChartSpec, theme: Theme, set: (fn: () => void) => void): HTMLElement | null {
  let drawn: ReturnType<typeof layout>['nodes'];
  try {
    drawn = layout(s, theme).nodes;
  } catch {
    return null;
  }
  const kinds = LINE_KINDS.filter(([role]) => drawn.some((n) => n.role === role && (n.kind === 'line' || (n.kind === 'path' && !n.closed))));
  if (!kinds.length) return null;
  const rows = kinds.map(([role, name]) => {
    const now = currentLook(s, theme, role, role);
    const style = (patch: ElementStyle) =>
      set(() => {
        s.style ??= {};
        s.style.elements ??= {};
        s.style.elements[role] = { ...s.style.elements[role], ...patch };
      });
    return h(
      'div',
      { class: 'line-kind' },
      h('div', { class: 'row between' }, h('span', { class: 'name' }, name), lineStyleControls(now.width ?? 0.75, now.dash ?? 'solid', (w) => style({ width: w }), (d) => style({ dash: d }))),
      swatches(theme, now.color ?? theme.colors.axis, (k) => style({ color: k }), ['axis', 'grid', 'muted']),
    );
  });
  return group('Lines', false, ...rows, h('p', { class: 'hint' }, 'Click a single line in the preview to style just that one.'));
}

/**
 * Sets (or clears) the colour of one data point.
 *
 * Args:
 *   s: Spec, mutated.
 *   ref: Series and value index.
 *   color: Theme key or hex; null resets to the series colour.
 */
export function setPointColor(s: ChartSpec, ref: PointRef, color: string | null): void {
  const se = s.series![ref.s];
  const n = s.categories?.length ?? 0;
  const colors = Array.from({ length: n }, (_, i) => se.pointColors?.[i] ?? null);
  colors[ref.p] = color;
  se.pointColors = colors.some(Boolean) ? colors : undefined;
}

/**
 * Value, share in % or both, for labels or totals.
 *
 * Args:
 *   current: What they show now.
 *   onPick: Receives the choice.
 *   what: `labels` or `totals`, for the tooltip.
 */
export function contentChoice(current: LabelContent, onPick: (v: LabelContent) => void, what: 'labels' | 'totals'): HTMLElement {
  const el = segmented<LabelContent>([['value', 'Value'], ['percent', '%'], ['both', 'Both']], current, onPick);
  el.title =
    what === 'totals'
      ? 'The total, its share of all totals in %, or both'
      : 'The value, its share in % (of its column; of the series total when there is one series), or both';
  return el;
}

/** Sets what value labels show; `percent` (the older switch) gives way to it. */
export function setShow(labels: Labels, v: LabelContent): void {
  labels.show = v;
  delete labels.percent;
}

/** The totals switch: per column, or the total in a pie's centre. */
function totalsToggle(s: ChartSpec, set: (fn: () => void) => void): HTMLElement {
  const labels = (s.labels ??= {});
  const label = s.type === 'pie' ? 'Total in centre' : 'Totals';
  const tip = s.type === 'pie' ? 'The sum of all slices in the middle (with the centre text, if any)' : 'The sum of each column above it';
  return toggle(label, !!labels.totals, (v) => set(() => (labels.totals = v)), tip);
}

function decorationsEditor(s: ChartSpec, set: (fn: () => void) => void): HTMLElement {
  const cats = s.categories ?? [];
  const pick = (value: number, onPick: (v: number) => void) =>
    select(cats.map((c, i) => [String(i), c] as [string, string]), String(value), (v) => onPick(Number(v)), 'Category');
  // A step goes from one bar or segment to another: a category and, in stacks, a series.
  const names = [['', 'Whole column'], ...(s.series ?? []).map((x, i) => [String(i), x.name || `Series ${i + 1}`])] as Array<[string, string]>;
  const segment = (d: Extract<Decoration, { type: 'step' }>, k: 'fromSeries' | 'toSeries') =>
    s.type === 'waterfall' || (s.series?.length ?? 0) < 2 ? null : select(names, String(d[k] ?? ''), (v) => set(() => (d[k] = v === '' ? undefined : Number(v))), 'Series');
  const list = (s.decorations ?? []).map((d, i) => {
    const remove = button('×', () => set(() => s.decorations!.splice(i, 1)), 'ghost icon', 'Remove');
    const name = { cagr: 'CAGR', difference: 'Difference', valueLine: 'Line at', step: 'Step' }[d.type];
    if (d.type === 'step') {
      const end = (cat: HTMLElement, series: HTMLElement | null) => h('div', { class: 'row wrap' }, cat, ...(series ? [series] : []));
      const place =
        d.at !== undefined ? button('Auto', () => set(() => (d.at = undefined)), 'ghost', 'Put the arrow back beside its target') : h('span', { class: 'muted' }, 'Drag the arrow to move it');
      return h(
        'div',
        { class: 'deco step' },
        h('div', { class: 'row between' }, h('span', { class: 'name' }, name), remove),
        h('div', { class: 'row wrap' }, h('span', { class: 'muted' }, 'From'), end(pick(d.from, (v) => set(() => (d.from = v))), segment(d, 'fromSeries'))),
        h('div', { class: 'row wrap' }, h('span', { class: 'muted' }, 'To'), end(pick(d.to, (v) => set(() => (d.to = v))), segment(d, 'toSeries'))),
        h('div', { class: 'row' }, place),
      );
    }
    const controls =
      d.type === 'valueLine'
        ? [textInput('Value', String(d.value), (v) => set(() => (d.value = parseNumber(v) ?? 0))), textInput('Label', d.label ?? '', (v) => set(() => (d.label = v || undefined)))]
        : [pick(d.from, (v) => set(() => (d.from = v))), h('span', { class: 'muted' }, '→'), pick(d.to, (v) => set(() => (d.to = v)))];
    return h('div', { class: 'row deco wrap' }, h('span', { class: 'name' }, name), ...controls, remove);
  });
  const add = (label: string, title: string, fn: () => void) => button(`+ ${label}`, () => set(fn), 'ghost', title);
  const last = cats.length - 1;
  return h(
    'div',
    {},
    ...(canTotal(s) ? [h('div', { class: 'row wrap deco' }, totalsToggle(s, set))] : []),
    ...list,
    h(
      'div',
      { class: 'row wrap' },
      ...[
        canAnnotate(s) && cats.length > 1 && add('CAGR', 'Compound annual growth between two columns', () => addDecoration(s, 'cagr')),
        canAnnotate(s) && cats.length > 1 && add('Difference', 'Difference arrow between two columns', () => addDecoration(s, 'difference')),
        canStep(s) &&
          cats.length > 1 &&
          add('Step', 'Arrow from one bar or segment to another (pick both below, or right-click a bar in the preview)', () => addStep(s, { s: 0, p: 0 }, { s: 0, p: last }, true)),
        canValueLine(s) && add('Value line', 'Dashed reference line at the average; type a target instead', () => addDecoration(s, 'valueLine')),
      ].filter((b): b is HTMLButtonElement => !!b),
    ),
  );
}

/**
 * A slider with its value beside it; the chart changes when it is let go.
 *
 * Args:
 *   value: Current value.
 *   min: Smallest value.
 *   max: Largest value.
 *   step: Steps.
 *   show: Writes a value for the label beside it, e.g. `25%`.
 *   onSet: Receives the value when the slider is let go.
 *   label: Accessible name.
 */
function slider(value: number, min: number, max: number, step: number, show: (v: number) => string, onSet: (v: number) => void, label: string): HTMLElement {
  const input = h('input', { type: 'range', min: String(min), max: String(max), step: String(step), value: String(value), 'aria-label': label }) as HTMLInputElement;
  const out = h('span', { class: 'muted value' }, show(value));
  const read = () => Number(Number(input.value).toFixed(3));
  input.addEventListener('input', () => (out.textContent = show(read())));
  input.addEventListener('change', () => onSet(read()));
  return h('div', { class: 'row slider' }, input, out);
}
