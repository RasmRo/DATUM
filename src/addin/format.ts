/**
 * Format tab: chart type, titles, labels and number format, axes, legend,
 * colours and annotations, all without touching JSON.
 */
import { normalizeSpec } from '../core/spec.ts';
import { resolveColor } from '../core/theme.ts';
import type { Axes, ChartSpec, Decoration, Labels, PointRef, Series, Theme, Variant } from '../core/types.ts';
import { PRESETS } from './presets.ts';
import { button, field, group, h, segmented, select, stepper, swatches, textInput, toggle } from './ui.ts';

type Change = (s: ChartSpec) => void;

/** Chart type choices; `column` and `bar` are both `type: "bar"`. */
const TYPES: Array<[string, string]> = [
  ['column', 'Column'],
  ['bar', 'Bar (horizontal)'],
  ['line', 'Line'],
  ['area', 'Area'],
  ['waterfall', 'Waterfall'],
  ['mekko', 'Mekko'],
  ['pie', 'Pie / doughnut'],
  ['gantt', 'Gantt'],
];

const VARIANTS: Partial<Record<ChartSpec['type'], Array<[Variant, string]>>> = {
  bar: [['clustered', 'Clustered'], ['stacked', 'Stacked'], ['percent', '100%']],
  area: [['stacked', 'Stacked'], ['percent', '100%']],
  mekko: [['percent', '100%'], ['stacked', 'Units']],
  pie: [['pie', 'Pie'], ['doughnut', 'Doughnut']],
};

const SCALES: Array<[NonNullable<Labels['scale']>, string, string]> = [
  ['none', 'None', ''],
  ['thousands', 'Thousands', 'k'],
  ['millions', 'Millions', 'm'],
  ['billions', 'Billions', 'bn'],
];

/** The type key shown in the type list. */
function typeKey(s: ChartSpec): string {
  return s.type === 'bar' && s.orientation === 'horizontal' ? 'bar' : s.type === 'bar' ? 'column' : s.type;
}

/**
 * Converts a chart to another type, keeping as much as fits: data, titles,
 * number format and colours.
 *
 * Args:
 *   spec: Current spec.
 *   key: Entry of `TYPES`.
 *
 * Returns:
 *   The converted, normalised spec. Pie and waterfall show the first series;
 *   the others come back when switching to a multi-series type again. Gantt
 *   uses sample tasks because its data has another shape.
 */
/** Series set aside when switching to a one-series type, per chart id, so switching back restores them. */
const stash = new Map<string, Series[]>();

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
export function formatControls(spec: ChartSpec, theme: Theme, change: Change): HTMLElement {
  const s = structuredClone(spec);
  const set = (fn: () => void) => {
    fn();
    change(structuredClone(s));
  };
  const isGantt = s.type === 'gantt';
  const isPie = s.type === 'pie';
  const parts: HTMLElement[] = [];

  // Chart: type, layout, line markers, bar width.
  const chart = [field('Type', select(TYPES, typeKey(s), (k) => change(switchType(spec, k)), 'Chart type'))];
  const variants = VARIANTS[s.type];
  if (variants) {
    chart.push(
      field(
        'Layout',
        segmented(variants, s.variant ?? variants[0][0], (v) =>
          set(() => {
            s.variant = v;
            if (s.type === 'mekko' && v === 'stacked' && !s.widths) s.widths = (s.categories ?? []).map(() => 1);
          }),
        ),
      ),
    );
  }
  if (s.type === 'line' || s.series?.some((x) => x.type === 'line')) chart.push(field('Points', toggle('Markers', s.markers !== false, (v) => set(() => (s.markers = v)))));
  const size = s.style?.font?.size ?? theme.font.size;
  const sizes = [...new Set([7, 8, 9, 10, 11, 12, 14, 16, 18, size])].sort((x, y) => x - y).map((n) => [String(n), `${n} pt`] as [string, string]);
  chart.push(field('Text size', select(sizes, String(size), (v) => set(() => (s.style = { ...s.style, font: { ...s.style?.font, size: Number(v) } })), 'Text size')));
  if (s.type === 'bar' || s.type === 'waterfall') {
    const gap = s.style?.chart?.gap ?? theme.chart.gap;
    const slider = h('input', { type: 'range', min: '0.05', max: '0.8', step: '0.05', value: String(1 - gap), 'aria-label': 'Bar width' }) as HTMLInputElement;
    slider.addEventListener('change', () => set(() => (s.style = { ...s.style, chart: { ...s.style?.chart, gap: Number((1 - Number(slider.value)).toFixed(2)) } })));
    chart.push(field('Bar width', slider));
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
  if (!isGantt) parts.push(axisControls(s, set));
  parts.push(colourControls(s, theme, set));
  if (['bar', 'line', 'area', 'waterfall'].includes(s.type) && s.orientation !== 'horizontal') {
    parts.push(group('Annotations', (s.decorations?.length ?? 0) > 0, decorationsEditor(s, set)));
  }
  if (isPie) parts.push(h('p', { class: 'hint' }, 'Pies show the first series. Click a slice in the preview to recolour it.'));
  return h('div', { class: 'format' }, ...parts);
}

function labelControls(s: ChartSpec, theme: Theme, set: (fn: () => void) => void): HTMLElement {
  const labels = (s.labels ??= {});
  const toggles = [toggle('Values', labels.values !== false, (v) => set(() => (labels.values = v)))];
  const stacked = (s.type === 'bar' && s.variant !== 'percent') || (s.type === 'mekko' && s.variant === 'stacked') || s.variant === 'doughnut';
  if (stacked) toggles.push(toggle(s.type === 'pie' ? 'Total in centre' : 'Totals', !!labels.totals, (v) => set(() => (labels.totals = v))));
  if (s.variant === 'percent' || s.type === 'pie') toggles.push(toggle('Show %', labels.percent !== false, (v) => set(() => (labels.percent = v)), 'Off: show the values instead of shares'));

  const scale = select(
    SCALES.map(([k, label]) => [k, label] as [string, string]),
    labels.scale ?? 'none',
    (k) =>
      set(() => {
        const old = SCALES.find(([key]) => key === (labels.scale ?? 'none'))![2];
        labels.scale = k === 'none' ? undefined : (k as Labels['scale']);
        // Suggest the matching suffix unless the user typed their own.
        if (!labels.suffix || labels.suffix === old) labels.suffix = SCALES.find(([key]) => key === k)![2] || undefined;
      }),
    'Scale',
  );
  return group(
    'Labels and numbers',
    true,
    field('Show', h('div', { class: 'row wrap' }, ...toggles)),
    field(
      'Number format',
      h(
        'div',
        { class: 'row wrap' },
        textInput('Prefix', labels.prefix ?? '', (v) => set(() => (labels.prefix = v || undefined))),
        stepper(labels.decimals ?? theme.number.decimals, (v) => set(() => (labels.decimals = v))),
        textInput('Suffix', labels.suffix ?? '', (v) => set(() => (labels.suffix = v || undefined))),
      ),
    ),
    field('Divide by', scale),
    field(
      'Negative numbers',
      segmented(
        [['minus', '−5'], ['parentheses', '(5)']],
        labels.negative ?? 'minus',
        (v) => set(() => (labels.negative = v === 'minus' ? undefined : v)),
      ),
    ),
  );
}

function axisControls(s: ChartSpec, set: (fn: () => void) => void): HTMLElement {
  const legend = field(
    'Legend',
    segmented(
      [['none', 'Off'], ['top', 'Top'], ['bottom', 'Bottom'], ['right', 'Right']],
      s.legend ?? 'bottom',
      (v) => set(() => (s.legend = v)),
    ),
  );
  if (s.type === 'pie') return group('Legend', true, legend);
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
  const num = (v: string) => (v.trim() === '' || Number.isNaN(Number(v)) ? undefined : Number(v));
  return group(
    'Axes and legend',
    true,
    field('Show', h('div', { class: 'row wrap' }, ...parts)),
    ...(valueAxis
      ? [
          field(
            'Value range',
            h(
              'div',
              { class: 'row' },
              textInput('Min: auto', a.min === undefined ? '' : String(a.min), (v) => set(() => (a.min = num(v)))),
              h('span', { class: 'muted' }, 'to'),
              textInput('Max: auto', a.max === undefined ? '' : String(a.max), (v) => set(() => (a.max = num(v)))),
            ),
          ),
        ]
      : []),
    legend,
  );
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
    rows = s.series!.map((se, i) => {
      const r = row(se.name, resolveColor(theme, se.color, i), (k) => set(() => (se.color = k)));
      if (combo) r.insertBefore(toggle('Line', se.type === 'line', (v) => set(() => (se.type = v ? 'line' : undefined)), 'Show this series as a line'), r.lastChild);
      return r;
    });
    rows.push(h('p', { class: 'hint' }, `Tip: click a bar or point in the preview to colour it individually.${combo ? ' "Line" draws a series as a line over the columns.' : ''}`));
  }
  return group('Colours', true, ...rows);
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
 * Popover to colour one clicked bar, segment, point or slice.
 *
 * Args:
 *   spec: Current spec.
 *   ref: The clicked data point.
 *   theme: Resolved theme.
 *   change: Receives the updated spec.
 *   close: Hides the popover.
 */
export function pointEditor(spec: ChartSpec, ref: PointRef, theme: Theme, change: Change, close: () => void): HTMLElement {
  const se = spec.series?.[ref.s];
  if (!se || spec.type === 'gantt') return h('div');
  // Lines and areas report p = -1: the whole series.
  const whole = ref.p < 0;
  const label = whole ? se.name : `${se.name} · ${spec.categories?.[ref.p] ?? ''}`;
  const pick = (color: string | null) => {
    const s = structuredClone(spec);
    if (whole) s.series![ref.s].color = color ?? undefined;
    else setPointColor(s, ref, color);
    change(s);
    close();
  };
  const own = whole ? se.color : (se.pointColors?.[ref.p] ?? (spec.type === 'pie' ? undefined : se.color));
  const current = resolveColor(theme, own ?? undefined, spec.type === 'pie' ? ref.p : ref.s);
  return h(
    'div',
    { class: 'popover', role: 'dialog', 'aria-label': `Colour of ${label}` },
    h('div', { class: 'row between' }, h('strong', {}, label), button('×', close, 'ghost icon', 'Close')),
    swatches(theme, current, pick, ['positive', 'negative', 'total', 'muted']),
    button(whole ? 'Reset to theme colour' : 'Reset', () => pick(null)),
  );
}

function decorationsEditor(s: ChartSpec, set: (fn: () => void) => void): HTMLElement {
  const cats = s.categories ?? [];
  const last = Math.max(0, cats.length - 1);
  const pick = (value: number, onPick: (v: number) => void) =>
    select(cats.map((c, i) => [String(i), c] as [string, string]), String(value), (v) => onPick(Number(v)));
  const list = (s.decorations ?? []).map((d, i) => {
    const remove = button('×', () => set(() => s.decorations!.splice(i, 1)), 'ghost icon', 'Remove');
    const name = { cagr: 'CAGR', difference: 'Difference', valueLine: 'Line at' }[d.type];
    const controls =
      d.type === 'valueLine'
        ? [textInput('Value', String(d.value), (v) => set(() => (d.value = Number(v) || 0))), textInput('Label', d.label ?? '', (v) => set(() => (d.label = v || undefined)))]
        : [pick(d.from, (v) => set(() => (d.from = v))), h('span', { class: 'muted' }, '→'), pick(d.to, (v) => set(() => (d.to = v)))];
    return h('div', { class: 'row deco' }, h('span', { class: 'name' }, name), ...controls, remove);
  });
  const add = (label: string, title: string, make: () => Decoration) =>
    button(`+ ${label}`, () => set(() => (s.decorations = [...(s.decorations ?? []), make()])), 'ghost', title);
  return h(
    'div',
    {},
    ...list,
    h(
      'div',
      { class: 'row wrap' },
      add('CAGR', 'Compound annual growth between two columns', () => ({ type: 'cagr', from: 0, to: last })),
      add('Difference', 'Difference arrow between two columns', () => ({ type: 'difference', from: 0, to: last })),
      add('Value line', 'Dashed reference line, e.g. a target', () => ({ type: 'valueLine', value: 0, label: 'Target' })),
    ),
  );
}
