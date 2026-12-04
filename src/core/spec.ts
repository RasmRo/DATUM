/**
 * Chart spec validation and normalisation.
 *
 * Errors are collected and reported together with JSON-path style locations so
 * that agents (and people) can fix every problem in one pass.
 */
import type { Axes, ChartSpec, ChartType, LegendPosition, MarkerShape } from './types.ts';

export const CHART_TYPES: ChartType[] = ['bar', 'waterfall', 'line', 'area', 'mekko', 'pie', 'gantt'];

/** Allowed variants per chart type; the first is the default. */
export const VARIANTS: Record<ChartType, string[]> = {
  bar: ['clustered', 'stacked', 'percent'],
  waterfall: [],
  line: [],
  area: ['stacked', 'percent'],
  mekko: ['percent', 'stacked'],
  pie: ['pie', 'doughnut'],
  gantt: [],
};

/** Raised when a spec is invalid; `issues` lists every problem found. */
export class SpecError extends Error {
  issues: string[];

  constructor(issues: string[]) {
    super(`Invalid chart spec:\n  - ${issues.join('\n  - ')}`);
    this.name = 'SpecError';
    this.issues = issues;
  }
}

/**
 * Validates a chart spec and fills in defaults.
 *
 * Args:
 *   input: Parsed JSON from the user, an agent or a slide tag.
 *
 * Returns:
 *   A normalised copy with `id`, `variant`, `labels` and `legend` set.
 *
 * Raises:
 *   SpecError: If the spec is structurally invalid.
 */
export function normalizeSpec(input: unknown): ChartSpec {
  const issues: string[] = [];
  if (typeof input !== 'object' || input === null) throw new SpecError(['spec must be a JSON object']);
  const spec = structuredClone(input) as ChartSpec;

  if (!CHART_TYPES.includes(spec.type)) {
    throw new SpecError([`type must be one of ${CHART_TYPES.join(', ')} (got ${JSON.stringify(spec.type)})`]);
  }
  const variants = VARIANTS[spec.type];
  spec.variant ??= (variants[0] as ChartSpec['variant']) ?? undefined;
  if (spec.variant && variants.length && !variants.includes(spec.variant)) {
    issues.push(`variant for ${spec.type} must be one of ${variants.join(', ')}`);
  }

  if (spec.type === 'gantt') {
    if (!Array.isArray(spec.tasks) || spec.tasks.length === 0) issues.push('tasks must be a non-empty array');
    spec.tasks?.forEach((t, i) => {
      if (!t.name) issues.push(`tasks[${i}].name is required`);
      if (!isDate(t.start)) issues.push(`tasks[${i}].start must be YYYY-MM-DD`);
      if (t.end !== undefined && !isDate(t.end)) issues.push(`tasks[${i}].end must be YYYY-MM-DD`);
      if (t.end && t.end < t.start) issues.push(`tasks[${i}].end is before start`);
    });
  } else {
    const n = spec.categories?.length ?? 0;
    if (!Array.isArray(spec.categories) || n === 0) issues.push('categories must be a non-empty array');
    if (!Array.isArray(spec.series) || spec.series.length === 0) issues.push('series must be a non-empty array');
    spec.series?.forEach((s, i) => {
      if (!Array.isArray(s.values)) return issues.push(`series[${i}].values must be an array`);
      if (s.values.length !== n) issues.push(`series[${i}].values has ${s.values.length} values, expected ${n}`);
      s.values.forEach((v, j) => {
        const ok = v === null || (typeof v === 'number' && Number.isFinite(v)) || (v === '=' && spec.type === 'waterfall');
        if (!ok) issues.push(`series[${i}].values[${j}] must be a number or null${spec.type === 'waterfall' ? ' or "="' : ''}`);
      });
      s.name ??= `Series ${i + 1}`;
    });
    if ((spec.type === 'waterfall' || spec.type === 'pie') && (spec.series?.length ?? 0) > 1) issues.push(`${spec.type} supports exactly one series`);
    spec.series?.forEach((s, i) => {
      if (s.pointColors && (!Array.isArray(s.pointColors) || s.pointColors.length > n)) issues.push(`series[${i}].pointColors must have at most ${n} entries`);
      if (s.type !== undefined && s.type !== 'bar' && s.type !== 'line') issues.push(`series[${i}].type must be bar or line`);
      if (s.axis !== undefined && s.axis !== 'primary' && s.axis !== 'secondary') issues.push(`series[${i}].axis must be primary or secondary`);
      const ls = s.lineStyle;
      if (ls !== undefined && (typeof ls !== 'object' || (ls.width !== undefined && !(typeof ls.width === 'number' && ls.width > 0)) || (ls.dash !== undefined && !['solid', 'dash', 'dot'].includes(ls.dash)))) {
        issues.push(`series[${i}].lineStyle needs a width above 0 and dash solid, dash or dot`);
      }
      if (ls?.marker !== undefined && !MARKER_SHAPES.includes(ls.marker)) issues.push(`series[${i}].lineStyle.marker must be ${MARKER_SHAPES.join(', ')}`);
      if (ls?.markerSize !== undefined && !(typeof ls.markerSize === 'number' && ls.markerSize > 0)) issues.push(`series[${i}].lineStyle.markerSize must be above 0`);
    });
    if (spec.widths && spec.widths.length !== n) issues.push(`widths has ${spec.widths.length} values, expected ${n}`);
    if (spec.type === 'mekko' && spec.variant === 'stacked' && !spec.widths) issues.push('stacked mekko requires widths');
    const m = spec.series?.length ?? 0;
    spec.decorations?.forEach((d, i) => {
      if ((d.type === 'cagr' || d.type === 'difference') && !(inRange(d.from, n) && inRange(d.to, n) && d.from !== d.to)) {
        issues.push(`decorations[${i}] from/to must be distinct category indices 0..${n - 1}`);
      }
      if (d.type === 'step') {
        if (!(inRange(d.from, n) && inRange(d.to, n))) issues.push(`decorations[${i}] from/to must be category indices 0..${n - 1}`);
        for (const k of ['fromSeries', 'toSeries'] as const) if (d[k] !== undefined && !inRange(d[k], m)) issues.push(`decorations[${i}].${k} must be a series index 0..${m - 1}`);
        if (d.from === d.to && d.fromSeries === d.toSeries) issues.push(`decorations[${i}] must go from one bar or segment to another`);
        if (d.at !== undefined && !(typeof d.at === 'number' && Number.isFinite(d.at))) issues.push(`decorations[${i}].at must be a number (category steps)`);
      }
    });
  }

  if (spec.orientation && !['vertical', 'horizontal'].includes(spec.orientation)) issues.push('orientation must be vertical or horizontal');
  for (const k of ['show', 'totalsShow'] as const) {
    const v = spec.labels?.[k];
    if (v !== undefined && !['value', 'percent', 'both'].includes(v)) issues.push(`labels.${k} must be value, percent or both`);
  }
  const ax = spec.axis;
  if (typeof ax === 'object' && ax && ax.min !== undefined && ax.max !== undefined && ax.min >= ax.max) issues.push('axis.min must be below axis.max');
  if (typeof ax === 'object' && ax?.scale !== undefined && ax.scale !== 'linear' && ax.scale !== 'log') issues.push('axis.scale must be linear or log');
  if (typeof ax === 'object' && ax?.break && !(typeof ax.break.from === 'number' && typeof ax.break.to === 'number' && ax.break.from < ax.break.to)) {
    issues.push('axis.break needs numbers from < to');
  }
  if (spec.legend !== undefined && !LEGENDS.includes(spec.legend)) issues.push(`legend must be one of ${LEGENDS.join(', ')}`);
  if (spec.markers !== undefined && typeof spec.markers !== 'boolean' && !MARKER_SHAPES.includes(spec.markers)) issues.push(`markers must be true, false or one of ${MARKER_SHAPES.join(', ')}`);
  if (spec.legendColumns !== undefined && !(Number.isInteger(spec.legendColumns) && spec.legendColumns >= 1)) issues.push('legendColumns must be a whole number from 1');
  const at = spec.legendAt;
  if (at !== undefined && !(typeof at?.x === 'number' && typeof at?.y === 'number')) issues.push('legendAt needs x and y (0..1)');
  if (spec.center !== undefined && typeof spec.center !== 'string') issues.push('center must be text');

  if (issues.length) throw new SpecError(issues);
  spec.id ??= newId();
  spec.axis = normalizeAxes(spec.axis);
  spec.labels = { values: true, totals: spec.type === 'bar' && spec.variant === 'stacked', ...spec.labels };
  spec.legend ??= defaultLegend(spec);
  // Series names beside the series need stacks or lines to sit next to.
  if (spec.legend === 'series' && !canNameSeries(spec)) spec.legend = spec.type === 'pie' ? 'right' : 'bottom';
  if (spec.legend === 'free' && !spec.legendAt) spec.legendAt = { x: 0.7, y: 0.05 };
  return spec;
}

/** Legend positions. */
export const LEGENDS: LegendPosition[] = ['top', 'bottom', 'right', 'none', 'series', 'free'];

/** Marker shapes for line charts. */
export const MARKER_SHAPES: MarkerShape[] = ['circle', 'square', 'diamond', 'triangle', 'none'];

/**
 * Whether series can be named right beside them instead of in a legend:
 * stacked columns (at the last column), lines and areas (at their ends),
 * pie slices (next to each slice).
 */
export function canNameSeries(s: ChartSpec): boolean {
  if (s.type === 'line' || s.type === 'area' || s.type === 'mekko' || s.type === 'pie') return true;
  return s.type === 'bar' && s.orientation !== 'horizontal' && (s.variant === 'stacked' || s.variant === 'percent' || Boolean(s.series?.every((x) => x.type === 'line')));
}

/** Whether a series is measured on the secondary axis (at the right). */
export function usesSecondary(s: ChartSpec): boolean {
  return Boolean(s.series?.some((x) => x.axis === 'secondary'));
}

function defaultLegend(spec: ChartSpec): NonNullable<ChartSpec['legend']> {
  if (spec.type === 'pie') return 'right';
  // Mekko columns are named beside the last one.
  if (spec.type === 'mekko') return 'series';
  if (spec.type === 'waterfall' || spec.type === 'gantt' || (spec.series?.length ?? 0) < 2) return 'none';
  return 'bottom';
}

/**
 * Expands the `axis` shorthand into a full options object.
 *
 * Args:
 *   axis: `true`/`false`, a partial options object, or undefined.
 *
 * Returns:
 *   Options with `value`, `gridlines`, `categories` and `line` set.
 */
export function normalizeAxes(axis: boolean | Axes | undefined): Axes {
  const a: Axes = typeof axis === 'object' && axis ? { ...axis } : { value: axis === true };
  a.value ??= false;
  a.gridlines ??= a.value;
  a.categories ??= true;
  a.line ??= true;
  return a;
}

function isDate(s: unknown): s is string {
  return typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s) && !Number.isNaN(Date.parse(s));
}

function inRange(i: unknown, n: number): boolean {
  return Number.isInteger(i) && (i as number) >= 0 && (i as number) < n;
}

/** Returns a short random identifier such as `c-7f3a9b`. */
export function newId(): string {
  return `c-${Math.random().toString(16).slice(2, 8)}`;
}

/**
 * One line about a chart's data, for lists (agents, the CLI).
 *
 * Args:
 *   spec: The chart.
 *
 * Returns:
 *   E.g. `stacked 5 categories (2021 … 2025); series: EU, US`.
 */
export function summarize(spec: ChartSpec): string {
  if (spec.type === 'gantt') return `${spec.tasks?.length ?? 0} tasks`;
  const cats = spec.categories ?? [];
  const names = (spec.series ?? []).map((s) => s.name).join(', ');
  return `${spec.variant ? `${spec.variant} ` : ''}${cats.length} categories (${cats[0]} … ${cats[cats.length - 1]}); series: ${names}`;
}
