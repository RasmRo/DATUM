/**
 * Chart spec validation and normalisation.
 *
 * Errors are collected and reported together with JSON-path style locations so
 * that agents (and people) can fix every problem in one pass.
 */
import type { ChartSpec, ChartType } from './types.ts';

export const CHART_TYPES: ChartType[] = ['bar', 'waterfall', 'line', 'area', 'mekko', 'gantt'];

const VARIANTS: Record<ChartType, string[]> = {
  bar: ['clustered', 'stacked', 'percent'],
  waterfall: [],
  line: [],
  area: ['stacked', 'percent'],
  mekko: ['percent', 'stacked'],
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
    if (spec.type === 'waterfall' && (spec.series?.length ?? 0) > 1) issues.push('waterfall supports exactly one series');
    if (spec.widths && spec.widths.length !== n) issues.push(`widths has ${spec.widths.length} values, expected ${n}`);
    if (spec.type === 'mekko' && spec.variant === 'stacked' && !spec.widths) issues.push('stacked mekko requires widths');
    spec.decorations?.forEach((d, i) => {
      if ((d.type === 'cagr' || d.type === 'difference') && !(inRange(d.from, n) && inRange(d.to, n) && d.from !== d.to)) {
        issues.push(`decorations[${i}] from/to must be distinct category indices 0..${n - 1}`);
      }
    });
  }

  if (issues.length) throw new SpecError(issues);
  spec.id ??= newId();
  spec.labels = { values: true, totals: spec.type === 'bar' && spec.variant === 'stacked', ...spec.labels };
  spec.legend ??= spec.type === 'waterfall' || spec.type === 'gantt' || (spec.series?.length ?? 0) < 2 ? 'none' : 'bottom';
  return spec;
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
