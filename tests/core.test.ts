import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { test } from 'node:test';
import { layout } from '../src/charts/index.ts';
import { formatNumber } from '../src/core/format.ts';
import { normalizeSpec, SpecError } from '../src/core/spec.ts';
import { DEFAULT_THEME, mergeTheme, resolveColor } from '../src/core/theme.ts';
import type { ChartSpec } from '../src/core/types.ts';
import { toSvg } from '../src/render/svg.ts';

const examples = readdirSync('examples')
  .filter((f) => f.endsWith('.json'))
  .map((f) => [f, JSON.parse(readFileSync(`examples/${f}`, 'utf8')) as ChartSpec] as const);

const texts = (spec: ChartSpec) =>
  layout(spec).nodes.flatMap((n) => (n.kind === 'text' ? [n.text] : []));

test('every example lays out and renders to SVG', () => {
  for (const [name, spec] of examples) {
    const scene = layout(spec);
    assert.ok(scene.nodes.length > 5, name);
    assert.match(toSvg(scene), /^<svg[\s\S]*<\/svg>$/, name);
    for (const n of scene.nodes) assert.ok(Object.values(n).every((v) => v === undefined || !Number.isNaN(v)), `${name}: NaN`);
  }
});

test('validation reports all issues with locations', () => {
  const err = (() => {
    try {
      normalizeSpec({ type: 'bar', categories: ['a', 'b'], series: [{ name: 'x', values: [1, 'oops', 3] }] });
    } catch (e) {
      return e as SpecError;
    }
  })();
  assert.ok(err instanceof SpecError);
  assert.equal(err.issues.length, 2);
  assert.match(err.issues.join(), /values has 3 values, expected 2/);
  assert.match(err.issues.join(), /values\[1\] must be a number/);
  assert.throws(() => normalizeSpec({ type: 'pie' }), /type must be one of/);
});

test('normalisation fills defaults', () => {
  const spec = normalizeSpec({ type: 'bar', categories: ['a'], series: [{ values: [1] }] });
  assert.equal(spec.variant, 'clustered');
  assert.match(spec.id!, /^c-[0-9a-f]+$/);
  assert.equal(spec.series![0].name, 'Series 1');
  assert.equal(spec.legend, 'none');
});

test('theme merge keeps unspecified keys and resolves colours', () => {
  const t = mergeTheme(DEFAULT_THEME, { palette: ['#ff0000'], font: { size: 12 } });
  assert.equal(t.font.size, 12);
  assert.equal(t.font.family, DEFAULT_THEME.font.family);
  assert.equal(resolveColor(t, 'accent1'), '#FF0000');
  assert.equal(resolveColor(t, undefined, 3), '#FF0000');
  assert.equal(resolveColor(t, 'positive'), DEFAULT_THEME.colors.positive);
});

test('number formatting uses theme separators', () => {
  const de = mergeTheme(DEFAULT_THEME, { number: { thousands: '.', decimal: ',' } });
  assert.equal(formatNumber(1234567.891, de, { decimals: 2 }), '1.234.567,89');
  assert.equal(formatNumber(-5, DEFAULT_THEME, { suffix: 'm' }), '−5m');
  assert.equal(formatNumber(5, DEFAULT_THEME, {}, true), '+5');
  assert.equal(formatNumber(-0.01, DEFAULT_THEME), '0');
});

test('waterfall computes totals and signed deltas', () => {
  const labels = texts({ type: 'waterfall', categories: ['a', 'b', 'c', 'd'], series: [{ name: 's', values: [100, 20, -5, '='] }] });
  assert.deepEqual(labels, ['100', '+20', '−5', '115', 'a', 'b', 'c', 'd']);
});

test('CAGR and difference decorations', () => {
  const base = { type: 'bar', variant: 'stacked', categories: ['a', 'b', 'c'], series: [{ name: 's', values: [100, 110, 121] }] } as ChartSpec;
  assert.ok(texts({ ...base, decorations: [{ type: 'cagr', from: 0, to: 2 }] }).includes('CAGR +10.0%'));
  assert.ok(texts({ ...base, decorations: [{ type: 'difference', from: 0, to: 2 }] }).includes('+21 (+21%)'));
});
