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
  assert.throws(() => normalizeSpec({ type: 'radar' }), /type must be one of/);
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

test('number formats: scale, prefix/suffix and parentheses', () => {
  const t = DEFAULT_THEME;
  assert.equal(formatNumber(1_500_000, t, { scale: 'millions', decimals: 1, suffix: 'm' }), '1.5m');
  assert.equal(formatNumber(-2_000, t, { scale: 'thousands', prefix: '$', negative: 'parentheses' }), '($2)');
  assert.equal(formatNumber(-3, t, {}), '−3');
});

test('title, subtitle and note are drawn; axis parts switch on and off', () => {
  const base: ChartSpec = { type: 'bar', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] };
  const all = texts({ ...base, title: 'Revenue', subtitle: 'EUR m', note: 'Source: X' });
  for (const t of ['Revenue', 'EUR m', 'Source: X']) assert.ok(all.includes(t), t);
  assert.ok(!texts({ ...base, axis: { categories: false } }).includes('a'));
  const lines = (spec: ChartSpec) => layout(spec).nodes.filter((n) => n.kind === 'line').length;
  assert.ok(lines({ ...base, axis: { value: true } }) > lines(base));
  assert.equal(lines({ ...base, axis: { line: false } }), 0);
  const ticks = texts({ ...base, axis: { value: true, min: 0, max: 10 } });
  assert.ok(ticks.includes('10') && !ticks.includes('12'));
});

test('horizontal bars, per-point colours and pies', () => {
  const bars = layout({ type: 'bar', orientation: 'horizontal', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2], pointColors: [null, '#FF0000'] }] });
  const rects = bars.nodes.filter((n) => n.kind === 'rect');
  assert.equal(rects.length, 2);
  assert.ok(rects[1].kind === 'rect' && rects[1].w > rects[0].w * 1.5 && rects[1].fill === '#FF0000');
  const pie = layout({ type: 'pie', categories: ['x', 'y'], series: [{ name: 's', values: [3, 1] }] });
  assert.equal(pie.nodes.filter((n) => n.kind === 'path' && n.ref).length, 2);
  assert.ok(pie.nodes.some((n) => n.kind === 'text' && n.text === '75%'));
  assert.throws(() => normalizeSpec({ type: 'pie', categories: ['x'], series: [{ name: 'a', values: [1] }, { name: 'b', values: [1] }] }), /one series/);
});

test('long category labels wrap instead of overflowing', () => {
  const cats = ['A very long category name', 'Another long category name', 'Short'];
  const scene = layout({ type: 'bar', categories: cats, series: [{ name: 's', values: [1, 2, 3] }], frame: { x: 0, y: 0, w: 300, h: 200 } });
  assert.ok(scene.nodes.some((n) => n.kind === 'text' && n.text.includes('\n')));
  assert.match(toSvg(scene), /<tspan/);
});

test('combination chart: a line series over columns', () => {
  const spec: ChartSpec = {
    type: 'bar',
    variant: 'stacked',
    categories: ['a', 'b', 'c'],
    series: [
      { name: 'x', values: [1, 2, 3] },
      { name: 'y', values: [1, 1, 1] },
      { name: 'margin', values: [6, 7, 8], type: 'line' },
    ],
  };
  const scene = layout(spec);
  assert.equal(scene.nodes.filter((n) => n.kind === 'rect' && n.ref).length, 6);
  assert.equal(scene.nodes.filter((n) => n.kind === 'path' && n.ref?.s === 2).length, 1);
  assert.equal(scene.nodes.filter((n) => n.kind === 'ellipse').length, 3);
  // Totals count columns only; the line value sets the top of the scale.
  assert.ok(texts(spec).includes('4') && texts(spec).includes('8'));
  assert.throws(() => normalizeSpec({ ...spec, series: [{ name: 'x', values: [1, 2, 3], type: 'area' as 'line' }] }), /type must be bar or line/);
});

test('axis titles take their own space; every element says what it is', () => {
  const base: ChartSpec = { type: 'bar', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }], axis: { value: true }, decorations: [{ type: 'cagr', from: 0, to: 1 }] };
  const spec = { ...base, title: 'Revenue', axis: { value: true, title: 'EUR m', categoryTitle: 'Year' } };
  const scene = layout(spec);
  const node = (text: string) => scene.nodes.find((n) => n.kind === 'text' && n.text === text)!;
  assert.deepEqual([node('EUR m').role, node('EUR m').index, node('Year').role, node('Year').index], ['axis-title', 0, 'axis-title', 1]);
  // Value title above the plot, below the chart title; category title at the bottom.
  const y = (text: string) => (node(text) as { y: number }).y;
  assert.ok(y('Revenue') < y('EUR m') && y('EUR m') < y('a') && y('a') < y('Year'));
  // The bars get shorter to make room.
  const tallest = (s: ChartSpec) => Math.max(...layout(s).nodes.flatMap((n) => (n.kind === 'rect' && n.ref ? [n.h] : [])));
  assert.ok(tallest(spec) < tallest({ ...base, title: 'Revenue' }));
  const roles = new Set(scene.nodes.map((n) => n.role));
  for (const r of ['title', 'axis-title', 'value-axis', 'category-axis', 'gridline', 'baseline', 'label', 'decoration']) assert.ok(roles.has(r as never), r);
  assert.equal(node('a').index, 0);
  // The preview's SVG carries the same hints for the click menus.
  const svg = toSvg(scene);
  assert.match(svg, /<text [^>]*data-role="axis-title" data-i="0"[^>]*>EUR m</);
  assert.match(svg, /<rect [^>]*data-s="0" data-p="1"/);
  assert.match(svg, /data-role="decoration" data-i="0"/);
  // Horizontal bars swap them: categories on the left (title on top), values below.
  const bars = layout({ ...spec, orientation: 'horizontal', decorations: undefined });
  const hy = (text: string) => (bars.nodes.find((n) => n.kind === 'text' && n.text === text) as { y: number }).y;
  assert.ok(hy('Year') < hy('EUR m'));
});

test('pie slices carry their geometry for native shapes', () => {
  const pie = layout({ type: 'pie', variant: 'doughnut', categories: ['x', 'y'], series: [{ name: 's', values: [3, 1] }] });
  const wedges = pie.nodes.flatMap((n) => (n.kind === 'path' && n.wedge ? [n.wedge] : []));
  assert.equal(wedges.length, 2);
  assert.ok(Math.abs(wedges[0].a1 - 1.5 * Math.PI) < 1e-9 && wedges[1].a0 === wedges[0].a1);
  assert.ok(wedges[0].inner > 0 && wedges[0].inner < wedges[0].r);
});
