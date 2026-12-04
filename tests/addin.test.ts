/**
 * The task pane's chart edits (ribbon buttons, element menus, type picker)
 * and how it shows Excel cells. DOM-free parts only.
 */
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { normalizeSpec } from '../src/core/spec.ts';
import type { ChartSpec } from '../src/core/types.ts';
import { layout } from '../src/charts/index.ts';
import { isDark } from '../src/addin/appearance.ts';
import { dragDecoration, valueAt } from '../src/addin/drag.ts';
import { addDecoration, axesOf, canTotal, canValueLine, dataWarnings, legendKind, sharesOnly, toggleDecoration, toggleLegend, toggleValueAxis } from '../src/addin/edits.ts';
import { cellsLabel, splitAddress } from '../src/addin/excel.ts';
import { CHOICES, choiceOf, choose } from '../src/addin/format.ts';
import { legendOptions } from '../src/addin/menu.ts';
import { groupLabel, partOf } from '../src/addin/parts.ts';
import { planShapes } from '../src/pptx/native.ts';

const columns = (): ChartSpec => normalizeSpec({ type: 'bar', variant: 'stacked', categories: ['2023', '2024', '2025'], series: [{ name: 'EU', values: [10, 12, 15] }, { name: 'US', values: [5, 6, 8] }] });

test('ribbon switches show and hide chart elements', () => {
  const s = columns();
  toggleLegend(s);
  assert.equal(s.legend, 'none');
  toggleLegend(s);
  assert.equal(s.legend, 'bottom');
  toggleValueAxis(s);
  assert.equal(axesOf(s).value, true);
  // CAGR: first press adds it from the first to the last column, the second removes it.
  assert.ok(toggleDecoration(s, 'cagr'));
  assert.deepEqual(s.decorations, [{ type: 'cagr', from: 0, to: 2 }]);
  assert.ok(toggleDecoration(s, 'cagr'));
  assert.equal(s.decorations, undefined);
  // A value line at the average of the first series.
  assert.ok(addDecoration(s, 'valueLine'));
  assert.deepEqual(s.decorations, [{ type: 'valueLine', value: 12.3, label: 'Average' }]);
  // Pies have neither.
  const pie = normalizeSpec({ type: 'pie', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] });
  assert.equal(toggleDecoration(pie, 'cagr'), false);
  assert.equal(canTotal(pie), true, 'pies show the total in the centre');
});

test('element menu annotations start at the clicked column', () => {
  const s = columns();
  addDecoration(s, 'difference', 1);
  addDecoration(s, 'cagr', 2);
  assert.deepEqual(s.decorations, [
    { type: 'difference', from: 1, to: 2 },
    { type: 'cagr', from: 0, to: 2 },
  ]);
});

test('the type picker converts charts and finds the current choice', () => {
  const s = columns();
  assert.equal(choiceOf(s).key, 'stacked');
  const bars = choose(s, 'bar-percent');
  assert.deepEqual([bars.type, bars.orientation, bars.variant], ['bar', 'horizontal', 'percent']);
  assert.equal(choiceOf(bars).key, 'bar-percent');
  const doughnut = choose(s, 'doughnut');
  assert.deepEqual([doughnut.type, doughnut.variant, doughnut.series!.length], ['pie', 'doughnut', 1]);
  const mekko = choose(s, 'mekko-units');
  assert.deepEqual(mekko.widths, [1, 1, 1]);
  for (const c of CHOICES) assert.equal(choiceOf(choose(s, c.key)).key, c.key, c.key);
});

test('Excel addresses read as Sheet!Range', () => {
  assert.deepEqual(splitAddress('Sheet1!$B$2:$F$6'), { sheet: 'Sheet1', range: 'B2:F6' });
  assert.deepEqual(splitAddress("'Q1 ''25'!A1:C4"), { sheet: "Q1 '25", range: 'A1:C4' });
  assert.equal(cellsLabel({ sheet: 'Data', range: 'A2:E5' }), 'Data!A2:E5');
  assert.equal(cellsLabel({}), '');
});

test('dragging an arrow end snaps to categories; the middle moves the whole arrow', () => {
  const s = normalizeSpec({ type: 'bar', categories: ['A', 'B', 'C', 'D', 'E'], series: [{ name: 'X', values: [1, 2, 3, 4, 5] }], decorations: [{ type: 'cagr', from: 0, to: 2 }] });
  const { guides } = layout(s);
  const c = guides!.centers!;
  assert.equal(c.length, 5);
  // The left end to just past D: past the other end, so the arrow still points right; never onto it.
  assert.deepEqual(dragDecoration(s, guides, 0, c[0])!(c[1] - 1, 0).decorations, [{ type: 'cagr', from: 1, to: 2 }]);
  assert.deepEqual(dragDecoration(s, guides, 0, c[0])!(c[3] + 1, 0).decorations, [{ type: 'cagr', from: 2, to: 3 }]);
  assert.deepEqual(dragDecoration(s, guides, 0, c[0])!(c[2], 0).decorations, [{ type: 'cagr', from: 0, to: 2 }]);
  // From the middle, two columns right: the arrow keeps its span, and stops at the last column.
  assert.deepEqual(dragDecoration(s, guides, 0, c[1])!(c[3], 0).decorations, [{ type: 'cagr', from: 2, to: 4 }]);
  assert.deepEqual(dragDecoration(s, guides, 0, c[1])!(c[4] + 99, 0).decorations, [{ type: 'cagr', from: 2, to: 4 }]);
  assert.equal(s.decorations![0].type === 'cagr' && s.decorations![0].from, 0, 'the chart itself is not changed');
});

test('dragging a value line gives round values on the axis', () => {
  const s = normalizeSpec({ type: 'bar', categories: ['A', 'B'], series: [{ name: 'X', values: [40, 100] }], decorations: [{ type: 'valueLine', value: 50, label: 'Average' }] });
  const { guides } = layout(s);
  const v = guides!.value!;
  assert.equal(v.axis, 'y');
  const mid = (v.at[0] + v.at[1]) / 2;
  const d = dragDecoration(s, guides, 0, 0)!(0, mid).decorations![0];
  assert.deepEqual(d, { type: 'valueLine', value: (v.is[0] + v.is[1]) / 2, label: undefined });
  assert.equal(valueAt(v, v.at[1] - 1000), v.is[1], 'kept on the axis');
  assert.equal(valueAt({ axis: 'x', at: [0, 100], is: [0, 1_500_000] }, 33.3333), 500_000);
  // Horizontal bars: the value runs across.
  assert.equal(layout({ ...s, orientation: 'horizontal' }).guides?.value?.axis, 'x');
  // Charts without annotations have nothing to drag.
  assert.equal(dragDecoration(s, undefined, 0, 0), null);
});

test('each chart type offers only the settings it can show', () => {
  const by = (fn: (s: ChartSpec) => unknown) => CHOICES.filter((c) => fn(choose(columns(), c.key))).map((c) => c.key);
  assert.deepEqual(by(canTotal), ['stacked', 'percent', 'bar-stacked', 'bar-percent', 'mekko', 'mekko-units', 'pie', 'doughnut'], 'totals: stacks, 100% columns, Mekkos and pies; not clustered');
  assert.deepEqual(by(canValueLine), ['stacked', 'clustered', 'bar', 'bar-stacked', 'line', 'area', 'waterfall'], 'value lines: value axes in units');
  assert.deepEqual(by(sharesOnly), ['percent', 'bar-percent', 'area-percent', 'pie', 'doughnut'], 'only shares: just decimals');
  // Values beside the shares, or a total in the middle shown as a value: the whole number format.
  const pie = choose(columns(), 'pie');
  assert.equal(sharesOnly({ ...pie, labels: { ...pie.labels, show: 'both' } }), false);
  assert.equal(sharesOnly({ ...pie, labels: { ...pie.labels, totals: true } }), false);
  assert.equal(sharesOnly({ ...pie, labels: { ...pie.labels, totals: true, totalsShow: 'percent' } }), true);
  assert.deepEqual(by((s) => legendKind(s) === 'none'), ['waterfall', 'gantt']);
  // Off and Beside wherever names can sit beside the data; Mekkos and pies included.
  assert.deepEqual(
    by((s) => legendOptions(s).some(([k]) => k === 'series')),
    ['stacked', 'percent', 'line', 'area', 'area-percent', 'mekko', 'mekko-units', 'pie', 'doughnut'],
  );
  assert.ok(CHOICES.every((c) => legendKind(choose(columns(), c.key)) === 'none' || legendOptions(choose(columns(), c.key))[0][0] === 'none'));
  const waterfall = choose(columns(), 'waterfall');
  assert.equal(toggleLegend(waterfall), false);
  assert.equal(addDecoration(choose(columns(), 'percent'), 'valueLine'), false);
});

test('Mekkos and pies say when they drop negative numbers', () => {
  const mekko = choose(columns(), 'mekko');
  assert.deepEqual(dataWarnings(mekko), []);
  mekko.series![0].values[1] = -4;
  assert.match(dataWarnings(mekko)[0], /one counts as zero/);
  mekko.series!.forEach((x) => (x.values = x.values.map(() => -1)));
  assert.match(dataWarnings(mekko)[0], /nothing else/);
  assert.deepEqual(dataWarnings({ ...mekko, type: 'bar' }), []);
});

test('shapes selected on the slide open the menu of their group or element', () => {
  const s = normalizeSpec({ ...columns(), frame: { x: 0, y: 0, w: 600, h: 300 }, legend: 'bottom', decorations: [{ type: 'cagr', from: 0, to: 2 }] });
  const plans = planShapes(layout(s), s.frame!, {}, s)!;
  const names = (group: string) => plans.filter((p) => p.group === group).map((p) => p.name!);
  // A whole series, its labels, the legend, one annotation.
  assert.deepEqual(partOf(plans, names('Series: EU'), 'Series: EU'), { target: { role: 'point', ref: { s: 0, p: -1 } }, scope: 'all' });
  assert.deepEqual(partOf(plans, names('Labels: US'), 'Labels: US'), { target: { role: 'label', ref: { s: 1, p: 0 } }, scope: 'series' });
  assert.deepEqual(partOf(plans, names('Legend'), 'Legend')?.target, { role: 'legend' });
  assert.deepEqual(partOf(plans, names('CAGR 1'), 'CAGR 1'), { target: { role: 'decoration', index: 0 }, scope: 'one' });
  // One shape: that element.
  assert.deepEqual(partOf(plans, ['EU 2024'], 'Series: EU'), { target: { role: 'point', ref: { s: 0, p: 1 } }, scope: 'one' });
  assert.deepEqual(partOf(plans, ['Label US 2025'], 'Labels: US'), { target: { role: 'label', ref: { s: 1, p: 2 } }, scope: 'one' });
  assert.deepEqual(partOf(plans, ['Category 2024'], 'Category labels'), { target: { role: 'category-axis', index: 1 }, scope: 'one' });
  // Not the chart's (renamed by hand) or its invisible frame.
  assert.equal(partOf(plans, ['Rectangle 7']), null);
  assert.equal(partOf(plans, ['DATUM frame']), null);
  assert.equal(groupLabel('Series: EU'), 'EU');
  assert.equal(groupLabel('Labels: EU'), 'EU labels');
  assert.equal(groupLabel('Legend'), 'Legend');
});

test('the pane is dark on dark Office themes', () => {
  // Office's Black and Dark Grey themes, then White and Colorful.
  assert.equal(isDark('#262626'), true);
  assert.equal(isDark('#0A0A0A'), true);
  assert.equal(isDark('#FFFFFF'), false);
  assert.equal(isDark('#E6E6E6'), false);
  assert.equal(isDark('262626'), true);
  assert.equal(isDark(undefined), false);
  assert.equal(isDark('dark'), false);
});
