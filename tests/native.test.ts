/**
 * Native shape plans: what the task pane draws with PowerPoint's shape API
 * to update charts in place.
 */
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { layout } from '../src/charts/index.ts';
import { normalizeSpec } from '../src/core/spec.ts';
import { DEFAULT_THEME } from '../src/core/theme.ts';
import type { ChartSpec } from '../src/core/types.ts';
import { ANCHOR, angleUnits, apiAngle, changedShapes, chartName, mapFrame, planShapes, ratioScale, signatures } from '../src/pptx/native.ts';

const frame = { x: 40, y: 100, w: 600, h: 320 };
const plan = (spec: ChartSpec) => {
  const s = normalizeSpec({ ...spec, frame });
  return planShapes(layout(s, DEFAULT_THEME), frame);
};

test('column chart becomes rectangles and text boxes, anchored to its frame', () => {
  const shapes = plan({ type: 'bar', variant: 'stacked', categories: ['2024', '2025'], series: [{ name: 'EU', values: [3, 4] }, { name: 'US', values: [2, 5] }] })!;
  assert.deepEqual(shapes[0], { geometry: 'Rectangle', left: 40, top: 100, width: 600, height: 320, name: ANCHOR });
  assert.equal(shapes.filter((s) => s.geometry === 'Rectangle' && s.fill).length, 4 + 2); // bars + legend swatches
  const labels = shapes.filter((s) => s.geometry === 'TextBox').map((s) => s.text!.value);
  assert.ok(['3', '4', '2', '5', '9', '2024', 'EU'].every((t) => labels.includes(t)));
  assert.ok(shapes.every((s) => s.left >= 0 && s.width >= 0 && s.height >= 0));
});

test('lines become straight segments; rising ones use the inverse line shape', () => {
  const shapes = plan({ type: 'line', categories: ['a', 'b', 'c'], series: [{ name: 's', values: [1, 3, 2] }] })!;
  const segments = shapes.filter((s) => s.geometry === 'Line' || s.geometry === 'LineInverse');
  const series = segments.filter((s) => s.line!.weight === DEFAULT_THEME.chart.lineWidth);
  assert.deepEqual(
    series.map((s) => s.geometry),
    ['LineInverse', 'Line'],
  );
  assert.ok(series.every((s) => s.height > 0 && s.width > 0));
});

test('CAGR arrows get a triangle head; Gantt milestones are diamonds', () => {
  const cagr = plan({ type: 'bar', categories: ['a', 'b', 'c'], series: [{ name: 's', values: [1, 2, 3] }], decorations: [{ type: 'cagr', from: 0, to: 2 }] })!;
  assert.equal(cagr.filter((s) => s.geometry === 'FlowChartMerge').length, 1);
  assert.ok(cagr.some((s) => s.geometry === 'RoundRectangle' && s.text?.value.startsWith('CAGR')));
  const gantt = plan({ type: 'gantt', tasks: [{ name: 'Build', start: '2026-03-02', end: '2026-04-30' }, { name: 'Go', start: '2026-05-04' }] })!;
  assert.equal(gantt.filter((s) => s.geometry === 'Diamond').length, 1);
});

test('filled areas (and pies without adjustments) need the slide fallback', () => {
  assert.equal(plan({ type: 'pie', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] }), null);
  assert.equal(plan({ type: 'area', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] }), null);
});

test('frame follows a group the user moved and resized', () => {
  // Drawn at (40,100) 600x320 with labels overhanging by 10pt on the left; now moved and 1.5x wider.
  assert.deepEqual(mapFrame(frame, { x: 30, y: 100, w: 610, h: 320 }, { x: 100, y: 50, w: 915, h: 320 }), { x: 115, y: 50, w: 900, h: 320 });
});

const piePlan = (variant: 'pie' | 'doughnut', values: number[]) => {
  const s = normalizeSpec({ type: 'pie', variant, categories: values.map((_, i) => `c${i}`), series: [{ name: 's', values }], frame });
  return planShapes(layout(s, DEFAULT_THEME), frame, { adjustments: true })!;
};

test('pie slices become Pie shapes opened by adjustments, doughnuts Block Arcs', () => {
  const pie = piePlan('pie', [3, 1]);
  const slices = pie.filter((p) => p.geometry === 'Pie');
  assert.equal(slices.length, 2);
  // 12 o'clock is 270° from 3 o'clock; 75% ends at 9 o'clock (180°).
  assert.deepEqual(slices.map((p) => p.adjust!.angles), [[270, 180], [180, 270]]);
  assert.equal(slices[0].width, slices[0].height);
  const ring = piePlan('doughnut', [1, 1]).filter((p) => p.geometry === 'BlockArc');
  assert.equal(ring.length, 2);
  assert.ok(ring[0].adjust!.ring! > 0 && ring[0].adjust!.ring! < 0.5);
  // A single slice is a whole circle.
  assert.equal(piePlan('pie', [5]).filter((p) => p.geometry === 'Ellipse').length, 1);
  assert.equal(piePlan('doughnut', [5]).filter((p) => p.geometry === 'Donut').length, 1);
});

test("adjustment units are learned from a preset's default", () => {
  // File format: 60000ths of a degree; VBA: degrees, maybe signed; or radians.
  assert.deepEqual(angleUnits(16200000, 270), { scale: 60000, signed: false });
  assert.deepEqual(angleUnits(270, 270), { scale: 1, signed: false });
  assert.deepEqual(angleUnits(-90, 270), { scale: 1, signed: true });
  assert.deepEqual(angleUnits((3 * Math.PI) / 2, 270), { scale: Math.PI / 180, signed: false });
  assert.equal(angleUnits(12345, 270), null);
  assert.equal(apiAngle(270, { scale: 1, signed: true }), -90);
  assert.equal(apiAngle(90, { scale: 60000, signed: false }), 5400000);
  assert.equal(ratioScale(25000), 100000);
  assert.equal(ratioScale(0.25), 1);
  assert.equal(ratioScale(7), null);
});

test('an update changes only the shapes that differ', () => {
  const spec = (values: number[], title?: string) => normalizeSpec({ type: 'bar', title, categories: ['a', 'b', 'c'], series: [{ name: 's', values }], frame });
  const before = planShapes(layout(spec([1, 2, 3]), DEFAULT_THEME), frame)!;
  const sig = signatures(before);
  assert.deepEqual(changedShapes(sig, before), []);
  // A new value moves one bar and its label (the scale stays: 3 is still the maximum).
  const after = planShapes(layout(spec([1, 2.5, 3]), DEFAULT_THEME), frame)!;
  const changed = changedShapes(sig, after)!;
  assert.ok(changed.length > 0 && changed.length < before.length / 2, `${changed.length} of ${before.length}`);
  // A title adds a shape: the chart is drawn anew.
  assert.equal(changedShapes(sig, planShapes(layout(spec([1, 2, 3], 'Revenue'), DEFAULT_THEME), frame)!), null);
  assert.equal(changedShapes(undefined, before), null);
});

test('chart groups are named for people, without ids', () => {
  assert.equal(chartName({ type: 'bar', id: 'c-123456' }), 'DATUM chart');
  assert.equal(chartName({ type: 'bar', title: 'Revenue\nby region' }), 'DATUM chart: Revenue by region');
});
