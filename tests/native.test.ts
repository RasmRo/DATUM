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
import { ANCHOR, mapFrame, planShapes } from '../src/pptx/native.ts';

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

test('pie slices and filled areas need the slide fallback', () => {
  assert.equal(plan({ type: 'pie', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] }), null);
  assert.equal(plan({ type: 'area', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] }), null);
});

test('frame follows a group the user moved and resized', () => {
  // Drawn at (40,100) 600x320 with labels overhanging by 10pt on the left; now moved and 1.5x wider.
  assert.deepEqual(mapFrame(frame, { x: 30, y: 100, w: 610, h: 320 }, { x: 100, y: 50, w: 915, h: 320 }), { x: 115, y: 50, w: 900, h: 320 });
});
