/**
 * Formatting changed by hand on the slide, read back into the spec, and the
 * element styles it becomes. Also table trimming and Mekko widths, which the
 * same round of fixes changed.
 */
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { findMoves, matchShapes } from '../src/addin/draw.ts';
import { layout } from '../src/charts/index.ts';
import { normalizeSpec } from '../src/core/spec.ts';
import { DEFAULT_THEME } from '../src/core/theme.ts';
import type { ChartSpec, Node } from '../src/core/types.ts';
import { tableToData } from '../src/data/table.ts';
import { applyEdits, findEdits, findRemoved, type FoundShape, reshapes } from '../src/pptx/handedits.ts';
import { planGroups, planShapes, type ShapePlan } from '../src/pptx/native.ts';

const frame = { x: 40, y: 80, w: 600, h: 300 };
const chart = (): ChartSpec =>
  normalizeSpec({
    type: 'bar',
    variant: 'clustered',
    axis: { line: true, categories: true },
    categories: ['A', 'B', 'C'],
    series: [
      { name: 'X', values: [1, 2, 3] },
      { name: 'Y', values: [2, 3, 4] },
    ],
    frame,
  });
const plansOf = (s: ChartSpec) => planShapes(layout(s, DEFAULT_THEME), frame, {}, s)!;

/** The shapes as PowerPoint reports them, untouched. */
function asDrawn(plans: ShapePlan[]): FoundShape[] {
  return plans.map((p) => ({
    fill: p.fill ?? null,
    line: p.line ? { color: p.line.color, weight: p.line.weight, dash: p.line.dash === 'dot' ? 'dot' : p.line.dash ? 'dash' : 'solid' } : null,
    font: p.text ? { color: p.text.color, size: p.text.size, bold: p.text.bold } : undefined,
  }));
}

test('nothing changed by hand, nothing to keep', () => {
  const plans = plansOf(chart());
  assert.deepEqual(findEdits(plans, asDrawn(plans)), []);
});

test('a recoloured bar becomes its point colour; a whole series alike, the series colour', () => {
  const s = chart();
  const plans = plansOf(s);
  const found = asDrawn(plans);
  const bar = (si: number, p: number) => plans.findIndex((x) => x.of?.ref?.s === si && x.of.ref.p === p && x.fill);
  found[bar(0, 1)]!.fill = '#ff0000';
  [0, 1, 2].forEach((p) => (found[bar(1, p)]!.fill = '#00AA00'));
  const edits = findEdits(plans, found);
  const after = applyEdits(s, edits);
  assert.deepEqual(after.series![0].pointColors, [null, '#FF0000', null]);
  assert.equal(after.series![1].color, '#00AA00');
  assert.equal(after.series![1].pointColors, undefined);
});

test('a line restyled by hand becomes the style of its role; one bold label only of that label', () => {
  const s = chart();
  const plans = plansOf(s);
  const found = asDrawn(plans);
  const base = plans.findIndex((p) => p.of?.role === 'baseline');
  found[base]!.line = { color: found[base]!.line!.color, weight: 2.5, dash: 'dot' };
  const label = plans.findIndex((p) => p.of?.role === 'category-axis' && p.of.index === 1);
  found[label]!.font = { ...found[label]!.font!, bold: true };
  const after = applyEdits(s, findEdits(plans, found));
  assert.deepEqual(after.style?.elements, { baseline: { width: 2.5, dash: 'dot' }, 'category-axis:1': { bold: true } });

  // The new look is drawn: a thick dotted baseline, and B (only) in bold.
  const nodes = layout(after, DEFAULT_THEME).nodes;
  const line = nodes.find((n) => n.role === 'baseline') as Extract<Node, { kind: 'line' }>;
  assert.equal(line.width, 2.5);
  assert.equal(line.dash, 'dot');
  const labels = nodes.filter((n) => n.role === 'category-axis') as Array<Extract<Node, { kind: 'text' }>>;
  assert.deepEqual(
    labels.map((l) => [l.text, Boolean(l.bold)]),
    [
      ['A', false],
      ['B', true],
      ['C', false],
    ],
  );
  // Drawn again from the new spec, the shapes match what is on the slide: nothing more to keep.
  const again = plansOf(after);
  assert.deepEqual(findEdits(again, asDrawn(again)), []);
});

test('a change made in DATUM since is newer than the hand edit', () => {
  const stored = chart();
  const plans = plansOf(stored);
  const found = asDrawn(plans);
  found[plans.findIndex((x) => x.of?.ref?.s === 0 && x.of.ref.p === 0 && x.fill)]!.fill = '#FF0000';
  const edits = findEdits(plans, found);
  // The pane recoloured another bar meanwhile: both are kept.
  const other = structuredClone(stored);
  other.series![0].pointColors = [null, null, 'accent3'];
  assert.deepEqual(applyEdits(other, edits, stored).series![0].pointColors, ['#FF0000', null, 'accent3']);
  // The pane recoloured the same bar: its choice stands.
  const same = structuredClone(stored);
  same.series![0].pointColors = ['accent3', null, null];
  assert.deepEqual(applyEdits(same, edits, stored).series![0].pointColors, ['accent3', null, null]);
});

test("the labels of one series formatted together become that series' look", () => {
  const s = chart();
  const plans = plansOf(s);
  const found = asDrawn(plans);
  plans.forEach((p, i) => {
    if (p.of?.role === 'label' && p.of.ref?.s === 1) found[i]!.font = { ...found[i]!.font!, color: '#FFFFFF', bold: true };
  });
  const edits = findEdits(plans, found);
  assert.deepEqual(edits, [{ kind: 'style', key: 'label:1', style: { color: '#FFFFFF', bold: true } }]);
  assert.equal(reshapes(edits), false, 'a new look is patched in place');
  const labels = layout(applyEdits(s, edits), DEFAULT_THEME).nodes.filter((n) => n.role === 'label') as Array<Extract<Node, { kind: 'text' }>>;
  assert.deepEqual(new Set(labels.filter((l) => l.ref?.s === 1).map((l) => l.color)), new Set(['#FFFFFF']));
  assert.ok(labels.filter((l) => l.ref?.s === 0).every((l) => l.color !== '#FFFFFF'), 'the other series keeps its look');
});

test('parts deleted on the slide: switched off, hidden one by one, annotations removed', () => {
  const s = normalizeSpec({ ...chart(), labels: { values: true }, legend: 'bottom', decorations: [{ type: 'cagr', from: 0, to: 2 }, { type: 'valueLine', value: 2 }] });
  const plans = plansOf(s);
  const present = plans.map(() => true);
  const drop = (pick: (p: ShapePlan) => boolean) => plans.forEach((p, i) => pick(p) && (present[i] = false));
  // Nothing deleted, nothing to do.
  assert.deepEqual(findRemoved(plans, present), []);
  drop((p) => p.of?.role === 'legend');
  drop((p) => p.of?.role === 'label' && p.of.ref?.s === 0 && p.of.ref.p === 2);
  drop((p) => p.of?.role === 'label' && p.of.ref?.s === 1);
  drop((p) => p.of?.role === 'decoration' && p.of.index === 0);
  const edits = findRemoved(plans, present);
  assert.deepEqual(edits, [
    { kind: 'off', part: 'legend' },
    { kind: 'hide', key: 'label:1' },
    { kind: 'hide', key: 'label:0:2' },
    { kind: 'remove', index: 0 },
  ]);
  assert.ok(reshapes(edits), 'deleted parts need the chart drawn again');
  const after = applyEdits(s, edits, s);
  assert.equal(after.legend, 'none');
  assert.deepEqual(after.style?.elements, { 'label:1': { hidden: true }, 'label:0:2': { hidden: true } });
  assert.deepEqual(after.decorations?.map((d) => d.type), ['valueLine']);
  // Every label gone: value labels off.
  drop((p) => p.of?.role === 'label');
  assert.ok(findRemoved(plans, present).some((e) => e.kind === 'off' && e.part === 'values'));
  // Bars come back: the data says they are there.
  drop((p) => !p.of?.role && !!p.of?.ref);
  assert.ok(!findRemoved(plans, present).some((e) => e.kind === 'hide' && !e.key.startsWith('label')));
});

test('a legend dragged on the slide becomes free; a dragged step stays where it was dropped', () => {
  const s = normalizeSpec({ ...chart(), decorations: [{ type: 'step', from: 0, to: 2 }] });
  const after = applyEdits(s, [{ kind: 'legendAt', x: 0.6, y: 0.1 }, { kind: 'stepAt', index: 0, at: 1.5 }], s);
  assert.equal(after.legend, 'free');
  assert.deepEqual(after.legendAt, { x: 0.6, y: 0.1 });
  assert.equal((after.decorations![0] as { at?: number }).at, 1.5);
  // The annotations changed in the pane meanwhile: the drag no longer points at the same arrow.
  const changed = { ...s, decorations: [] };
  assert.deepEqual(applyEdits(changed, [{ kind: 'stepAt', index: 0, at: 1.5 }], s).decorations, []);
});

test('on the slide, related shapes form named groups, each in one piece', () => {
  const s = normalizeSpec({ ...chart(), labels: { values: true }, legend: 'bottom', decorations: [{ type: 'cagr', from: 0, to: 2 }, { type: 'step', from: 0, to: 2 }] });
  const plans = plansOf(s);
  const groups = planGroups(plans);
  // Annotations are numbered per kind.
  assert.ok(groups.some((g) => g.name === 'CAGR 1'));
  const names = groups.map((g) => g.name);
  for (const want of ['Series: X', 'Series: Y', 'Labels: X', 'Labels: Y', 'Legend', 'Category labels', 'Step 1']) assert.ok(names.includes(want), `${want} in ${names}`);
  for (const g of groups) {
    assert.ok(g.members.length > 1, `${g.name} has more than one shape`);
    // Members next to each other: a group is one layer on the slide.
    assert.equal(g.members.at(-1)! - g.members[0] + 1, g.members.length, `${g.name} in one piece`);
  }
  const named = plans.map((p) => p.name).filter(Boolean);
  assert.equal(new Set(named).size, named.length, 'shape names are unique');
  assert.ok(plans.some((p) => p.group === 'Legend' && p.name?.endsWith(' marker')), 'legend swatches are named as markers');
  assert.ok(plans.some((p) => p.group === 'Step 1' && p.name?.endsWith(' arrowhead')));
});

test('a step arrow moved by its line, its head or its label: the chart is drawn around it', () => {
  const s = normalizeSpec({ ...chart(), decorations: [{ type: 'step', from: 0, to: 2 }] });
  const plans = plansOf(s);
  const boxes = () => plans.map((p) => ({ left: p.left, top: p.top, width: p.width, height: p.height }));
  const centers = layout(s, DEFAULT_THEME).guides!.centers!;
  const band = centers[1] - centers[0];
  const step = plans.map((p, i) => [p, i] as const).filter(([p]) => p.group === 'Step 1');
  const arrow = step.find(([p]) => p.geometry === 'Line' && p.width < 0.5 && p.height > 0.5)![1];
  const label = step.find(([p]) => p.text)![1];
  const at = (moved: number[], dx: number) => {
    const kids = boxes();
    for (const i of moved) kids[i].left += dx;
    return findMoves(s, DEFAULT_THEME, plans, kids);
  };
  // Nothing moved.
  assert.deepEqual(at([], 0), []);
  // The arrow line alone, one column to the left: the step stands a column further left.
  const before = (plans[arrow].left - plans[0].left - centers[0]) / band;
  const byLine = at([arrow], -band);
  assert.equal(byLine.length, 1);
  assert.equal(byLine[0].kind, 'stepAt');
  assert.ok(Math.abs((byLine[0] as { at: number }).at - (before - 1)) <= 0.051, `at ${JSON.stringify(byLine)}, was ${before}`);
  // The label alone, or the whole step: the same.
  assert.deepEqual(at([label], -band), byLine);
  assert.deepEqual(at(step.map(([, i]) => i), -band), byLine);
  // Up or down only: nothing to take in.
  const kids = boxes();
  kids[arrow].top += 20;
  assert.deepEqual(findMoves(s, DEFAULT_THEME, plans, kids), []);
});

test('shapes of a chart from an earlier version are matched by kind and place', () => {
  const plans = plansOf(chart());
  const kind = (g: string) => (g === 'Line' ? 'Line' : g === 'TextBox' ? 'TextBox' : 'GeometricShape');
  // As drawn before: default names, another order.
  const shapes = plans.map((p, i) => ({ name: `Shape ${i}`, type: kind(p.geometry), left: p.left + 0.3, top: p.top - 0.2, width: p.width, height: p.height })).reverse();
  const found = matchShapes(plans, shapes);
  found.forEach((f, i) => assert.equal(f?.name, `Shape ${i}`, `plan ${i} (${plans[i].name})`));
  // A shape that moved, or one of another kind, is not taken for the planned one.
  const moved = shapes.map((x) => ({ ...x }));
  moved.find((x) => x.name === 'Shape 3')!.left += 5;
  assert.equal(matchShapes(plans, moved)[3], undefined);
});

test('theme element styles apply to every chart; the chart wins', () => {
  const theme = { ...DEFAULT_THEME, elements: { gridline: { color: '#123456', width: 1 }, title: { size: 20 } } };
  const s = normalizeSpec({ ...chart(), title: 'T', axis: { gridlines: true }, style: { elements: { gridline: { width: 3 } } } });
  const nodes = layout(s, theme).nodes;
  const grid = nodes.find((n) => n.role === 'gridline') as Extract<Node, { kind: 'line' }>;
  assert.equal(grid.stroke, '#123456');
  assert.equal(grid.width, 3);
  assert.equal((nodes.find((n) => n.role === 'title') as Extract<Node, { kind: 'text' }>).size, 20);
});

test('a title row becomes the chart title; empty rows and columns around the data are left out', () => {
  const table = [
    ['Revenue 2023 - 2025', null, null, null],
    [null, '2023', null, '2025'],
    [null, null, null, null],
    ['EU', 12, null, 17],
  ];
  assert.deepEqual(tableToData(table, 'bar'), { title: 'Revenue 2023 - 2025', categories: ['2023', '2025'], series: [{ name: 'EU', values: [12, 17] }] });
  assert.deepEqual(tableToData([[null, null]], 'bar'), { categories: [], series: [] });
});

test('a Mekko with nothing positive keeps equal columns instead of collapsing', () => {
  const s = normalizeSpec({ type: 'mekko', categories: ['A', 'B', 'C'], series: [{ name: 'Costs', values: [-5, -6, -8] }] });
  const labels = layout(s, DEFAULT_THEME).nodes.filter((n) => n.role === 'category-axis' && n.kind === 'text') as Array<Extract<Node, { kind: 'text' }>>;
  const centres = labels.slice(0, 3).map((l) => l.x + l.w / 2);
  assert.ok(Math.abs(centres[1] - centres[0] - (centres[2] - centres[1])) < 0.01, `equal spacing: ${centres}`);
});

test('a line series drawn thicker or dashed by hand keeps that look', () => {
  const s = normalizeSpec({ type: 'line', categories: ['A', 'B', 'C'], series: [{ name: 'X', values: [1, 2, 3] }, { name: 'Y', values: [2, 1, 2] }], frame });
  const plans = plansOf(s);
  const found: Array<FoundShape | undefined> = plans.map((p) => {
    const f: FoundShape = { fill: p.fill ?? null, line: p.line ? { color: p.line.color, weight: p.line.weight, dash: 'solid' } : null };
    // Every segment of series X: 2.5 pt, dashed.
    if (p.of?.ref?.s === 0 && p.of.ref.p === -1 && f.line) f.line = { ...f.line, weight: 2.5, dash: 'dash' };
    return f;
  });
  const after = applyEdits(s, findEdits(plans, found));
  assert.deepEqual(after.series![0].lineStyle, { width: 2.5, dash: 'dash' });
  assert.equal(after.series![1].lineStyle, undefined);
});
