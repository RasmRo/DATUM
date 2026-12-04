/**
 * Chart features added together: log and broken value axes, the secondary
 * axis, free and multi-column legends, series named beside them, step
 * arrows, hidden elements, saved designs, the role tints and snapping of
 * frames around linked cells in Excel, and the messages DATUM Desktop
 * relays for copying, writing and unlinking.
 */
import assert from 'node:assert/strict';
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
import type { AgentEnv } from '../src/addin/agent.ts';
import { answerCopilot } from '../src/addin/copilot.ts';
import { addBreak, addStep, cutBar, setHidden } from '../src/addin/edits.ts';
import { roleBlocks, snapSpan, tintKeys } from '../src/addin/excel.ts';
import { atOf, xAt } from '../src/charts/axes.ts';
import { layout } from '../src/charts/index.ts';
import { toSvg } from '../src/render/svg.ts';
import { contrastText } from '../src/core/theme.ts';
import { planShapes } from '../src/pptx/native.ts';
import { readOfficeFonts } from '../src/pptx/officetheme.ts';
import { NS, parseXml } from '../src/ooxml/xml.ts';
import { Deck } from '../src/pptx/deck.ts';
import { applyDesign, designKey, designOf, polish, restyle } from '../src/core/design.ts';
import { normalizeSpec, SpecError } from '../src/core/spec.ts';
import { DEFAULT_THEME } from '../src/core/theme.ts';
import type { ChartSpec, Node, Scene } from '../src/core/types.ts';
import { cellRoles } from '../src/data/table.ts';
import { NoDesktop } from '../src/desktop/agent.ts';
import { COPILOT_ACTIONS, copilotPackage } from '../src/desktop/copilot.ts';
import type { DesktopEvent } from '../src/desktop/protocol.ts';
import { Hub } from '../src/desktop/hub.ts';
import { type Ask, handle } from '../src/mcp/server.ts';
import * as ops from '../src/node/ops.ts';

type Text = Extract<Node, { kind: 'text' }>;
const scene = (s: ChartSpec): Scene => layout(normalizeSpec(s), DEFAULT_THEME);
const texts = (s: ChartSpec | Scene, role: string, index?: number) =>
  ('nodes' in s ? s : scene(s)).nodes.filter((n): n is Text => n.kind === 'text' && n.role === role && (index === undefined || n.index === index));
const number = (t: string) => Number(t.replace(/[^\d.-]/g, ''));
const invalid = (s: ChartSpec) => assert.throws(() => normalizeSpec(s), SpecError);

test('a log axis ticks at powers of ten; only charts that can show one take it', () => {
  const ticks = texts({ type: 'line', categories: ['a', 'b', 'c'], series: [{ name: 'x', values: [2, 300, 40000] }], axis: { value: true, scale: 'log' } }, 'value-axis').map((t) =>
    number(t.text),
  );
  assert.ok(ticks.length >= 4, `ticks: ${ticks}`);
  for (const v of ticks) assert.ok([1, 2, 5].includes(Number((v / 10 ** Math.floor(Math.log10(v))).toFixed(6))), `${v} is not a log tick`);
  assert.ok(ticks.includes(100) && ticks.includes(10000));
  invalid({ type: 'line', categories: ['a'], series: [{ name: 'x', values: [1] }], axis: { scale: 'cubic' as 'log' } });
});

test('an axis break leaves out the cut range and needs from below to', () => {
  const s: ChartSpec = { type: 'bar', categories: ['A', 'B', 'C'], series: [{ name: 'x', values: [10, 12, 100] }], axis: { value: true, break: { from: 20, to: 90 } } };
  const ticks = texts(s, 'value-axis').map((t) => number(t.text));
  assert.ok(ticks.some((v) => v <= 20) && ticks.some((v) => v >= 90), `ticks: ${ticks}`);
  assert.ok(!ticks.some((v) => v > 20 && v < 90), `no tick inside the break: ${ticks}`);
  invalid({ ...s, axis: { break: { from: 90, to: 20 } } });
});

test('a series on the secondary axis gets its own ticks at the right', () => {
  const s: ChartSpec = {
    type: 'bar',
    categories: ['2023', '2024', '2025'],
    series: [
      { name: 'Revenue', values: [120, 140, 175] },
      { name: 'Margin', values: [8.5, 9.1, 11.2], type: 'line', axis: 'secondary' },
    ],
    axis: { value: true, secondaryTitle: '%' },
  };
  const sc = scene(s);
  const left = texts(sc, 'value-axis', 0);
  const right = texts(sc, 'value-axis', 1);
  assert.ok(right.length >= 2, 'secondary ticks');
  assert.ok(Math.min(...right.map((t) => t.x)) > Math.max(...left.map((t) => t.x + t.w)), 'right of the primary ticks');
  assert.ok(Math.max(...right.map((t) => number(t.text))) < 50, 'secondary ticks follow the margin values');
  invalid({ ...s, series: [s.series![0], { ...s.series![1], axis: 'third' as 'secondary' }] });
});

test('legends: one entry per row, or put anywhere', () => {
  const series = ['North', 'South', 'West'].map((name, i) => ({ name, values: [i + 1, i + 2] }));
  const rows = texts({ type: 'bar', variant: 'stacked', categories: ['a', 'b'], series, legendColumns: 1 }, 'legend');
  assert.equal(new Set(rows.map((t) => Math.round(t.y))).size, 3, 'three rows');
  assert.equal(new Set(rows.map((t) => Math.round(t.x))).size, 1, 'one column');

  const free = scene({ type: 'bar', variant: 'stacked', categories: ['a', 'b'], series, legend: 'free', legendAt: { x: 0.5, y: 0.5 } });
  const box = free.guides!.legend!;
  assert.ok(Math.abs(box.x - free.w * 0.5) < 1 && Math.abs(box.y - free.h * 0.5) < 1, `legend at ${box.x},${box.y}`);
  // Without a place, a free legend starts top right.
  assert.deepEqual(normalizeSpec({ type: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }], legend: 'free' }).legendAt, { x: 0.7, y: 0.05 });
  invalid({ type: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }], legendColumns: 0 });
});

test('series named beside them: at the ends of lines, without overlapping', () => {
  const s: ChartSpec = {
    type: 'line',
    legend: 'series',
    categories: ['2021', '2022', '2023'],
    series: [
      { name: 'North', values: [10, 12, 15] },
      { name: 'South', values: [10, 12, 15.2] },
      { name: 'East', values: [3, 4, 5] },
    ],
  };
  const names = texts(s, 'legend').sort((a, b) => a.y - b.y);
  assert.deepEqual(names.map((t) => t.text).sort(), ['East', 'North', 'South']);
  const end = Math.max(...scene(s).nodes.filter((n) => n.kind === 'line' && n.role !== 'baseline' && n.role !== 'gridline').map((n) => Math.max((n as { x1: number }).x1, (n as { x2: number }).x2)));
  for (const t of names) assert.ok(t.x >= end - 1, `${t.text} beside the line ends`);
  for (let i = 1; i < names.length; i++) assert.ok(names[i].y - names[i - 1].y >= names[i].size * 0.9, `${names[i - 1].text} and ${names[i].text} overlap`);
  // Charts that can't name series beside them fall back to a legend.
  assert.equal(normalizeSpec({ ...s, type: 'bar', orientation: 'horizontal', variant: 'clustered' }).legend, 'bottom');
});

test('a step arrow goes from one column or segment to another', () => {
  const s: ChartSpec = {
    type: 'bar',
    variant: 'stacked',
    categories: ['2021', '2022', '2023'],
    series: [
      { name: 'Core', values: [40, 50, 60] },
      { name: 'New', values: [2, 10, 20] },
    ],
    decorations: [{ type: 'step', from: 0, fromSeries: 0, to: 2, toSeries: 1 }],
  };
  const label = texts(s, 'decoration').map((t) => t.text);
  // From the top of Core in 2021 (40) to the top of New in 2023 (80).
  assert.ok(label.some((t) => t.includes('+40')), `label: ${label}`);
  invalid({ ...s, decorations: [{ type: 'step', from: 1, fromSeries: 0, to: 1, toSeries: 0 }] });
  invalid({ ...s, decorations: [{ type: 'step', from: 0, fromSeries: 5, to: 2 }] });

  const edited = normalizeSpec({ ...s, decorations: [] });
  assert.equal(addStep(edited, { s: 0, p: 1 }, { s: 0, p: 1 }), false);
  assert.ok(addStep(edited, { s: 0, p: 0 }, { s: 1, p: 1 }));
  assert.deepEqual(edited.decorations, [{ type: 'step', from: 0, to: 1, fromSeries: 0, toSeries: 1 }]);
  const bridge = normalizeSpec({ type: 'waterfall', categories: ['a', 'b', 'c'], series: [{ name: 'x', values: [10, 5, '='] }] });
  assert.ok(addStep(bridge, { s: 0, p: 0 }, { s: 0, p: 2 }));
  assert.deepEqual(bridge.decorations, [{ type: 'step', from: 0, to: 2, fromSeries: undefined, toSeries: undefined }]);
});

test('a step arrow can stand anywhere along the chart', () => {
  const centers = [100, 200, 300, 400];
  assert.equal(xAt(centers, 1.5), 250);
  assert.equal(atOf(centers, 250), 1.5);
  assert.equal(atOf(centers, xAt(centers, 2.37)), 2.4, 'rounded to tenths');
  const s: ChartSpec = {
    type: 'bar',
    variant: 'stacked',
    categories: ['2021', '2022', '2023', '2024'],
    series: [{ name: 'Core', values: [40, 50, 60, 70] }],
    decorations: [{ type: 'step', from: 0, to: 3, at: 1.5 }],
  };
  const drawn = scene(s);
  const mid = xAt(drawn.guides!.centers!, 1.5);
  // The arrow itself stands where it was put: a vertical line there.
  const upright = drawn.nodes.filter((n): n is Extract<Node, { kind: 'line' }> => n.kind === 'line' && n.role === 'decoration' && Math.abs(n.x1 - n.x2) < 0.01);
  assert.ok(upright.some((n) => Math.abs(n.x1 - mid) < 0.5), `arrow at ${upright.map((n) => n.x1)}, wanted ${mid}`);
  // The level lines reach the arrow exactly.
  const across = drawn.nodes.filter((n): n is Extract<Node, { kind: 'line' }> => n.kind === 'line' && n.role === 'decoration' && Math.abs(n.y1 - n.y2) < 0.01);
  for (const n of across) assert.ok([n.x1, n.x2].some((x) => Math.abs(x - mid) < 0.01), `level line ends at the arrow: ${n.x1}..${n.x2}`);
});

test('pies and doughnuts: Off names nothing, Beside names the slices, the middle holds total and text', () => {
  const pie: ChartSpec = { type: 'pie', variant: 'doughnut', categories: ['North', 'South'], series: [{ name: 'Sales', values: [30, 70] }] };
  const all = (x: ChartSpec) => scene(x).nodes.filter((n): n is Text => n.kind === 'text').map((t) => t.text).join(' | ');
  const off = all({ ...pie, legend: 'none' });
  assert.ok(!/North|South/.test(off), `no names with legend off: ${off}`);
  assert.ok(/North/.test(all({ ...pie, legend: 'series' })) && texts({ ...pie, legend: 'series' }, 'legend').length === 0, 'Beside names the slices instead of a legend');
  assert.equal(texts({ ...pie, legend: 'bottom' }, 'legend').length, 2);
  // The middle: the total in bold above the text.
  const middle = scene({ ...pie, labels: { totals: true }, center: 'Revenue 2025' });
  const total = texts(middle, 'total')[0];
  const words = texts(middle, 'center')[0];
  assert.equal(total.text, '100');
  assert.ok(total.bold);
  assert.equal(words.text, 'Revenue 2025');
  assert.ok(words.y > total.y, 'text under the total');
  // A pie gets a disc behind its middle.
  assert.ok(scene({ ...pie, variant: undefined, center: 'All' }).nodes.some((n) => n.kind === 'ellipse' && n.role === 'center'));
  assert.ok(!scene({ ...pie, variant: undefined }).nodes.some((n) => n.role === 'center'));
});

test('a free legend is drawn on top; Mekko names its segments beside them unless told otherwise', () => {
  const series = ['North', 'South'].map((name, i) => ({ name, values: [i + 1, i + 2] }));
  const free = scene({ type: 'bar', variant: 'stacked', categories: ['a', 'b'], series, legend: 'free', legendAt: { x: 0.3, y: 0.3 } });
  const last = free.nodes.slice(-4);
  assert.ok(last.every((n) => n.role === 'legend'), `last nodes: ${last.map((n) => n.role)}`);
  const mekko: ChartSpec = { type: 'mekko', categories: ['a', 'b'], series };
  assert.equal(normalizeSpec(mekko).legend, 'series');
  const bars = scene(mekko).nodes.filter((n): n is Extract<Node, { kind: 'rect' }> => n.kind === 'rect' && !n.role);
  const right = Math.max(...bars.map((r) => r.x + r.w));
  assert.deepEqual(texts(mekko, 'legend').map((t) => [t.text, t.x >= right]), [['North', true], ['South', true]], 'named beside the last column');
  const below = Math.max(...bars.map((r) => r.y + r.h));
  assert.ok(texts({ ...mekko, legend: 'bottom' }, 'legend').every((t) => t.y >= below), 'a legend below');
  assert.equal(texts({ ...mekko, legend: 'none' }, 'legend').length, 0);
});

test('single totals and labels can be deleted and brought back', () => {
  const s = normalizeSpec({
    type: 'bar',
    variant: 'stacked',
    categories: ['a', 'b', 'c'],
    series: [
      { name: 'x', values: [1, 2, 3] },
      { name: 'y', values: [4, 5, 6] },
    ],
  });
  assert.equal(texts(s, 'total').length, 3);
  setHidden(s, 'total:1', true);
  assert.deepEqual(
    texts(s, 'total').map((t) => t.text),
    ['5', '9'],
  );
  setHidden(s, 'total:1', false);
  assert.equal(s.style?.elements?.['total:1'], undefined);
  assert.equal(texts(s, 'total').length, 3);
});

test('cutting one tall bar breaks the axis between it and the next tallest', () => {
  const s = normalizeSpec({ type: 'bar', categories: ['A', 'B', 'C'], series: [{ name: 'x', values: [10, 12, 100] }] });
  assert.ok(cutBar(s, { s: 0, p: 2 }));
  const cut = (s.axis as { break: { from: number; to: number } }).break;
  assert.ok(cut.from > 12 && cut.to < 100 && cut.from < cut.to, JSON.stringify(cut));
  normalizeSpec(s);
  assert.equal(cutBar(normalizeSpec({ type: 'bar', categories: ['A', 'B'], series: [{ name: 'x', values: [10, 12] }] }), { s: 0, p: 1 }), false);
});

test('saved designs: kept per kind, filled into new charts, applied to all', () => {
  assert.equal(designKey({ type: 'bar' }), 'bar:clustered');
  assert.equal(designKey({ type: 'bar', variant: 'stacked', orientation: 'horizontal' }), 'bar:stacked:h');
  assert.equal(designKey({ type: 'line' }), 'line');
  const styled = normalizeSpec({
    type: 'bar',
    variant: 'stacked',
    categories: ['a'],
    series: [{ name: 'x', values: [1], color: 'accent3' }, { name: 'y', values: [2] }],
    labels: { decimals: 1, scale: 'millions' },
    legend: 'right',
    title: 'Not part of a design',
    style: { elements: { total: { bold: true } } },
  });
  const design = designOf(styled);
  assert.equal(design.legend, 'right');
  assert.equal(design.labels?.decimals, 1);
  assert.equal((design.labels as { scale?: string }).scale, undefined, 'the number scale stays with the data');
  assert.deepEqual(design.colors, ['accent3', null]);
  assert.ok(!('title' in design));

  const theme = { defaults: { 'bar:stacked': design } };
  const fresh: ChartSpec = { type: 'bar', variant: 'stacked', categories: ['a'], series: [{ name: 'p', values: [1] }, { name: 'q', values: [2] }], legend: 'top' };
  const made = applyDesign(fresh, theme);
  assert.equal(made.legend, 'top', "the chart's own choice wins");
  assert.equal(made.labels?.decimals, 1);
  assert.equal(made.series![0].color, 'accent3');
  assert.deepEqual(made.style?.elements?.total, { bold: true });
  assert.equal(applyDesign({ type: 'line' }, theme).labels, undefined, 'other kinds keep theirs');
  assert.equal(restyle(normalizeSpec(fresh), design).legend, 'right', 'Apply to all replaces');
});

test('agents get finished-looking charts: units for large numbers, names beside lines', () => {
  const big = polish({ type: 'bar', categories: ['a', 'b'], series: [{ name: 'x', values: [1_250_000, 3_400_000] }] });
  assert.deepEqual(big.labels, { scale: 'millions', suffix: 'm', decimals: 1 });
  const set = polish({ type: 'bar', categories: ['a'], series: [{ name: 'x', values: [2e6] }], labels: { suffix: ' EUR' } });
  assert.equal(set.labels?.scale, undefined, 'an own unit stays');
  assert.equal(polish({ type: 'line', categories: ['a'], series: [{ name: 'x', values: [1] }, { name: 'y', values: [2] }] }).legend, 'series');
  assert.equal(polish({ type: 'line', categories: ['a'], series: [{ name: 'x', values: [1] }], legend: 'top' }).legend, 'top');
});

test('linked cells are told apart: title, categories, series names, values', () => {
  const table = [
    ['Revenue', null, null],
    [null, '2024', '2025'],
    ['EU', 1, 2],
    ['US', 3, 4],
  ];
  const roles = cellRoles(table, 'bar');
  assert.deepEqual(roles, [
    ['title', null, null],
    [null, 'category', 'category'],
    ['series', 'value', 'value'],
    ['series', 'value', 'value'],
  ]);
  assert.deepEqual(roleBlocks(roles), [
    { role: 'title', row: 0, col: 0, rows: 1, cols: 1 },
    { role: 'category', row: 1, col: 1, rows: 1, cols: 2 },
    { role: 'series', row: 2, col: 0, rows: 2, cols: 1 },
    { role: 'value', row: 2, col: 1, rows: 2, cols: 2 },
  ]);
  // Series in columns: the header row names series.
  assert.deepEqual(cellRoles(table.slice(1), 'bar', true)[0], [null, 'series', 'series']);
  // The tints those cells need, by address and colour (the block starting at A8), to compare with those in Excel.
  assert.deepEqual(tintKeys(roleBlocks(roles), 7, 0), ['A8|#FFEFC2', 'A10:A11|#D5F0DF', 'B10:C11|#F0F4FE', 'B9:C9|#D6E4FD'].sort());
});

test('a dragged frame snaps to the nearest cell edges', () => {
  const starts = [0, 10, 20, 30];
  const ends = [10, 20, 30, 40];
  assert.deepEqual(snapSpan(starts, ends, 12, 33), [1, 2]);
  assert.deepEqual(snapSpan(starts, ends, 0, 41), [0, 3]);
  // Squeezed to nothing: still two cells.
  assert.deepEqual(snapSpan(starts, ends, 21, 22), [2, 3]);
});

test('Desktop relays copied charts, new cell values and unlinked cells', () => {
  const dir = mkdtempSync(join(tmpdir(), 'datum-'));
  const book = join(dir, 'Data.xlsx');
  const hub = new Hub();
  const pp: DesktopEvent[] = [];
  const xl: DesktopEvent[] = [];
  hub.connect('p1', 'powerpoint', join(dir, 'Deck.pptx'), (e) => pp.push(e));
  hub.connect('x1', 'excel', book, (e) => xl.push(e));
  hub.copied('c_1');
  assert.deepEqual(pp.at(-1), { type: 'copied', id: 'c_1' });
  const table = [[null, '2024'], ['EU', 5]];
  assert.equal(hub.write(book, 'DATUM_c_1', table), true);
  assert.deepEqual(xl.at(-1), { type: 'write', name: 'DATUM_c_1', table });
  assert.equal(hub.write(join(dir, 'Other.xlsx'), 'DATUM_c_1', table), false, 'not open in Excel');
  hub.unlink(book, 'DATUM_c_1');
  assert.deepEqual(pp.at(-1), { type: 'unlink', source: book, name: 'DATUM_c_1' });
  hub.unlink(book, 'DATUM_c_1', true);
  assert.deepEqual(pp.at(-1), { type: 'unlink', source: book, name: 'DATUM_c_1', relink: true });
  hub.close();
});

test('MCP: previews come as pictures; new charts in files get designs and good looks', async () => {
  const live: Ask = async (op) => (op === 'decks' ? [{ doc: 'Deck.pptx', path: 'Deck.pptx', current: true }] : { svg: '<svg/>', png: 'data:image/png;base64,iVBORw0K' });
  const r = (await handle({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'datum_preview', arguments: {} } }, 'test', live)) as {
    result: { content: Array<{ type: string; data?: string; mimeType?: string; text?: string }> };
  };
  assert.deepEqual(r.result.content[0], { type: 'image', data: 'iVBORw0K', mimeType: 'image/png' });
  assert.equal(r.result.content[1].text, '<svg/>');

  const init = (await handle({ jsonrpc: '2.0', id: 2, method: 'initialize', params: {} }, 'test')) as { result: { instructions: string } };
  assert.match(init.result.instructions, /legend "series"/);

  const deck = join(mkdtempSync(join(tmpdir(), 'datum-')), 'deck.pptx');
  ops.setChart(deck, { id: 'first', type: 'line', categories: ['a'], series: [{ name: 'x', values: [1] }] });
  ops.setTheme(deck, { defaults: { 'bar:clustered': { labels: { negative: 'parentheses' } } } });
  const none: Ask = () => Promise.reject(new NoDesktop('DATUM Desktop is not running.'));
  await handle(
    { jsonrpc: '2.0', id: 3, method: 'tools/call', params: { name: 'datum_set_chart', arguments: { deck, spec: { id: 'rev', type: 'bar', categories: ['a', 'b'], series: [{ name: 'x', values: [2.5e6, 4e6] }] } } } },
    'test',
    none,
  );
  const made = ops.getChart(deck, 'rev').spec;
  assert.equal(made.labels?.negative, 'parentheses', 'the saved design');
  assert.equal(made.labels?.scale, 'millions', 'polished');
});

test('Copilot package: every action is in the manifest, the plugin and the pane', async () => {
  const zip = unzipSync(copilotPackage('https://localhost:32886/', '1.2.3', { color: new Uint8Array([1]), outline: new Uint8Array([2]) }));
  const read = (f: string) => JSON.parse(strFromU8(zip[f]));
  const names = COPILOT_ACTIONS.map((a) => a.name);
  const manifest = read('manifest.json');
  assert.equal(manifest.version, '1.2.3');
  assert.equal(manifest.extensions[0].runtimes[0].code.page, 'https://localhost:32886/taskpane.html');
  assert.deepEqual(
    manifest.extensions[0].runtimes[0].actions.filter((a: { type: string }) => a.type === 'executeDataFunction').map((a: { id: string }) => a.id),
    names,
  );
  const agent = read(manifest.copilotAgents.declarativeAgents[0].file);
  const plugin = read(agent.actions[0].file);
  assert.deepEqual(
    plugin.functions.map((f: { name: string }) => f.name),
    names,
  );
  assert.deepEqual(plugin.runtimes[0].run_for_functions, names);
  assert.ok(agent.instructions.length <= 8000);

  // The pane answers each of them; a bad spec comes back as an error for Copilot to fix.
  const handlers = new Map<string, (m: unknown) => Promise<string>>();
  const g = globalThis as { Office?: unknown };
  const before = g.Office;
  g.Office = { actions: { associate: (id: string, fn: (m: unknown) => Promise<string>) => handlers.set(id, fn) } };
  try {
    answerCopilot({} as AgentEnv);
  } finally {
    g.Office = before;
  }
  assert.deepEqual([...handlers.keys()], names);
  assert.match(await handlers.get('SetChart')!(JSON.stringify({ spec: '{not json' })), /"error"/);
});

test('labels and totals show the value, its share or both', () => {
  const texts = (spec: ChartSpec) =>
    layout(normalizeSpec(spec))
      .nodes.filter((n): n is Extract<Node, { kind: 'text' }> => n.kind === 'text' && (n.role === 'label' || n.role === 'total'))
      .map((n) => n.text);
  const stacked: ChartSpec = { type: 'bar', variant: 'stacked', categories: ['A', 'B'], series: [{ name: 'S1', values: [30, 10] }, { name: 'S2', values: [10, 30] }] };
  // Segments: share of their column; totals: share of all columns.
  assert.deepEqual(texts({ ...stacked, labels: { totals: true, show: 'both', totalsShow: 'percent' } }), ['30 (75%)', '10 (25%)', '50%', '10 (25%)', '30 (75%)', '50%']);
  // One series: shares of its total.
  assert.deepEqual(texts({ type: 'bar', categories: ['A', 'B', 'C'], series: [{ name: 'S', values: [20, 30, 50] }], labels: { show: 'percent' } }), ['20%', '30%', '50%']);
  // 100% charts keep showing shares by default, and the older switch still works.
  assert.deepEqual(texts({ ...stacked, variant: 'percent' }), ['75%', '25%', '25%', '75%']);
  assert.deepEqual(texts({ ...stacked, variant: 'percent', labels: { percent: false } }), ['30', '10', '10', '30']);
  // A pie's centre: the total, 100% or both.
  const pie: ChartSpec = { type: 'pie', categories: ['a', 'b'], series: [{ name: 's', values: [25, 75] }], labels: { show: 'both', totals: true, totalsShow: 'both' } };
  assert.deepEqual(texts(pie), ['25 (25%)', '75 (75%)', '100 (100%)']);
  assert.throws(() => normalizeSpec({ ...pie, labels: { show: 'all' as never } }), SpecError);
});

test('line markers take their shape from the series, the chart or the theme', () => {
  const spec = normalizeSpec({
    type: 'line',
    categories: ['a', 'b'],
    series: [
      { name: 'A', values: [1, 2], lineStyle: { marker: 'triangle', markerSize: 8 } },
      { name: 'B', values: [2, 1] },
      { name: 'C', values: [3, 3], lineStyle: { marker: 'none' } },
    ],
    frame: { x: 0, y: 0, w: 400, h: 200 },
  });
  /** Each series' marker shapes: the node kind, with the preset of a closed path. */
  const marks = (s: ChartSpec, theme = DEFAULT_THEME) =>
    [0, 1, 2].map((j) =>
      layout(s, theme)
        .nodes.filter((n) => n.kind !== 'text' && n.ref?.s === j && n.ref.p >= 0)
        .map((n) => (n.kind === 'path' ? n.preset : n.kind)),
    );
  assert.deepEqual(marks(spec), [['triangle', 'triangle'], ['ellipse', 'ellipse'], []]);
  const big = layout(spec).nodes.find((n) => n.kind === 'path' && n.preset === 'triangle') as Extract<Node, { kind: 'path' }>;
  assert.ok(Math.max(...big.points.map((p) => p[0])) - Math.min(...big.points.map((p) => p[0])) > 8);
  // The chart's shape for every line without its own; false hides them.
  assert.deepEqual(marks({ ...spec, markers: 'square' }), [['triangle', 'triangle'], ['rect', 'rect'], []]);
  assert.deepEqual(marks({ ...spec, markers: false }), [['triangle', 'triangle'], [], []]);
  // The theme's default shape, and no markers at size 0.
  assert.deepEqual(marks(spec, { ...DEFAULT_THEME, chart: { ...DEFAULT_THEME.chart, markerShape: 'diamond' } })[1], ['diamond', 'diamond']);
  assert.deepEqual(marks(spec, { ...DEFAULT_THEME, chart: { ...DEFAULT_THEME.chart, markerShape: 'none' } })[1], []);
  assert.deepEqual(marks(spec, { ...DEFAULT_THEME, chart: { ...DEFAULT_THEME.chart, marker: 0 } })[1], []);
  // On the slide: Office's own triangle, square and diamond shapes.
  const square = normalizeSpec({ ...spec, markers: 'square', series: [...spec.series!.slice(0, 2), { name: 'C', values: [3, 3], lineStyle: { marker: 'diamond' } }] });
  const plans = planShapes(layout(square), square.frame!, {}, square)!.filter((p) => p.of?.ref && p.of.ref.p >= 0 && !p.text);
  assert.deepEqual([0, 1, 2].map((j) => plans.find((p) => p.of!.ref!.s === j)?.geometry), ['Triangle', 'Rectangle', 'Diamond']);
  assert.throws(() => normalizeSpec({ ...spec, markers: 'star' as never }), SpecError);
  assert.throws(() => normalizeSpec({ ...spec, series: [{ name: 'A', values: [1, 2], lineStyle: { marker: 'star' as never } }] }), SpecError);
});

test('line series take their own width and pattern', () => {
  const spec = normalizeSpec({
    type: 'line',
    categories: ['a', 'b', 'c'],
    series: [{ name: 'Plan', values: [1, 2, 3], lineStyle: { width: 3, dash: 'dash' } }, { name: 'Actual', values: [2, 2, 2] }],
    frame: { x: 0, y: 0, w: 400, h: 200 },
  });
  const scene = layout(spec);
  const lines = scene.nodes.filter((n): n is Extract<Node, { kind: 'path' }> => n.kind === 'path' && n.ref?.p === -1);
  assert.deepEqual(lines.map((l) => [l.width, l.dash]), [[3, true], [DEFAULT_THEME.chart.lineWidth, undefined]]);
  assert.match(toSvg(scene), /<polyline[^>]*stroke-width="3" stroke-dasharray="9 6"/);
  // On the slide: every segment of the line dashed.
  const plan = planShapes(scene, spec.frame!, {}, spec)!.filter((p) => p.of?.ref?.s === 0 && p.of.ref.p === -1);
  assert.ok(plan.length >= 2 && plan.every((p) => p.line?.dash === true && p.line.weight === 3));
  assert.throws(() => normalizeSpec({ ...spec, series: [{ ...spec.series![0], lineStyle: { width: -1 } }, spec.series![1]] }), SpecError);
  // Annotation brackets drawn as paths follow element styles like lines.
  const brackets = normalizeSpec({ type: 'bar', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }], decorations: [{ type: 'difference', from: 0, to: 1 }], style: { elements: { decoration: { width: 2, dash: 'dot' } } } });
  const drawn = layout(brackets).nodes.filter((n) => n.role === 'decoration' && (n.kind === 'line' || (n.kind === 'path' && !n.closed)));
  assert.ok(drawn.length > 0 && drawn.every((n) => (n as { width?: number }).width === 2 && (n as { dash?: unknown }).dash === 'dot'));
});

test('an axis break is placed where it helps', () => {
  const bars = (values: number[]): ChartSpec => ({ type: 'bar', categories: values.map(String), series: [{ name: 'S', values }] });
  // One column towers over the rest: it is cut.
  const tall = bars([10, 12, 100]);
  assert.ok(addBreak(tall));
  assert.deepEqual((tall.axis as { break: unknown }).break, { from: 16, to: 88 });
  // Similar columns: the axis starts just below the shortest, so their differences show.
  const close = bars([100, 105, 110]);
  assert.ok(addBreak(close));
  assert.deepEqual((close.axis as { break: unknown }).break, { from: 4, to: 80 });
  layout(normalizeSpec(close));
  assert.equal(addBreak(bars([-5, -3, -2])), false);
  assert.equal(addBreak({ ...bars([1, 2]), variant: 'percent' }), false);
});

test("a presentation's own colours and fonts read as a theme", () => {
  const palette = ['#112233', '#223344', '#334455', '#445566', '#556677', '#667788'];
  // DATUM writes its theme into the Office theme of decks it creates: read it back.
  const office = Deck.create({ name: 'Brand', palette, font: { family: 'Arial', color: '#222222' } }).officeTheme();
  assert.deepEqual(office.palette, palette);
  assert.equal(office.font?.family, 'Arial');
  assert.equal(office.font?.color, '#222222');
  // Its heading and body fonts, for the Theme page's font list.
  assert.deepEqual(Deck.create({ name: 'Brand', font: { family: 'Arial' } }).officeFonts(), { heading: 'Arial', body: 'Arial' });
  const a = NS.a;
  const theme = parseXml(
    `<a:theme xmlns:a="${a}"><a:themeElements><a:fontScheme name="x"><a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont>` +
      `<a:minorFont><a:latin typeface="+mn-lt"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`,
  );
  assert.deepEqual(readOfficeFonts(theme), { heading: 'Aptos Display' });
});

test('labels stay readable on light fills when the theme text is light', () => {
  assert.equal(contrastText('#0F2B46', '#1F2328'), '#FFFFFF');
  assert.equal(contrastText('#C9DDF2', '#1F2328'), '#1F2328');
  // A theme for dark slides: light text, but not on a light bar.
  assert.equal(contrastText('#8BE5D8', '#E7EFFF'), '#1F2328');
});
