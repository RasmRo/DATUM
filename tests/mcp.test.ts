import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { NoDesktop } from '../src/desktop/agent.ts';
import { type Ask, handle } from '../src/mcp/server.ts';

type Reply = { result?: { tools?: Array<{ name: string }>; content?: Array<{ text: string }>; isError?: boolean }; error?: { code: number } };

/** DATUM Desktop not running: everything goes to files. */
const noDesktop: Ask = () => Promise.reject(new NoDesktop('DATUM Desktop is not running.'));

let seq = 0;
const call = async (method: string, params?: Record<string, unknown>, ask = noDesktop) =>
  (await handle({ jsonrpc: '2.0', id: ++seq, method, params }, 'test', ask)) as Reply;
const tool = async (name: string, args: Record<string, unknown>, ask = noDesktop) => (await call('tools/call', { name, arguments: args }, ask)).result!;
const text = async (name: string, args: Record<string, unknown>, ask = noDesktop) => (await tool(name, args, ask)).content![0].text;

test('initialize, list tools, ignore notifications', async () => {
  const init = (await call('initialize', { protocolVersion: '2025-06-18' })) as { result: { protocolVersion: string; serverInfo: { name: string } } };
  assert.equal(init.result.protocolVersion, '2025-06-18');
  assert.equal(init.result.serverInfo.name, 'datum');
  assert.equal(await handle({ jsonrpc: '2.0', method: 'notifications/initialized' }, 'test'), undefined);
  const names = (await call('tools/list')).result!.tools!.map((t) => t.name);
  assert.ok(names.includes('datum_set_chart') && names.includes('datum_list_charts') && names.includes('datum_show_chart'));
  assert.equal((await call('nope')).error!.code, -32601);
});

test('agent flow: create, list, edit, refresh from linked CSV', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'datum-'));
  const deck = join(dir, 'deck.pptx');
  const csv = join(dir, 'kpi.csv');
  writeFileSync(csv, ',Q1,Q2\nRevenue,10,12\n');

  const spec = JSON.parse(await text('datum_import_data', { file: csv, type: 'line', link: true }));
  spec.data.source = 'kpi.csv';
  const set = JSON.parse(await text('datum_set_chart', { deck, spec: { ...spec, id: 'kpi' }, title: 'KPIs' }));
  assert.deepEqual(set, { id: 'kpi', slide: 1, spec: set.spec });

  const got = JSON.parse(await text('datum_get_chart', { deck, id: 'kpi' }));
  got.labels.suffix = '%';
  await tool('datum_set_chart', { deck, spec: got });
  assert.equal(JSON.parse(await text('datum_list_charts', { deck })).length, 1);

  writeFileSync(csv, ',Q1,Q2,Q3\nRevenue,10,12,15\n');
  assert.match(await text('datum_refresh', { deck }), /"ok"/);
  const after = JSON.parse(await text('datum_get_chart', { deck, id: 'kpi' }));
  assert.deepEqual(after.categories, ['Q1', 'Q2', 'Q3']);
  assert.equal(after.labels.suffix, '%');
});

test('tool errors are reported as isError results', async () => {
  const r = await tool('datum_get_chart', { deck: 'missing.pptx', id: 'x' });
  assert.equal(r.isError, true);
  assert.match(r.content![0].text, /Deck not found/);
  // Without a deck and nothing open in PowerPoint, the agent learns what to do.
  assert.match(await text('datum_list_charts', {}), /Pass deck/);
});

test('without a deck, or naming an open one, requests go to PowerPoint', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'datum-'));
  const open = join(dir, 'Open deck.pptx');
  const asked: Array<[string, unknown, string | undefined]> = [];
  const desktop: Ask = async (op, args, deck) => {
    if (op === 'decks') return [{ doc: open, path: open, current: true }];
    asked.push([op, args, deck]);
    return op === 'list' ? [{ id: 'c1', slide: 2, type: 'bar', selected: true }] : { ok: op };
  };
  const listed = JSON.parse(await text('datum_list_charts', {}, desktop));
  assert.equal(listed.presentation, open);
  assert.equal(listed.charts[0].selected, true);
  // "This chart": no id.
  await tool('datum_get_chart', {}, desktop);
  await tool('datum_set_chart', { deck: open, spec: { type: 'bar' } }, desktop);
  await tool('datum_show_chart', { id: 'c1' }, desktop);
  assert.deepEqual(
    asked.map(([op, args, deck]) => [op, args, deck]),
    [
      ['list', {}, undefined],
      ['get', { id: undefined }, undefined],
      ['set', { spec: { type: 'bar' }, slide: undefined }, open],
      ['show', { id: 'c1' }, undefined],
    ],
  );
  // A deck that is not open goes to the file; showing needs PowerPoint.
  assert.match(await text('datum_show_chart', { deck: join(dir, 'other.pptx'), id: 'c1' }, desktop), /not open in PowerPoint/);
  // A file open in PowerPoint without DATUM is not written behind its back.
  const locked = join(dir, 'locked.pptx');
  writeFileSync(join(dir, '~$locked.pptx'), '');
  assert.match(await text('datum_set_chart', { deck: locked, spec: { type: 'bar' } }), /open in PowerPoint/);
});
