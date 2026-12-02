import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { handle } from '../src/mcp/server.ts';

type Reply = { result?: { tools?: Array<{ name: string }>; content?: Array<{ text: string }>; isError?: boolean }; error?: { code: number } };

let seq = 0;
const call = (method: string, params?: Record<string, unknown>) =>
  handle({ jsonrpc: '2.0', id: ++seq, method, params }, 'test') as Reply;
const tool = (name: string, args: Record<string, unknown>) => call('tools/call', { name, arguments: args }).result!;

test('initialize, list tools, ignore notifications', () => {
  const init = call('initialize', { protocolVersion: '2025-06-18' }) as { result: { protocolVersion: string; serverInfo: { name: string } } };
  assert.equal(init.result.protocolVersion, '2025-06-18');
  assert.equal(init.result.serverInfo.name, 'datum');
  assert.equal(handle({ jsonrpc: '2.0', method: 'notifications/initialized' }, 'test'), undefined);
  const names = call('tools/list').result!.tools!.map((t) => t.name);
  assert.ok(names.includes('datum_set_chart') && names.includes('datum_list_charts'));
  assert.equal(call('nope').error!.code, -32601);
});

test('agent flow: create, list, edit, refresh from linked CSV', () => {
  const dir = mkdtempSync(join(tmpdir(), 'datum-'));
  const deck = join(dir, 'deck.pptx');
  const csv = join(dir, 'kpi.csv');
  writeFileSync(csv, ',Q1,Q2\nRevenue,10,12\n');

  const spec = JSON.parse(tool('datum_import_data', { file: csv, type: 'line', link: true }).content![0].text);
  spec.data.source = 'kpi.csv';
  const set = JSON.parse(tool('datum_set_chart', { deck, spec: { ...spec, id: 'kpi' }, title: 'KPIs' }).content![0].text);
  assert.deepEqual(set, { id: 'kpi', slide: 1, spec: set.spec });

  const got = JSON.parse(tool('datum_get_chart', { deck, id: 'kpi' }).content![0].text);
  got.labels.suffix = '%';
  tool('datum_set_chart', { deck, spec: got });
  assert.equal(JSON.parse(tool('datum_list_charts', { deck }).content![0].text).length, 1);

  writeFileSync(csv, ',Q1,Q2,Q3\nRevenue,10,12,15\n');
  assert.match(tool('datum_refresh', { deck }).content![0].text, /"ok"/);
  const after = JSON.parse(tool('datum_get_chart', { deck, id: 'kpi' }).content![0].text);
  assert.deepEqual(after.categories, ['Q1', 'Q2', 'Q3']);
  assert.equal(after.labels.suffix, '%');
});

test('tool errors are reported as isError results', () => {
  const r = tool('datum_get_chart', { deck: 'missing.pptx', id: 'x' });
  assert.equal(r.isError, true);
  assert.match(r.content![0].text, /Deck not found/);
});
