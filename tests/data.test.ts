import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { strToU8, zipSync } from 'fflate';
import type { ChartSpec } from '../src/core/types.ts';
import { applyLink, readTable } from '../src/data/source.ts';
import { editableNumber, numberTheme, separatorsOf } from '../src/core/locale.ts';
import { CLIPBOARD_TOKEN, cellRoles, parseDelimited, parseNumber, specFromClipboard, specToTable, tableToData, toDelimited } from '../src/data/table.ts';
import { columnName, readXlsx, writeXlsx } from '../src/data/xlsx.ts';
import * as ops from '../src/node/ops.ts';

/** Builds a tiny .xlsx in memory with one shared string and a formula cell. */
function workbook(): Uint8Array {
  const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const files = {
    'xl/workbook.xml': `<workbook ${ns}><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/sharedStrings.xml': `<sst ${ns}><si><t>Sales</t></si><si><r><t>20</t></r><r><t>24</t></r></si></sst>`,
    'xl/worksheets/sheet1.xml':
      `<worksheet ${ns}><sheetData>` +
      `<row r="2"><c r="C2" t="inlineStr"><is><t>2023</t></is></c><c r="D2" t="s"><v>1</v></c></row>` +
      `<row r="3"><c r="B3" t="s"><v>0</v></c><c r="C3"><v>10.5</v></c><c r="D3"><f>C3*2</f><v>21</v></c></row>` +
      `</sheetData></worksheet>`,
  };
  return zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])));
}

test('parses CSV, TSV and semicolon text with quotes', () => {
  assert.deepEqual(parseDelimited('a,"b,c",d\n1,"say ""hi""",3\n'), [['a', 'b,c', 'd'], ['1', 'say "hi"', '3']]);
  assert.deepEqual(parseDelimited('x\ty\r\n1\t2'), [['x', 'y'], ['1', '2']]);
  assert.deepEqual(parseDelimited('x;y\n1,5;2'), [['x', 'y'], ['1,5', '2']]);
});

test('parses numbers as displayed by spreadsheets', () => {
  const cases: Array<[string, number | null]> = [
    ['1,234.5', 1234.5],
    ['1.234,5', 1234.5],
    ['1,234', 1234],
    ['12,5', 12.5],
    ['(5)', -5],
    ['−3', -3],
    ['$ 7', 7],
    ['12%', 0.12],
    ['n/a', null],
    ['', null],
  ];
  for (const [input, expected] of cases) assert.equal(parseNumber(input), expected, input);
});

test("numbers typed with the computer's decimal separator", () => {
  assert.equal(parseNumber('1.234', ','), 1234);
  assert.equal(parseNumber('1,234', ','), 1.234);
  assert.equal(parseNumber('1.234,5', ','), 1234.5);
  assert.equal(parseNumber('1,234', '.'), 1234);
  assert.equal(parseNumber('12.5', '.'), 12.5);
  assert.deepEqual(separatorsOf('de-DE'), { decimal: ',', thousands: '.' });
  assert.deepEqual(separatorsOf('en-US'), { decimal: '.', thousands: ',' });
  assert.deepEqual(numberTheme({ decimal: ',', thousands: ' ' }), { decimal: ',', thousands: ' ' });
  assert.equal(editableNumber(1234.5, ','), '1234,5');
  assert.equal(editableNumber(0.1 + 0.2, '.'), '0.3');
});

test('linked cells keep blank rows and columns as empty series and categories', () => {
  const t = [
    ['', '2024', '2025', null],
    ['EU', 1, 2, null],
    [null, null, null, null],
  ];
  assert.deepEqual(tableToData(t, 'bar'), { categories: ['2024', '2025'], series: [{ name: 'EU', values: [1, 2] }] });
  assert.deepEqual(tableToData(t, 'bar', false, true), {
    categories: ['2024', '2025', ''],
    series: [
      { name: 'EU', values: [1, 2, null] },
      { name: '', values: [null, null, null] },
    ],
  });
  // The blank cells are tinted for what they will hold.
  assert.deepEqual(cellRoles(t, 'bar', false, true), [
    [null, 'category', 'category', 'category'],
    ['series', 'value', 'value', 'value'],
    ['series', 'value', 'value', 'value'],
  ]);
});

test('table to series, transposed and waterfall totals', () => {
  const t = parseDelimited(',2023,2024\nA,1,2\nB,3,4');
  assert.deepEqual(tableToData(t, 'bar'), {
    categories: ['2023', '2024'],
    series: [{ name: 'A', values: [1, 2] }, { name: 'B', values: [3, 4] }],
  });
  assert.deepEqual(tableToData(t, 'bar', true).categories, ['A', 'B']);
  assert.deepEqual(tableToData(parseDelimited(',a,b,c\nS,10,5,e'), 'waterfall').series![0].values, [10, 5, '=']);
});

test('gantt tables with and without header, several date formats', () => {
  // Slash dates: month/day (US) or day/month (UK, France), whichever the day
  // says; the computer's date order decides when both read as a date.
  const t = parseDelimited('Task,Start,End,Note\nPlan,2026-01-05,15.02.2026,\nLaunch,03/15/2026,,Go\nReview,20/03/2026,,');
  assert.deepEqual(tableToData(t, 'gantt').tasks, [
    { name: 'Plan', start: '2026-01-05', end: '2026-02-15' },
    { name: 'Launch', start: '2026-03-15', note: 'Go' },
    { name: 'Review', start: '2026-03-20' },
  ]);
});

test('reads xlsx values, shared/rich/inline strings and ranges', () => {
  const wb = readXlsx(workbook());
  assert.deepEqual(wb.sheets, ['Data']);
  assert.deepEqual(wb.read('data', 'B2:D3'), [[null, '2023', '2024'], ['Sales', 10.5, 21]]);
  assert.throws(() => wb.read('Nope'), /Sheet "Nope" not found/);
});

test('applyLink refreshes data and keeps series colours', () => {
  const spec = applyLink(
    { type: 'bar', data: { source: 'book.xlsx', range: 'B2:D3' }, categories: ['x'], series: [{ name: 'Sales', values: [0], color: 'accent3' }] },
    workbook(),
  );
  assert.deepEqual(spec.categories, ['2023', '2024']);
  assert.deepEqual(spec.series, [{ name: 'Sales', values: [10.5, 21], color: 'accent3' }]);
  assert.match(spec.data!.updated!, /^\d{4}-\d\d-\d\dT/);
});

test('xlsx writer round-trips through the reader, with named ranges', () => {
  const rows = [
    ['', 'Q1', 'Q2'],
    ['Sales & more', 1.5, null],
    ['Costs', -2, 3],
  ];
  const bytes = writeXlsx([{ name: "Jan's data", rows }], { DATUM_x: { sheet: "Jan's data", range: 'A1:C3' } });
  const wb = readXlsx(bytes);
  assert.deepEqual(wb.sheets, ["Jan's data"]);
  assert.deepEqual(wb.names, { DATUM_x: { sheet: "Jan's data", range: 'A1:C3' } });
  assert.deepEqual(wb.read(), [[null, 'Q1', 'Q2'], ['Sales & more', 1.5, null], ['Costs', -2, 3]]);
  assert.deepEqual(readTable(bytes, 'f.xlsx', { name: 'datum_X' }), wb.read());
  assert.throws(() => readTable(bytes, 'f.xlsx', { name: 'nope' }), /Named range "nope" not found.*DATUM_x/);
  assert.deepEqual([1, 26, 27, 703].map(columnName), ['A', 'Z', 'AA', 'AAA']);
});

test('spec data converts back to a datasheet and survives a round trip', () => {
  const spec: ChartSpec = { type: 'waterfall', categories: ['Start', 'Up', 'End'], series: [{ name: 'EBIT', values: [10, 5, '='] }] };
  const table = specToTable(spec);
  assert.deepEqual(table, [['', 'Start', 'Up', 'End'], ['EBIT', 10, 5, 'e']]);
  assert.deepEqual(tableToData(parseDelimited(toDelimited(table)), 'waterfall'), { categories: spec.categories, series: spec.series });
  assert.equal(toDelimited([['a,b', 'say "hi"']], ','), '"a,b","say ""hi"""');
  const gantt = specToTable({ type: 'gantt', tasks: [{ name: 'Build', start: '2026-01-05', end: '2026-02-27' }] });
  assert.deepEqual(tableToData(gantt, 'gantt').tasks, [{ name: 'Build', start: '2026-01-05', end: '2026-02-27' }]);
});

test('export to Excel, edit there, refresh in PowerPoint', () => {
  const dir = mkdtempSync(join(tmpdir(), 'datum-'));
  const deck = join(dir, 'deck.pptx');
  ops.setChart(deck, { id: 'rev', type: 'bar', categories: ['2024', '2025'], series: [{ name: 'EU', values: [1, 2], color: 'accent2' }] });
  const xlsx = join(dir, 'data', 'rev.xlsx');
  assert.throws(() => ops.exportData(deck, 'nope', xlsx), /No chart/);
  mkdirSync(join(dir, 'data'));
  assert.deepEqual(ops.exportData(deck, 'rev', xlsx), { file: xlsx, name: 'DATUM_rev' });
  assert.equal(ops.getChart(deck, 'rev').spec.data?.source, 'data/rev.xlsx');
  // "Edit in Excel": add a year and a series, then widen the named range.
  const table = readXlsx(readFileSync(xlsx)).read();
  table[0].push('2026');
  table[1].push(3);
  table.push(['US', 4, 5, 6]);
  writeFileSync(xlsx, writeXlsx([{ name: 'Data', rows: table }], { DATUM_rev: { sheet: 'Data', range: 'A1:D3' } }));
  assert.deepEqual(ops.refresh(deck), [{ id: 'rev', status: 'ok' }]);
  const spec = ops.getChart(deck, 'rev').spec;
  assert.deepEqual(spec.categories, ['2024', '2025', '2026']);
  assert.deepEqual(spec.series?.map((s) => [s.name, s.color]), [['EU', 'accent2'], ['US', undefined]]);
  ops.exportData(deck, 'rev', join(dir, 'rev.csv'), false);
  assert.match(readFileSync(join(dir, 'rev.csv'), 'utf8'), /^﻿,2024,2025,2026\r\nEU,1,2,3/);
});

test('clipboard: cells copied from Excel and charts copied from DATUM in Excel', () => {
  const cells = specFromClipboard('\t2023\t2024\r\nEU\t1\t2\r\nUS\t3\t4\r\n');
  assert.deepEqual(cells?.categories, ['2023', '2024']);
  assert.equal(cells?.variant, 'stacked');
  assert.equal(specFromClipboard('just one value'), null);
  const linked = { type: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }], data: { source: 'Book.xlsx', name: 'DATUM_c_1' } };
  assert.deepEqual(specFromClipboard(`${CLIPBOARD_TOKEN}${JSON.stringify(linked)}`), linked);
});
