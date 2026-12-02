import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strToU8, zipSync } from 'fflate';
import { applyLink } from '../src/data/source.ts';
import { parseDelimited, parseNumber, tableToData } from '../src/data/table.ts';
import { readXlsx } from '../src/data/xlsx.ts';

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
  const t = parseDelimited('Task,Start,End,Note\nPlan,2026-01-05,15.02.2026,\nLaunch,03/01/2026,,Go');
  assert.deepEqual(tableToData(t, 'gantt').tasks, [
    { name: 'Plan', start: '2026-01-05', end: '2026-02-15' },
    { name: 'Launch', start: '2026-03-01', note: 'Go' },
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
});
