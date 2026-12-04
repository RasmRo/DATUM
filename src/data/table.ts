/**
 * Converts tabular data (CSV, TSV, pasted Excel ranges, worksheets) into
 * chart data, think-cell datasheet style:
 *
 *     |        | 2023 | 2024 |   <- header row: categories
 *     | Sales  |  10  |  12  |   <- one row per series
 *     | Costs  |   7  |   8  |
 *
 * Gantt tables use the columns `Name | Start | End | Note` instead.
 */
import type { ChartSpec, ChartType, Series, Task } from '../core/types.ts';

/** A rectangular grid of cell values. */
export type Table = Array<Array<string | number | null>>;

/**
 * Parses delimited text such as CSV, TSV or a range copied from Excel.
 *
 * Args:
 *   text: The raw text.
 *   delimiter: Field separator; detected from the first line when omitted
 *     (tab, then semicolon, then comma).
 *
 * Returns:
 *   Rows of trimmed string cells; quoted fields may contain separators,
 *   quotes (`""`) and line breaks.
 */
export function parseDelimited(text: string, delimiter?: string): Table {
  const first = text.split(/\r?\n/, 1)[0];
  const sep = delimiter ?? (first.includes('\t') ? '\t' : first.includes(';') ? ';' : ',');
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  const endCell = () => {
    row.push(cell.trim());
    cell = '';
  };
  const endRow = () => {
    endCell();
    rows.push(row);
    row = [];
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch !== '"') cell += ch;
      else if (text[i + 1] === '"') cell += text[++i];
      else quoted = false;
    } else if (ch === '"' && cell === '') quoted = true;
    else if (ch === sep) endCell();
    else if (ch === '\n') endRow();
    else if (ch !== '\r') cell += ch;
  }
  if (cell !== '' || row.length) endRow();
  return rows.filter((r) => r.some((c) => c !== ''));
}

/**
 * Parses a number as typed or displayed in a spreadsheet.
 *
 * Handles thousands separators in either convention (`1,234.5`, `1.234,5`),
 * currency symbols, `12%`, `(5)` for negatives and the Unicode minus.
 *
 * Args:
 *   v: Cell value.
 *   decimal: The decimal separator the user types with (`,` in Germany),
 *     which settles `1,234` and `1.234`; guessed when left out.
 *
 * Returns:
 *   The number, or null if the cell is empty or not numeric.
 */
export function parseNumber(v: string | number | null | undefined, decimal?: string): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (!v) return null;
  let s = v.trim().replace(/−/g, '-').replace(/[\s$€£¥']/g, '');
  const negative = /^\(.*\)$/.test(s);
  if (negative) s = s.slice(1, -1);
  const percent = s.endsWith('%');
  if (percent) s = s.slice(0, -1);
  const lastDot = s.lastIndexOf('.');
  const lastComma = s.lastIndexOf(',');
  if (decimal === ',' || decimal === '.') {
    const other = decimal === ',' ? /\./g : /,/g;
    s = s.replace(other, '');
    if (decimal === ',') s = s.replace(',', '.');
  } else if (lastComma > lastDot) {
    // Comma is the decimal separator unless it groups thousands (e.g. `1,234`).
    s = /^-?\d{1,3}(,\d{3})+$/.test(s) && lastDot < 0 ? s.replace(/,/g, '') : s.replace(/\./g, '').replace(',', '.');
  } else s = s.replace(/,/g, '');
  if (!/^-?\d*\.?\d+(e-?\d+)?$/i.test(s)) return null;
  const n = Number(s) * (negative ? -1 : 1);
  return percent ? n / 100 : n;
}

/**
 * Turns a table into the data fields of a chart spec.
 *
 * Args:
 *   table: Grid with categories in the header row and one series per row.
 *   type: Chart type; Gantt tables are read as task lists.
 *   transpose: Treat columns as series instead of rows.
 *   keep: Linked cells (a named block): blank rows and columns inside or
 *     after the data stay, as series and categories without a name or
 *     values, so a frame dragged larger shows room for more data. Otherwise
 *     they are dropped.
 *
 * Returns:
 *   `{categories, series}` or, for Gantt, `{tasks}`; `title` from a title
 *   row above the data.
 */
export function tableToData(table: Table, type: ChartType, transpose = false, keep = false): Pick<ChartSpec, 'categories' | 'series' | 'tasks' | 'title'> {
  if (type === 'gantt') return { tasks: tableToTasks(table) };
  const b = blockOf(table, keep);
  if (!b.rows.length) return { categories: [], series: [] };
  const title = b.titles
    .map((i) => String(table[i][b.cols[0]] ?? '').trim())
    .filter(Boolean)
    .pop();
  const trimmed = b.rows.map((i) => b.cols.map((c) => table[i][c] ?? null));
  const grid = transpose ? trimmed[0].map((_, c) => trimmed.map((r) => r[c] ?? null)) : trimmed;
  const [header, ...rows] = grid;
  const categories = header.slice(1).map((c) => String(c ?? ''));
  const series: Series[] = rows.map((r) => ({
    name: String(r[0] ?? ''),
    values: categories.map((_, i) => {
      const cell = r[i + 1];
      if (type === 'waterfall' && typeof cell === 'string' && /^(=|e|total)$/i.test(cell.trim())) return '=';
      return parseNumber(cell);
    }),
  }));
  return title ? { title, categories, series } : { categories, series };
}

const filled = (c: string | number | null | undefined) => c !== null && c !== undefined && String(c).trim() !== '';

/** Where the parts of a block of cells are: title rows, data rows (header first) and the columns used (names first). */
interface Block {
  titles: number[];
  rows: number[];
  cols: number[];
}

/**
 * Finds what is chart data in a selected block: title rows above the header
 * (text in the first cell only) are the title. Without `keep`, empty rows
 * and columns are dropped; with it, only those before the data are, and the
 * rest of the block counts (room for more data).
 */
function blockOf(table: Table, keep: boolean): Block {
  const content = table.map((_, i) => i).filter((i) => table[i].some(filled));
  if (!content.length) return { titles: [], rows: [], cols: [] };
  const width = Math.max(0, ...table.map((r) => r.length));
  const first = keep ? Math.min(...content.map((i) => table[i].findIndex(filled))) : 0;
  const t = titleRows(content.map((i) => table[i].slice(first))).length;
  const titles = content.slice(0, t);
  if (keep) {
    const start = content[t] ?? table.length;
    return { titles, rows: range(start, table.length), cols: range(first, width) };
  }
  const rows = content.slice(t);
  const cols = range(0, width).filter((c) => c === 0 || rows.some((i) => filled(table[i][c])));
  return { titles, rows, cols };
}

const range = (from: number, to: number) => Array.from({ length: Math.max(0, to - from) }, (_, i) => from + i);

function tableToTasks(table: Table): Task[] {
  const rows = toDate(table[0]?.[1]) ? table : table.slice(1);
  return rows
    .filter((r) => r[0] && toDate(r[1]))
    .map((r) => {
      const task: Task = { name: String(r[0]), start: toDate(r[1])! };
      const end = toDate(r[2]);
      if (end) task.end = end;
      if (r[3]) task.note = String(r[3]);
      return task;
    });
}

/** Whether `1/3/2026` is the 1st of March here (UK, France) rather than January 3rd (US). */
const DAY_FIRST = (() => {
  try {
    return new Intl.DateTimeFormat().formatToParts(new Date(2020, 11, 31))[0]?.type === 'day';
  } catch {
    return false;
  }
})();

/**
 * Normalises a date cell to `YYYY-MM-DD`.
 *
 * Accepts ISO dates, `DD.MM.YYYY`, `D/M/YYYY` or `M/D/YYYY` (whichever the
 * day or this computer's date format says) and Excel serial numbers.
 */
function toDate(v: string | number | null | undefined): string | undefined {
  if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Date.UTC(1899, 11, 30) + v * 86_400_000).toISOString().slice(0, 10);
  if (typeof v !== 'string') return undefined;
  const s = v.trim();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(s);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if (m) {
    const dayFirst = Number(m[1]) > 12 || (Number(m[2]) <= 12 && DAY_FIRST);
    const [d, mo] = dayFirst ? [m[1], m[2]] : [m[2], m[1]];
    return `${m[3]}-${mo.padStart(2, '0')}-${d.padStart(2, '0')}`;
  }
  return undefined;
}

/**
 * The title rows at the top of a block: text in the first cell only, above
 * a row with data. The last one is the chart's title.
 *
 * Args:
 *   rows: The block's rows that have content.
 */
function titleRows(rows: Table): Table {
  let n = 0;
  while (rows.length - n > 2 && filled(rows[n][0]) && !rows[n].slice(1).some(filled) && rows[n + 1].slice(1).some(filled)) n++;
  return rows.slice(0, n);
}

/** What a linked cell is to its chart, for the frame DATUM draws around linked cells in Excel. */
export type CellRole = 'title' | 'category' | 'series' | 'value' | null;

/**
 * Tells what each cell of a block is to its chart: the title, a category
 * (column name), a series name or a value. The corner cell is null, and so
 * are empty rows and columns (all of them, or with `keep` only those before
 * the data: see `tableToData`).
 *
 * Args:
 *   table: The block as in the workbook (not trimmed).
 *   type: Chart type (Gantt reads task rows).
 *   transpose: Series in columns.
 *   keep: Linked cells: blank rows and columns after the data count too.
 *
 * Returns:
 *   One role per cell, the shape of `table`.
 */
export function cellRoles(table: Table, type: ChartType, transpose = false, keep = false): CellRole[][] {
  const out: CellRole[][] = table.map((r) => r.map(() => null));
  const found = blockOf(table, keep);
  // Task lists have no title row: every row is a task (or the header).
  const b = type === 'gantt' ? { titles: [], rows: [...found.titles, ...found.rows], cols: found.cols } : found;
  for (const i of b.titles) out[i][b.cols[0]] = 'title';
  const [head, side]: CellRole[] = transpose && type !== 'gantt' ? ['series', 'category'] : ['category', 'series'];
  b.rows.forEach((i, k) =>
    b.cols.forEach((c, n) => {
      if (k === 0 && n === 0) return;
      if (out[i] && c < out[i].length) out[i][c] = k === 0 ? head : n === 0 ? side : 'value';
    }),
  );
  return out;
}

/**
 * Turns a chart's data back into a datasheet table (the inverse of
 * `tableToData`), for copying to Excel or exporting a file.
 *
 * Args:
 *   spec: Chart spec.
 *
 * Returns:
 *   Categories in the header row and one row per series; waterfall totals
 *   are written as `e` (think-cell style, safe to type in Excel). Gantt charts
 *   give `Task | Start | End | Note` rows.
 */
export function specToTable(spec: ChartSpec): Table {
  if (spec.type === 'gantt') {
    return [['Task', 'Start', 'End', 'Note'], ...(spec.tasks ?? []).map((t) => [t.name, t.start, t.end ?? null, t.note ?? null])];
  }
  return [
    ['', ...(spec.categories ?? [])],
    ...(spec.series ?? []).map((s) => [s.name, ...s.values.map((v) => (v === '=' ? 'e' : v))]),
  ];
}

/**
 * Formats a table as delimited text (TSV for the clipboard, CSV for files).
 *
 * Args:
 *   table: The table.
 *   sep: Field separator.
 *
 * Returns:
 *   Text with CRLF line endings; fields with separators, quotes or line
 *   breaks are quoted.
 */
export function toDelimited(table: Table, sep = '\t'): string {
  const cell = (v: string | number | null) => {
    const s = v === null ? '' : String(v);
    return s.includes(sep) || /["\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  return table.map((r) => r.map(cell).join(sep)).join('\r\n');
}

/** Clipboard prefix of a chart copied from DATUM in Excel (spec JSON follows). */
export const CLIPBOARD_TOKEN = 'DATUM-CHART:';

/**
 * Turns clipboard text into a chart: a chart copied from DATUM in Excel
 * (keeps its data link) or plain cells copied from any spreadsheet.
 *
 * Args:
 *   text: Clipboard text.
 *
 * Returns:
 *   A chart spec (cells become a stacked or clustered column chart), or null
 *   if the text holds less than two rows and two columns.
 */
export function specFromClipboard(text: string): ChartSpec | null {
  const t = text.trim();
  if (t.startsWith(CLIPBOARD_TOKEN)) return JSON.parse(t.slice(CLIPBOARD_TOKEN.length)) as ChartSpec;
  // Keep leading tabs: Excel's header row starts with an empty corner cell.
  const table = parseDelimited(text.replace(/\s+$/, ''), '\t');
  if (table.length < 2 || table[0].length < 2) return null;
  const data = tableToData(table, 'bar');
  return { type: 'bar', variant: (data.series?.length ?? 0) > 1 ? 'stacked' : 'clustered', ...data };
}
