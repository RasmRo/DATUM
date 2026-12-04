/**
 * Loads linked data sources (Excel, CSV, TSV) into chart specs.
 */
import { strFromU8 } from 'fflate';
import type { ChartSpec, DataLink } from '../core/types.ts';
import { parseDelimited, type Table, tableToData } from './table.ts';
import { readXlsx } from './xlsx.ts';

/** Where the data sits in a workbook; ignored for CSV/TSV. */
export interface TableRef {
  /** Named range; takes precedence over `sheet`/`range`. */
  name?: string;
  sheet?: string;
  range?: string;
}

/**
 * Reads a table from file contents, choosing the parser by file extension.
 *
 * Args:
 *   bytes: File contents.
 *   filename: Name or path; `.xlsx`/`.xlsm` use the Excel reader, anything
 *     else is treated as delimited text.
 *   ref: Named range, or sheet and A1 range (Excel only).
 *
 * Returns:
 *   The table.
 *
 * Raises:
 *   Error: If the sheet or named range does not exist.
 */
export function readTable(bytes: Uint8Array, filename: string, ref: TableRef = {}): Table {
  if (!/\.xls[xm]$/i.test(filename)) return parseDelimited(strFromU8(bytes).replace(/^\ufeff/, ''));
  const book = readXlsx(bytes);
  if (!ref.name) return book.read(ref.sheet, ref.range);
  const key = Object.keys(book.names).find((n) => n.toLowerCase() === ref.name!.toLowerCase());
  if (!key) throw new Error(`Named range "${ref.name}" not found in ${filename}. Names: ${Object.keys(book.names).join(', ') || 'none'}`);
  return book.read(book.names[key].sheet, book.names[key].range);
}

/**
 * Returns a copy of `spec` with its data replaced from a linked source.
 *
 * Args:
 *   spec: Chart spec with a `data` link.
 *   bytes: Contents of the linked file.
 *
 * Returns:
 *   The updated spec with `data.updated` set; series and per-value colours
 *   are kept by series name.
 */
export function applyLink(spec: ChartSpec, bytes: Uint8Array): ChartSpec {
  const link = spec.data as DataLink;
  return applyTable(spec, readTable(bytes, link.source, link));
}

/**
 * Returns a copy of `spec` with its data replaced by `table` (e.g. cells sent
 * live from Excel).
 *
 * Args:
 *   spec: Chart spec with a `data` link.
 *   table: Categories in the first row, one series per row (or per column
 *     when the link is transposed).
 *
 * Returns:
 *   The updated spec with `data.updated` set. Colours, per-value colours and
 *   line/column choices are kept by series name.
 */
export function applyTable(spec: ChartSpec, table: Table): ChartSpec {
  const link = spec.data as DataLink;
  // Named cells (DATUM's links) keep their blank rows and columns: room for more data.
  const data = tableToData(table, spec.type, link.transpose, Boolean(link.name));
  const before = new Map((spec.series ?? []).map((s) => [s.name, s]));
  data.series?.forEach((s) => {
    const old = before.get(s.name);
    if (old?.color) s.color = old.color;
    if (old?.type) s.type = old.type;
    if (old?.pointColors) s.pointColors = old.pointColors.slice(0, s.values.length);
  });
  return { ...spec, ...data, data: { ...link, updated: new Date().toISOString() } };
}

/**
 * Excel defined name for a chart's data range, e.g. `DATUM_revenue_2025`.
 * Named ranges grow with inserted rows, so links survive edits in Excel.
 *
 * Args:
 *   id: Chart id.
 *
 * Returns:
 *   A valid Excel name.
 */
export function rangeName(id: string): string {
  return `DATUM_${id.replace(/[^A-Za-z0-9_]/g, '_')}`;
}
