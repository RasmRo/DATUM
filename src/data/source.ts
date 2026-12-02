/**
 * Loads linked data sources (Excel, CSV, TSV) into chart specs.
 */
import { strFromU8 } from 'fflate';
import type { ChartSpec, DataLink } from '../core/types.ts';
import { parseDelimited, type Table, tableToData } from './table.ts';
import { readXlsx } from './xlsx.ts';

/**
 * Reads a table from file contents, choosing the parser by file extension.
 *
 * Args:
 *   bytes: File contents.
 *   filename: Name or path; `.xlsx`/`.xlsm` use the Excel reader, anything
 *     else is treated as delimited text.
 *   sheet: Worksheet name (Excel only).
 *   range: A1 range (Excel only).
 *
 * Returns:
 *   The table.
 */
export function readTable(bytes: Uint8Array, filename: string, sheet?: string, range?: string): Table {
  if (/\.xls[xm]$/i.test(filename)) return readXlsx(bytes).read(sheet, range);
  return parseDelimited(strFromU8(bytes).replace(/^﻿/, ''));
}

/**
 * Returns a copy of `spec` with its data replaced from a linked source.
 *
 * Args:
 *   spec: Chart spec with a `data` link.
 *   bytes: Contents of the linked file.
 *
 * Returns:
 *   The updated spec; series colours are kept by series name.
 */
export function applyLink(spec: ChartSpec, bytes: Uint8Array): ChartSpec {
  const link = spec.data as DataLink;
  const data = tableToData(readTable(bytes, link.source, link.sheet, link.range), spec.type, link.transpose);
  const colors = new Map((spec.series ?? []).map((s) => [s.name, s.color]));
  data.series?.forEach((s) => {
    const color = colors.get(s.name);
    if (color) s.color = color;
  });
  return { ...spec, ...data };
}
