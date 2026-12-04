/**
 * Identifying linked data: which workbook and which cells a chart reads.
 *
 * Shared by the task panes (Excel and PowerPoint) and DATUM Desktop, which
 * matches PowerPoint's links to the workbooks open in Excel.
 */
import type { ChartSpec, DataLink } from '../core/types.ts';

/** A data link as DATUM Desktop sees it: workbook plus cells. */
export type LinkRef = Pick<DataLink, 'source' | 'name' | 'sheet' | 'range'> & {
  /** The chart the cells feed, for listing a workbook's connections in Excel. */
  chart?: { id: string; title?: string; slide: number };
};

/**
 * Stable key for the cells of a link, independent of the workbook:
 * `name:datum_c_1a2b3c` or `range:sheet1!A1:E6`.
 */
export function linkKey(link: Pick<DataLink, 'name' | 'sheet' | 'range'>): string {
  if (link.name) return `name:${link.name.toLowerCase()}`;
  return `range:${(link.sheet ?? '').toLowerCase()}!${(link.range ?? '').toUpperCase()}`;
}

/** Last path segment of a file path or URL, decoded. */
export function baseName(path: string): string {
  const last = path.split(/[\\/]/).pop() ?? path;
  try {
    return decodeURIComponent(last);
  } catch {
    return last;
  }
}

/** True for absolute paths (`C:\`, `\\server`, `/`) and URLs. */
export function isAbsoluteRef(ref: string): boolean {
  return /^([a-z][a-z0-9+.-]*:\/\/|[a-z]:[\\/]|[\\/])/i.test(ref);
}

/** Comparable form of a workbook path or URL: decoded, forward slashes, lower case. */
export function bookKey(ref: string): string {
  let s = ref.trim().replace(/^file:\/\/(localhost)?/i, '');
  try {
    s = decodeURIComponent(s);
  } catch {
    // Keep undecodable references as they are.
  }
  return s.replace(/\\/g, '/').replace(/\/+/g, '/').toLowerCase();
}

/**
 * Whether two references name the same workbook. Relative references (as the
 * CLI writes them) only carry the file name reliably, so those match by name.
 */
export function sameBook(a: string, b: string): boolean {
  if (bookKey(a) === bookKey(b)) return true;
  if (isAbsoluteRef(a) && isAbsoluteRef(b)) return false;
  return baseName(a).toLowerCase() === baseName(b).toLowerCase();
}

/** The data-carrying fields of a spec, for change detection. */
function dataOf(spec: ChartSpec): string {
  return JSON.stringify([spec.categories, spec.series?.map((s) => [s.name, s.values]), spec.tasks, spec.widths]);
}

/** True when two specs show the same numbers (formatting is ignored). */
export function sameData(a: ChartSpec, b: ChartSpec): boolean {
  return dataOf(a) === dataOf(b);
}
