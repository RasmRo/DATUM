/**
 * A small, dependency-free .xlsx reader: values only (cached formula results),
 * no styles. Enough to link charts to Excel ranges.
 */
import { Package } from '../ooxml/package.ts';
import { children, els, NS } from '../ooxml/xml.ts';
import type { Table } from './table.ts';

const SS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** A parsed workbook. */
export interface Workbook {
  /** Sheet names in workbook order. */
  sheets: string[];
  /**
   * Reads cell values from a sheet.
   *
   * Args:
   *   sheet: Sheet name; defaults to the first sheet.
   *   range: A1 range such as `B2:F8`; defaults to the used range.
   *
   * Returns:
   *   The values as a dense grid (empty cells are null).
   */
  read(sheet?: string, range?: string): Table;
}

/**
 * Opens an .xlsx file.
 *
 * Args:
 *   bytes: The file contents.
 *
 * Returns:
 *   The workbook.
 */
export function readXlsx(bytes: Uint8Array): Workbook {
  const pkg = new Package(bytes);
  const book = 'xl/workbook.xml';
  const rels = new Map(pkg.rels(book).map((r) => [r.id, r.target]));
  const sheets = els(pkg.xml(book), SS, 'sheet').map((s) => ({ name: s.getAttribute('name')!, path: rels.get(s.getAttributeNS(NS.r, 'id')!)! }));
  const strings = pkg.has('xl/sharedStrings.xml')
    ? els(pkg.xml('xl/sharedStrings.xml'), SS, 'si').map((si) => els(si, SS, 't').map((t) => t.textContent ?? '').join(''))
    : [];

  return {
    sheets: sheets.map((s) => s.name),
    read(sheet, range) {
      const found = sheet ? sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase()) : sheets[0];
      if (!found) throw new Error(`Sheet "${sheet}" not found. Sheets: ${sheets.map((s) => s.name).join(', ')}`);
      const cells = new Map<string, string | number>();
      let maxR = 0;
      let maxC = 0;
      for (const c of els(pkg.xml(found.path), SS, 'c')) {
        const [col, row] = parseRef(c.getAttribute('r')!);
        const t = c.getAttribute('t');
        const v = children(c, SS, 'v')[0]?.textContent ?? '';
        let value: string | number | undefined;
        if (t === 's') value = strings[Number(v)];
        else if (t === 'inlineStr') value = els(c, SS, 't').map((x) => x.textContent).join('');
        else if (t === 'str' || t === 'e') value = v;
        else if (t === 'b') value = v === '1' ? 'TRUE' : 'FALSE';
        else if (v !== '') value = Number(v);
        if (value === undefined || value === '') continue;
        cells.set(`${col},${row}`, value);
        maxR = Math.max(maxR, row);
        maxC = Math.max(maxC, col);
      }
      const [[c0, r0], [c1, r1]] = range ? parseRange(range) : [[1, 1], [maxC, maxR]];
      const out: Table = [];
      for (let r = r0; r <= r1; r++) {
        const row: Table[number] = [];
        for (let c = c0; c <= c1; c++) row.push(cells.get(`${c},${r}`) ?? null);
        out.push(row);
      }
      return out;
    },
  };
}

/** Parses `B12` into 1-based `[column, row]`. */
function parseRef(ref: string): [number, number] {
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref.trim());
  if (!m) throw new Error(`Invalid cell reference "${ref}"`);
  const col = [...m[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  return [col, Number(m[2])];
}

/** Parses `A1:C5` (or a single cell) into corner coordinates. */
function parseRange(range: string): [[number, number], [number, number]] {
  const [a, b = a] = range.split(':');
  const [p, q] = [parseRef(a), parseRef(b)];
  return [
    [Math.min(p[0], q[0]), Math.min(p[1], q[1])],
    [Math.max(p[0], q[0]), Math.max(p[1], q[1])],
  ];
}
