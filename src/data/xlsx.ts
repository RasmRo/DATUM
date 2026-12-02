/**
 * A small, dependency-free .xlsx reader and writer: values only (cached
 * formula results), no styles beyond bold headers. Enough to link charts to
 * Excel ranges and to hand chart data back to Excel.
 */
import { strToU8, zipSync } from 'fflate';
import { Package } from '../ooxml/package.ts';
import { children, els, escapeXml, NS } from '../ooxml/xml.ts';
import type { Table } from './table.ts';

const SS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** A block of cells on one sheet. */
export interface CellRange {
  sheet: string;
  /** A1 range without `$`, e.g. `A1:F4`. */
  range: string;
}

/** A parsed workbook. */
export interface Workbook {
  /** Sheet names in workbook order. */
  sheets: string[];
  /** Named ranges that point at a single block of cells. */
  names: Record<string, CellRange>;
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

  const names: Record<string, CellRange> = {};
  for (const d of els(pkg.xml(book), SS, 'definedName')) {
    const target = parseNameTarget(d.textContent ?? '');
    const name = d.getAttribute('name') ?? '';
    if (target && !name.startsWith('_xlnm.')) names[name] = target;
  }

  return {
    sheets: sheets.map((s) => s.name),
    names,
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

/** Parses `Sheet1!$A$1:$F$4` or `'My sheet'!$A$1:$F$4`; null for formulas. */
function parseNameTarget(text: string): CellRange | null {
  const m = /^(?:'((?:[^']|'')+)'|([^!'"]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(text.trim());
  return m ? { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), range: m[3].replace(/\$/g, '') } : null;
}

/**
 * Converts a 1-based column number to its letters (`1` -> `A`, `28` -> `AB`).
 *
 * Args:
 *   col: Column number, starting at 1.
 *
 * Returns:
 *   The column letters.
 */
export function columnName(col: number): string {
  let out = '';
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  return out;
}

/** Returns the A1 range covered by a table placed at A1, e.g. `A1:F4`. */
export function tableRange(table: Table): string {
  const cols = Math.max(1, ...table.map((r) => r.length));
  return `A1:${columnName(cols)}${Math.max(1, table.length)}`;
}

/** Quotes a sheet name for use in a formula or defined name when needed. */
function sheetRef(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const STYLES =
  `<styleSheet xmlns="${SS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>` +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

/**
 * Writes a workbook. The first row and first column of every sheet are bold,
 * matching the datasheet layout (categories on top, series names left).
 *
 * Args:
 *   sheets: Sheets in order, each with a name and its rows (placed at A1).
 *   names: Named ranges to define, e.g. `{ DATUM_sales: { sheet: 'Data', range: 'A1:F4' } }`.
 *
 * Returns:
 *   The .xlsx file contents.
 */
export function writeXlsx(sheets: Array<{ name: string; rows: Table }>, names: Record<string, CellRange> = {}): Uint8Array {
  const files: Record<string, Uint8Array> = {};
  const put = (path: string, xml: string) => {
    files[path] = strToU8(XML + xml);
  };
  const overrides = sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
  put(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      `${overrides.join('')}</Types>`,
  );
  put('_rels/.rels', `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${DOC_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  const rels = sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${DOC_REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`);
  put('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${REL_NS}">${rels.join('')}<Relationship Id="rIdS" Type="${DOC_REL}/styles" Target="styles.xml"/></Relationships>`);
  const defined = Object.entries(names).map(([n, t]) => {
    const abs = t.range.replace(/([A-Z]+)(\d+)/gi, '$$$1$$$2');
    return `<definedName name="${escapeXml(n)}">${escapeXml(`${sheetRef(t.sheet)}!${abs}`)}</definedName>`;
  });
  put(
    'xl/workbook.xml',
    `<workbook xmlns="${SS}" xmlns:r="${DOC_REL}"><sheets>` +
      sheets.map((sh, i) => `<sheet name="${escapeXml(sh.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
      `</sheets>${defined.length ? `<definedNames>${defined.join('')}</definedNames>` : ''}</workbook>`,
  );
  put('xl/styles.xml', STYLES);
  sheets.forEach((sh, i) => put(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(sh.rows)));
  return zipSync(files, { level: 6 });
}

function sheetXml(rows: Table): string {
  const body = rows
    .map((row, r) => {
      const cells = row.map((v, c) => {
        if (v === null || v === '') return '';
        const ref = `${columnName(c + 1)}${r + 1}`;
        const bold = r === 0 || c === 0 ? ' s="1"' : '';
        return typeof v === 'number' ? `<c r="${ref}"${bold}><v>${v}</v></c>` : `<c r="${ref}"${bold} t="inlineStr"><is><t>${escapeXml(v)}</t></is></c>`;
      });
      return `<row r="${r + 1}">${cells.join('')}</row>`;
    })
    .join('');
  return `<worksheet xmlns="${SS}"><cols><col min="1" max="1" width="22" customWidth="1"/></cols><sheetData>${body}</sheetData></worksheet>`;
}
