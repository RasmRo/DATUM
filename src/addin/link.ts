/**
 * Excel <-> PowerPoint data links in the PowerPoint task pane.
 *
 * - Excel to PowerPoint: link a chart to a workbook (named range, or sheet
 *   and range), then "Update" re-reads the saved file. A chart copied from
 *   DATUM in Excel arrives already linked.
 * - PowerPoint to Excel: copy the datasheet (paste into any sheet) or export
 *   it as a new linked workbook to edit in Excel.
 */
import type { ChartSpec, DataLink } from '../core/types.ts';
import { applyLink, rangeName, readTable } from '../data/source.ts';
import { specFromClipboard, specToTable, tableToData, toDelimited } from '../data/table.ts';
import { readXlsx, tableRange, writeXlsx } from '../data/xlsx.ts';
import { baseName, openFile, readLinked, remember, saveFile } from './files.ts';
import { ago, button, copyText, h, select, textInput } from './ui.ts';

type Status = (text: string, error?: boolean) => void;

/**
 * The data source bar above the datasheet.
 *
 * Args:
 *   current: Returns the chart spec as edited so far (read on each click,
 *     since the datasheet changes it without redrawing this bar).
 *   change: Receives an updated copy.
 *   status: Shows a message in the status line.
 *
 * Returns:
 *   The bar element.
 */
export function linkBar(current: () => ChartSpec, change: (s: ChartSpec) => void, status: Status): HTMLElement {
  const panel = h('div', { class: 'link-panel' });
  const copy = button('Copy data', () => void copyData(current(), status), 'ghost', 'Copy the datasheet; paste it into Excel with Ctrl+V');
  const exportBtn = button('Export to Excel…', () => void exportExcel(current(), change, status), 'ghost', 'Save the data as a workbook linked to this chart');

  const d = current().data;
  if (!d) {
    const link = button('Link Excel file…', () => void chooseLink(panel, current(), change, status), 'ghost', 'Use data from an Excel or CSV file');
    return h('div', { class: 'link' }, h('div', { class: 'row wrap tools' }, link, copy, exportBtn), panel);
  }

  const where = d.name ?? [d.sheet, d.range].filter(Boolean).join(' ');
  const update = button('Update from Excel', () => void updateOne(current(), change, status), 'secondary', 'Read the saved workbook again');
  const unlink = button('Unlink', () => change({ ...current(), data: undefined }), 'ghost', 'Keep the numbers, remove the link');
  return h(
    'div',
    { class: 'link linked' },
    h(
      'div',
      { class: 'row between' },
      h('div', { class: 'source', title: `${d.source}${where ? ` · ${where}` : ''}` }, h('strong', {}, baseName(d.source)), h('span', { class: 'muted' }, ` ${where ? `· ${where} ` : ''}· updated ${ago(d.updated)}`)),
      update,
    ),
    h('div', { class: 'row wrap tools' }, copy, exportBtn, unlink),
    h('p', { class: 'hint' }, 'Edit the numbers in Excel and save (Ctrl+S), then click Update from Excel.'),
    panel,
  );
}

/** Re-reads a chart's linked file and applies the new data. */
async function updateOne(spec: ChartSpec, change: (s: ChartSpec) => void, status: Status): Promise<void> {
  try {
    const bytes = await readLinked(spec.data!.source);
    if (!bytes) return;
    change(applyLink(spec, bytes));
    status('Data updated from Excel. Click Update chart to apply it to the slide.');
  } catch (e) {
    status((e as Error).message, true);
  }
}

/**
 * Reads every linked file once and returns a function that updates a spec.
 * Asks for each file that cannot be read silently.
 *
 * Args:
 *   specs: Linked chart specs.
 *
 * Returns:
 *   Updater for `rewriteCharts`, and the files the user skipped.
 */
export async function loadSources(specs: ChartSpec[]): Promise<{ update: (s: ChartSpec) => ChartSpec | null; skipped: string[] }> {
  const files = new Map<string, Uint8Array | null>();
  for (const source of new Set(specs.map((s) => (s.data as DataLink).source))) files.set(source, await readLinked(source));
  return {
    update: (s) => {
      const bytes = s.data ? files.get(s.data.source) : null;
      return bytes ? applyLink(s, bytes) : null;
    },
    skipped: [...files].filter(([, b]) => !b).map(([name]) => name),
  };
}

/** Lets the user pick a workbook and the block of cells to link. */
async function chooseLink(panel: HTMLElement, spec: ChartSpec, change: (s: ChartSpec) => void, status: Status): Promise<void> {
  const picked = await openFile();
  if (!picked) return;
  if (picked.handle) await remember(picked.name, picked.handle);
  const apply = (link: DataLink) => {
    try {
      const data = tableToData(readTable(picked.bytes, picked.name, link), spec.type, link.transpose);
      change({ ...spec, ...data, data: { ...link, updated: new Date().toISOString() } });
      status(`Linked to ${picked.name}.`);
    } catch (e) {
      status((e as Error).message, true);
    }
  };
  if (!/\.xls[xm]$/i.test(picked.name)) return apply({ source: picked.name });

  const book = readXlsx(picked.bytes);
  const names = Object.keys(book.names);
  let choice = names.includes(rangeName(spec.id ?? '')) ? rangeName(spec.id!) : (names[0] ?? '');
  const sheet = select(book.sheets.map((s) => [s, s] as [string, string]), book.sheets[0], () => {}, 'Sheet');
  const range = textInput('A1:F5 (optional)', '', () => {}, 'small');
  const cells = h('div', { class: 'row wrap' }, sheet, range);
  const options: Array<[string, string]> = [...names.map((n) => [n, n] as [string, string]), ['', 'Sheet and range…']];
  const pickName = select(options, choice, (v) => {
    choice = v;
    cells.hidden = v !== '';
  }, 'Named range');
  cells.hidden = choice !== '';
  const ok = button('Link', () => {
    apply(choice ? { source: picked.name, name: choice } : { source: picked.name, sheet: sheet.value, range: range.value.trim() || undefined });
    panel.replaceChildren();
  }, 'secondary');
  panel.replaceChildren(
    h('strong', {}, picked.name),
    names.length ? h('div', { class: 'row wrap' }, h('span', { class: 'muted' }, 'Range'), pickName) : h('span', {}),
    cells,
    h('div', { class: 'row' }, ok, button('Cancel', () => panel.replaceChildren())),
    h('p', { class: 'hint' }, 'Layout: categories in the first row, one series per row. Named ranges grow with inserted rows, so prefer them.'),
  );
}

async function copyData(spec: ChartSpec, status: Status): Promise<void> {
  try {
    await copyText(toDelimited(specToTable(spec)));
    status('Copied. Paste into Excel with Ctrl+V.');
  } catch (e) {
    status((e as Error).message, true);
  }
}

/** Saves the datasheet as a workbook with a named range and links the chart to it. */
async function exportExcel(spec: ChartSpec, change: (s: ChartSpec) => void, status: Status): Promise<void> {
  const table = specToTable(spec);
  const name = rangeName(spec.id!);
  const bytes = writeXlsx([{ name: 'Data', rows: table }], { [name]: { sheet: 'Data', range: tableRange(table) } });
  const suggested = `${(spec.title || spec.id || 'chart').replace(/[^\w\- ]+/g, '').trim() || 'chart'}.xlsx`;
  try {
    const file = await saveFile(suggested, bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    if (!file) return;
    change({ ...spec, data: { source: file, name, updated: new Date().toISOString() } });
    status(`Saved ${file}. Edit it in Excel, save, then click Update from Excel.`);
  } catch (e) {
    status((e as Error).message, true);
  }
}

/**
 * A paste box: click it and press Ctrl+V to create a chart from the clipboard.
 *
 * Args:
 *   onSpec: Receives the pasted chart.
 *   status: Status line.
 */
export function pasteBox(onSpec: (s: ChartSpec) => void, status: Status): HTMLElement {
  const box = h(
    'div',
    { class: 'paste', tabindex: '0', role: 'textbox', 'aria-label': 'Paste data from Excel' },
    h('strong', {}, 'Paste from Excel'),
    h('span', { class: 'muted' }, 'Copy cells (or a chart from DATUM in Excel), click here, press Ctrl+V.'),
  );
  box.addEventListener('paste', (e) => {
    e.preventDefault();
    try {
      const spec = specFromClipboard(e.clipboardData?.getData('text/plain') ?? '');
      if (spec) onSpec(spec);
      else status('Nothing to chart: copy at least two rows and two columns.', true);
    } catch (err) {
      status(`Could not read the clipboard: ${(err as Error).message}`, true);
    }
  });
  return box;
}
