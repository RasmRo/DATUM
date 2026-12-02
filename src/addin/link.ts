/**
 * Excel <-> PowerPoint data links in the PowerPoint task pane.
 *
 * With DATUM Desktop, links are live: charts follow the linked cells while
 * Excel is open and the saved workbook otherwise, and "Edit in Excel" opens a
 * chart's data as a linked workbook. Without it, links work through files:
 * "Update from Excel" re-reads the saved workbook, and data goes to Excel by
 * export or the clipboard.
 */
import { newId } from '../core/spec.ts';
import type { ChartSpec, DataLink } from '../core/types.ts';
import { baseName } from '../data/links.ts';
import { applyLink, applyTable, rangeName, readTable } from '../data/source.ts';
import { specFromClipboard, specToTable, tableToData, toDelimited } from '../data/table.ts';
import { readXlsx, tableRange, writeXlsx } from '../data/xlsx.ts';
import type { Desktop } from './desktop.ts';
import { openFile, readLinked, remember, saveFile } from './files.ts';
import type { ChartLink, LinkState, LiveLinks } from './live.ts';
import { ago, button, copyText, h, select, textInput, toggle } from './ui.ts';

type Status = (text: string, error?: boolean) => void;

/** What the link controls need from the pane. */
export interface LinkEnv {
  desktop: Desktop | null;
  live: LiveLinks | null;
  /** The presentation's path or URL. */
  doc: string;
  /** Saves the edited chart to the slide (so a new link takes effect). */
  commit: () => Promise<void>;
}

/** Plain-language link states. */
export const STATE_TEXT: Record<LinkState, string> = {
  live: 'live from Excel',
  file: 'from the saved workbook',
  missing: 'workbook not found',
  error: 'error',
  unknown: 'checking…',
};

/** A status dot for a linked chart. */
export function stateDot(c: Pick<ChartLink, 'state' | 'pending'>): HTMLElement {
  const cls = c.pending ? 'pending' : c.state;
  return h('span', { class: `state ${cls}`, title: c.pending ? 'New data in Excel' : STATE_TEXT[c.state] });
}

/**
 * The data source bar above the datasheet.
 *
 * Args:
 *   current: Returns the chart spec as edited so far (read on each click,
 *     since the datasheet changes it without redrawing this bar).
 *   change: Receives an updated copy.
 *   status: Shows a message in the status line.
 *   env: DATUM Desktop connection and live link state.
 *
 * Returns:
 *   The bar element.
 */
export function linkBar(current: () => ChartSpec, change: (s: ChartSpec) => void, status: Status, env: LinkEnv): HTMLElement {
  const panel = h('div', { class: 'link-panel' });
  const copy = button('Copy data', () => void copyData(current(), status), 'ghost', 'Copy the datasheet; paste it into Excel with Ctrl+V');
  const pick = button('Link Excel file…', () => void chooseLink(panel, current(), change, status), 'ghost', 'Use data from an Excel or CSV file');

  const d = current().data;
  if (!d) {
    if (env.desktop) {
      const edit = button('Edit in Excel', () => void editInExcel(current(), change, status, env), 'secondary', 'Save the data as a workbook next to this presentation, linked to this chart, and open it');
      return h(
        'div',
        { class: 'link' },
        h('div', { class: 'row wrap tools' }, edit, pick, copy),
        panel,
        h('p', { class: 'hint' }, 'Or select cells in Excel, open DATUM there and click Send to PowerPoint.'),
      );
    }
    const exportBtn = button('Export to Excel…', () => void exportExcel(current(), change, status), 'ghost', 'Save the data as a workbook linked to this chart');
    return h('div', { class: 'link' }, h('div', { class: 'row wrap tools' }, pick, copy, exportBtn), panel);
  }

  const where = d.name ?? [d.sheet, d.range].filter(Boolean).join(' ');
  const unlink = button('Unlink', () => change({ ...current(), data: undefined }), 'ghost', 'Keep the numbers, remove the link');
  const source = (state: string) =>
    h(
      'div',
      { class: 'source', title: `${d.source}${where ? ` · ${where}` : ''}` },
      h('strong', {}, baseName(d.source)),
      h('span', { class: 'muted' }, ` ${where ? `· ${where} ` : ''}· ${state}`),
    );

  if (!env.desktop) {
    const update = button('Update from Excel', () => void updateOne(current(), change, status), 'secondary', 'Read the saved workbook again');
    return h(
      'div',
      { class: 'link linked' },
      h('div', { class: 'row between' }, source(`updated ${ago(d.updated)}`), update),
      h('div', { class: 'row wrap tools' }, copy, unlink),
      h('p', { class: 'hint' }, 'Edit the numbers in Excel and save (Ctrl+S), then click Update from Excel.'),
      panel,
    );
  }

  const live = env.live?.charts.find((c) => c.spec.id === current().id);
  const state = live?.error ?? (live ? STATE_TEXT[live.state] : 'not on a slide yet');
  const open = button('Open in Excel', () => void env.desktop!.open(d.source, env.doc).catch((e: Error) => status(e.message, true)), 'ghost', d.source);
  const auto = toggle('Update automatically', d.auto !== false, (on) => change({ ...current(), data: { ...current().data!, auto: on } }), 'Redraw the chart as soon as the data changes in Excel');
  const apply =
    live?.pending && live.table
      ? button('Use new data', () => change(applyTable(current(), live.table!)), 'secondary', 'Take the new numbers from Excel into this chart')
      : null;
  return h(
    'div',
    { class: 'link linked' },
    h('div', { class: 'row between' }, h('div', { class: 'row' }, live ? stateDot(live) : '', source(state)), apply ?? open),
    h('div', { class: 'row wrap tools' }, auto, ...(apply ? [open] : []), copy, unlink),
    h('p', { class: 'hint' }, d.auto !== false ? 'Changes in Excel appear here as you type (or when the workbook is saved).' : 'New data from Excel waits until you click Update.'),
  );
}

/** Saves the chart's data as a linked workbook next to the deck and opens it in Excel. */
async function editInExcel(spec: ChartSpec, change: (s: ChartSpec) => void, status: Status, env: LinkEnv): Promise<void> {
  const withId = spec.id ? spec : { ...spec, id: newId() };
  const table = specToTable(withId);
  const name = rangeName(withId.id!);
  const bytes = writeXlsx([{ name: 'Data', rows: table }], { [name]: { sheet: 'Data', range: tableRange(table) } });
  try {
    status('Opening in Excel…');
    const path = await env.desktop!.exportBook(env.doc, `${fileStem(withId)}.xlsx`, bytes, true);
    change({ ...withId, data: { source: path, name, updated: new Date().toISOString() } });
    await env.commit();
    status(`Linked to ${baseName(path)}. Save in Excel (Ctrl+S) to update the chart; open DATUM in Excel for updates as you type.`);
  } catch (e) {
    status((e as Error).message, true);
  }
}

const fileStem = (spec: ChartSpec) => (spec.title || spec.id || 'chart').replace(/[^\w\- ]+/g, '').trim() || 'chart';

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
  const withId = spec.id ? spec : { ...spec, id: newId() };
  const table = specToTable(withId);
  const name = rangeName(withId.id!);
  const bytes = writeXlsx([{ name: 'Data', rows: table }], { [name]: { sheet: 'Data', range: tableRange(table) } });
  try {
    const file = await saveFile(`${fileStem(withId)}.xlsx`, bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    if (!file) return;
    change({ ...withId, data: { source: file, name, updated: new Date().toISOString() } });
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
