/**
 * DATUM in Excel: turn the selected cells into a chart for PowerPoint.
 *
 * The chart's cells get a name, `DATUM_<id>` (named ranges grow with inserted
 * rows, so the link survives edits).
 *
 * - With DATUM Desktop: "Send to PowerPoint" inserts the chart into the deck
 *   in use, and this pane sends the linked cells whenever they change, so
 *   charts in PowerPoint update as you type (think-cell style).
 * - Without it: the chart is copied with its link and pasted into DATUM in
 *   PowerPoint; later edits arrive with "Update from Excel" after saving.
 */
import { layout } from '../charts/index.ts';
import { newId, normalizeSpec, SpecError } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, Theme } from '../core/types.ts';
import { rangeName } from '../data/source.ts';
import { CLIPBOARD_TOKEN, type Table, tableToData } from '../data/table.ts';
import type { CellRequest } from '../desktop/protocol.ts';
import { autoload, connectDesktop, type Desktop } from './desktop.ts';
import { toSvg } from '../render/svg.ts';
import { PRESETS } from './presets.ts';
import { button, copyText, h } from './ui.ts';

type Status = (text: string, error?: boolean) => void;

/** True when running in Excel with the APIs this pane needs. */
export function excelReady(): boolean {
  return typeof Office !== 'undefined' && Office.context?.requirements?.isSetSupported('ExcelApi', '1.4') === true;
}

interface Selection {
  table: Table;
  address: string;
  /** Existing DATUM name that covers exactly this range. */
  name?: string;
}

/**
 * Builds the Excel pane.
 *
 * Args:
 *   main: Container to render into.
 *   theme: Company or workbook theme for the preview.
 *   status: Status line.
 */
export async function excelPane(main: HTMLElement, theme: DeepPartial<Theme>, status: Status): Promise<void> {
  const full = mergeTheme(DEFAULT_THEME, theme);
  let preset = PRESETS[0];
  let current: Selection | null = null;
  const desktop = await connectDesktop('excel', Office.context.document.url ?? '');
  const preview = h('div', { class: 'preview', 'aria-label': 'Chart preview' });
  const copy = desktop
    ? button('Send to PowerPoint', () => void share(true), 'primary dirty', 'Insert the chart into the presentation you used last')
    : button('Copy chart for PowerPoint', () => void share(false), 'primary dirty');
  const copyOnly = button('Copy', () => void share(false), 'ghost', 'Copy the chart; paste it in DATUM in PowerPoint');
  copyOnly.hidden = !desktop;
  const linked = h('div', {});

  const tiles = PRESETS.filter((p) => p.spec.type !== 'gantt').map((p) => {
    const b = h('button', { class: 'tile small', type: 'button', title: p.label });
    b.innerHTML = p.icon;
    b.append(h('span', {}, p.label));
    b.addEventListener('click', () => {
      preset = p;
      tiles.forEach((t) => t.classList.toggle('on', t === b));
      draw();
    });
    return b;
  });
  tiles[0].classList.add('on');

  const specFor = (sel: Selection): ChartSpec => {
    const data = tableToData(sel.table, preset.spec.type);
    const base = structuredClone(preset.spec);
    return { ...base, ...data, id: sel.name?.slice('DATUM_'.length), decorations: undefined, title: undefined, subtitle: undefined, note: undefined };
  };

  function draw(): void {
    if (!current || current.table.length < 2 || current.table[0].length < 2) {
      preview.replaceChildren(h('p', { class: 'hint' }, 'Select at least two rows and two columns: categories in the first row, one series per row.'));
      copy.disabled = copyOnly.disabled = true;
      return;
    }
    try {
      preview.innerHTML = toSvg(layout(specFor(current), full));
      copy.disabled = copyOnly.disabled = false;
    } catch (e) {
      const issues = e instanceof SpecError ? e.issues : [(e as Error).message];
      preview.replaceChildren(h('ul', { class: 'issues' }, ...issues.map((i) => h('li', {}, i))));
      copy.disabled = copyOnly.disabled = true;
    }
  }

  /** Names the selected cells and hands the chart to PowerPoint (sent live, or copied). */
  async function share(send: boolean): Promise<void> {
    if (!current) return;
    const url = Office.context.document.url ?? '';
    if (!url) return status('Save the workbook first, so PowerPoint can find it later.', true);
    try {
      // Ids made here are valid in Excel names, so name and id map 1:1.
      const spec = normalizeSpec({ ...specFor(current), id: current.name ? current.name.slice('DATUM_'.length) : newId().replace('-', '_') });
      const name = rangeName(spec.id!);
      await Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange();
        const existing = ctx.workbook.names.getItemOrNullObject(name);
        await ctx.sync();
        if (existing.isNullObject) ctx.workbook.names.add(name, range, 'Linked to a DATUM chart in PowerPoint');
        await ctx.sync();
      });
      current.name = name;
      spec.data = { source: url, name, updated: new Date().toISOString() };
      if (desktop) autoload();
      if (send && desktop) {
        try {
          await desktop.send(spec);
          status('Sent to PowerPoint. The chart updates as you change these cells.');
          return void (await listLinked());
        } catch (e) {
          status(`${(e as Error).message} The chart was copied instead: paste it in DATUM in PowerPoint.`, true);
        }
      }
      await copyText(CLIPBOARD_TOKEN + JSON.stringify(spec));
      if (!send || !desktop) status('Copied. In PowerPoint, open DATUM, click "Paste from Excel" and press Ctrl+V.');
      await listLinked();
    } catch (e) {
      status((e as Error).message, true);
    }
  }

  async function readSelection(): Promise<void> {
    current = await Excel.run(async (ctx) => {
      const range = ctx.workbook.getSelectedRange();
      range.load('values,address,rowCount,columnCount');
      const names = ctx.workbook.names;
      names.load('items/name');
      await ctx.sync();
      if (range.rowCount * range.columnCount > 5000) return null;
      const refs = names.items.filter((n) => n.name.startsWith('DATUM_')).map((n) => [n, n.getRangeOrNullObject()] as const);
      refs.forEach(([, r]) => r.load('address'));
      await ctx.sync();
      const same = refs.find(([, r]) => !r.isNullObject && r.address === range.address);
      return { table: toTable(range.values as unknown[][]), address: range.address, name: same?.[0].name };
    }).catch(() => null);
    draw();
  }

  async function listLinked(): Promise<void> {
    const items = await Excel.run(async (ctx) => {
      const names = ctx.workbook.names;
      names.load('items/name');
      await ctx.sync();
      const refs = names.items.filter((n) => n.name.startsWith('DATUM_')).map((n) => [n.name, n.getRangeOrNullObject()] as const);
      refs.forEach(([, r]) => r.load('address'));
      await ctx.sync();
      return refs.filter(([, r]) => !r.isNullObject).map(([name, r]) => ({ name, address: r.address }));
    }).catch(() => []);
    if (!items.length) return linked.replaceChildren();
    const rows = items.map((it) =>
      h(
        'div',
        { class: 'row between series' },
        h('span', { class: 'name', title: it.address }, `${it.name.slice('DATUM_'.length)} · ${it.address.split('!').pop()}`),
        button('Select', () => void selectName(it.name), 'ghost', 'Select these cells'),
      ),
    );
    linked.replaceChildren(
      h('h3', {}, 'Charts linked to this workbook'),
      ...rows,
      h(
        'p',
        { class: 'hint' },
        desktop
          ? 'Charts in open presentations update as you change these cells. Closed ones update when they are opened.'
          : 'Change the numbers, save the workbook (Ctrl+S), then click Update in DATUM in PowerPoint.',
      ),
    );
  }

  main.replaceChildren(
    h(
      'section',
      {},
      h('h2', {}, 'Chart from Excel'),
      h(
        'ol',
        { class: 'steps' },
        h('li', {}, 'Select your data: categories in the first row, one series per row.'),
        h('li', {}, 'Pick a chart type.'),
        h('li', {}, desktop ? 'Send it to PowerPoint. It stays linked and updates live.' : 'Copy, then paste it in DATUM in PowerPoint. It stays linked.'),
      ),
      h('div', { class: 'tiles compact' }, ...tiles),
      preview,
      linked,
      h('div', { class: 'footer' }, copyOnly, copy),
    ),
  );
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => void readSelection());
  await readSelection();
  await listLinked();
  if (desktop) await sendCellsLive(desktop);
}

/**
 * Sends the cells PowerPoint asks for, and again whenever the workbook
 * changes or recalculates, so linked charts update as you type.
 *
 * Args:
 *   desktop: Connection to DATUM Desktop.
 */
async function sendCellsLive(desktop: Desktop): Promise<void> {
  let wanted: CellRequest[] = [];
  const sent = new Map<string, string>();
  let timer = 0;
  const send = async () => {
    if (!wanted.length) return;
    const tables = await readCells(wanted).catch(() => []);
    const changed = tables.filter((t) => sent.get(t.key) !== JSON.stringify(t.table));
    changed.forEach((t) => sent.set(t.key, JSON.stringify(t.table)));
    if (changed.length) await desktop.push(changed).catch(() => undefined);
  };
  const soon = () => {
    clearTimeout(timer);
    timer = window.setTimeout(() => void send(), 250);
  };
  desktop.on((e) => {
    if (e.type !== 'interest') return;
    wanted = e.cells;
    sent.clear();
    soon();
  });
  const supports = (v: string) => Office.context.requirements.isSetSupported('ExcelApi', v);
  await Excel.run(async (ctx) => {
    if (supports('1.9')) ctx.workbook.worksheets.onChanged.add(async () => soon());
    if (supports('1.8')) ctx.workbook.worksheets.onCalculated.add(async () => soon());
    await ctx.sync();
  });
  // Workbooks with links load DATUM when opened, so links stay live with the pane closed.
  if (await hasLinks()) autoload();
}

/** Reads requested cells: named ranges, or sheet and range (used range when omitted). */
async function readCells(cells: CellRequest[]): Promise<Array<{ key: string; table: Table }>> {
  return Excel.run(async (ctx) => {
    const book = ctx.workbook;
    const refs = cells.map((c) =>
      c.name ? { c, name: book.names.getItemOrNullObject(c.name) } : { c, sheet: c.sheet ? book.worksheets.getItemOrNullObject(c.sheet) : book.worksheets.getFirst() },
    );
    await ctx.sync();
    const ranges = refs.map((r) => {
      if (r.name) return r.name.isNullObject ? null : r.name.getRangeOrNullObject();
      if (!r.sheet || r.sheet.isNullObject) return null;
      return r.c.range ? r.sheet.getRange(r.c.range) : r.sheet.getUsedRangeOrNullObject(true);
    });
    ranges.forEach((r) => r?.load('values'));
    await ctx.sync();
    return ranges.flatMap((r, i) => (r && !r.isNullObject ? [{ key: refs[i].c.key, table: toTable(r.values) }] : []));
  });
}

/** Excel cell values as a datasheet table: empty cells become null. */
function toTable(values: unknown[][]): Table {
  return values.map((row) => row.map((v) => (v === '' || v === null ? null : typeof v === 'number' ? v : String(v))));
}

async function hasLinks(): Promise<boolean> {
  return Excel.run(async (ctx) => {
    const names = ctx.workbook.names;
    names.load('items/name');
    await ctx.sync();
    return names.items.some((n) => n.name.startsWith('DATUM_'));
  }).catch(() => false);
}

async function selectName(name: string): Promise<void> {
  await Excel.run(async (ctx) => {
    ctx.workbook.names.getItem(name).getRange().select();
    await ctx.sync();
  });
}
