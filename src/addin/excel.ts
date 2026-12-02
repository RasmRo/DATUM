/**
 * DATUM in Excel: turn the selected cells into a chart for PowerPoint.
 *
 * Excel and PowerPoint add-ins cannot talk to each other directly, so the
 * hand-over goes through the clipboard. "Copy chart for PowerPoint" names the
 * range `DATUM_<id>` (named ranges grow with inserted rows, so the link
 * survives edits) and copies the chart together with its link. Pasting it
 * into DATUM in PowerPoint inserts the chart; later edits come across with
 * "Update from Excel" after the workbook is saved.
 */
import { layout } from '../charts/index.ts';
import { newId, normalizeSpec, SpecError } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, DeepPartial, Theme } from '../core/types.ts';
import { rangeName } from '../data/source.ts';
import { CLIPBOARD_TOKEN, type Table, tableToData } from '../data/table.ts';
import { toSvg } from '../render/svg.ts';
import { baseName } from './files.ts';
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
  const preview = h('div', { class: 'preview', 'aria-label': 'Chart preview' });
  const copy = button('Copy chart for PowerPoint', () => void copyChart(), 'primary dirty');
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
      copy.disabled = true;
      return;
    }
    try {
      preview.innerHTML = toSvg(layout(specFor(current), full));
      copy.disabled = false;
    } catch (e) {
      const issues = e instanceof SpecError ? e.issues : [(e as Error).message];
      preview.replaceChildren(h('ul', { class: 'issues' }, ...issues.map((i) => h('li', {}, i))));
      copy.disabled = true;
    }
  }

  async function copyChart(): Promise<void> {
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
      spec.data = { source: baseName(url), name, updated: new Date().toISOString() };
      await copyText(CLIPBOARD_TOKEN + JSON.stringify(spec));
      status('Copied. In PowerPoint, open DATUM, click "Paste from Excel" and press Ctrl+V.');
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
      const table = (range.values as unknown[][]).map((row) => row.map((v) => (v === '' ? null : (v as string | number))));
      return { table, address: range.address, name: same?.[0].name };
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
      h('p', { class: 'hint' }, 'Change the numbers, save the workbook (Ctrl+S), then click Update in DATUM in PowerPoint.'),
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
        h('li', {}, 'Copy, then paste it in DATUM in PowerPoint. It stays linked.'),
      ),
      h('div', { class: 'tiles compact' }, ...tiles),
      preview,
      linked,
      h('div', { class: 'footer' }, copy),
    ),
  );
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => void readSelection());
  await readSelection();
  await listLinked();
}

async function selectName(name: string): Promise<void> {
  await Excel.run(async (ctx) => {
    ctx.workbook.names.getItem(name).getRange().select();
    await ctx.sync();
  });
}
