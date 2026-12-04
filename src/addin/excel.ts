/**
 * DATUM in Excel: turn the selected cells into a chart for PowerPoint.
 *
 * A chart links to exactly the cells it was made from: they get a name,
 * `DATUM_<id>` (names grow with inserted rows, so the link survives edits),
 * and the link also records sheet and address. One sheet can hold the data
 * of any number of charts.
 *
 * - With DATUM Desktop: "Copy chart" puts the chart on the clipboard as
 *   PowerPoint shapes, so Ctrl+V in PowerPoint pastes it ("Send to
 *   PowerPoint" instead places it where the user clicks next). This pane
 *   sends the linked cells whenever they change, so charts in PowerPoint
 *   update as you type (think-cell style), and writes data PowerPoint puts
 *   into this workbook ("Edit in Excel", agents changing a chart's data).
 * - Without it: the chart is copied with its link and pasted into DATUM in
 *   PowerPoint; later edits arrive with "Update from Excel" after saving.
 *
 * Linked cells get a frame and are tinted by what they are to the chart:
 * title, categories, series names and values. Dragging the frame's corners
 * or edges changes the linked cells (it snaps to the cells), deleting it
 * unlinks them: the chart in PowerPoint keeps its last data.
 */
import { layout } from '../charts/index.ts';
import { newId, normalizeSpec, SpecError } from '../core/spec.ts';
import { DEFAULT_THEME, mergeTheme } from '../core/theme.ts';
import type { ChartSpec, ChartType, DeepPartial, Theme } from '../core/types.ts';
import { baseName } from '../data/links.ts';
import { columnName } from '../data/xlsx.ts';
import { rangeName } from '../data/source.ts';
import { type CellRole, cellRoles, CLIPBOARD_TOKEN, type Table, tableToData } from '../data/table.ts';
import type { Connection } from '../desktop/hub.ts';
import type { CellRequest } from '../desktop/protocol.ts';
import { toSvg } from '../render/svg.ts';
import { autoload, connectDesktop, type Desktop } from './desktop.ts';
import { PRESETS, type Preset } from './presets.ts';
import { onCommand, paneShown, showPane } from './ribbon.ts';
import { button, copyText, h } from './ui.ts';

/** The pane's status line: a message, whether it is an error, and a button to go with it. */
type Status = (text: string, error?: boolean, opts?: { action?: { label: string; run: () => void } }) => void;

/** Start of the comment on DATUM's names; the chart type follows. */
const COMMENT = 'DATUM chart: ';

/** Name of the frame around linked cells, before the cells' name. */
const FRAME = 'DATUM frame ';
/** Colour of the frames: DATUM's own blue, unlike any cell border. */
const FRAME_COLOR = '#2F6FEB';

/** Tints of linked cells by what they are to the chart. Conditional formats: the cells' own formatting stays. */
export const ROLE_TINTS: Record<Exclude<CellRole, null>, { fill: string; label: string }> = {
  title: { fill: '#FFEFC2', label: 'Chart title' },
  category: { fill: '#D6E4FD', label: 'Categories' },
  series: { fill: '#D5F0DF', label: 'Series names' },
  value: { fill: '#F0F4FE', label: 'Values' },
};

/** Workbook setting: the frames drawn and the links the user cut by deleting theirs. */
/** Workbook setting: false turns the role tints off. */
const TINTS = 'datum.tints';

/** True when running in Excel with the APIs this pane needs. */
export function excelReady(): boolean {
  return typeof Office !== 'undefined' && Office.context?.requirements?.isSetSupported('ExcelApi', '1.7') === true;
}

/**
 * Splits an Excel address into sheet and cells.
 *
 * Args:
 *   address: As Excel reports it, e.g. `Sheet1!B2:F6` or `'My data'!A1:C4`.
 *
 * Returns:
 *   Sheet name (unquoted) and A1 range.
 */
export function splitAddress(address: string): { sheet: string; range: string } {
  const at = address.lastIndexOf('!');
  const sheet = address.slice(0, Math.max(0, at)).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
  return { sheet, range: address.slice(at + 1).replace(/\$/g, '') };
}

/**
 * How a link's cells read in the pane: `Sheet1!B2:F6`, without quotes or `$`.
 *
 * Args:
 *   d: The link's sheet and range.
 *
 * Returns:
 *   The address, or an empty string when the link has neither.
 */
export function cellsLabel(d: { sheet?: string; range?: string }): string {
  if (!d.range) return d.sheet ?? '';
  return d.sheet ? `${d.sheet}!${d.range}` : d.range;
}

/** A rectangle of cells with one role, relative to its block's top-left cell. */
export interface RoleBlock {
  role: Exclude<CellRole, null>;
  row: number;
  col: number;
  rows: number;
  cols: number;
}

/**
 * Groups cell roles into as few rectangles as there are parts: runs of one
 * role in a row, merged with the same runs in the rows below.
 *
 * Args:
 *   roles: One role per cell (see `cellRoles`).
 *
 * Returns:
 *   The rectangles, top to bottom.
 */
export function roleBlocks(roles: CellRole[][]): RoleBlock[] {
  const out: RoleBlock[] = [];
  let open: RoleBlock[] = [];
  roles.forEach((row, r) => {
    const runs: RoleBlock[] = [];
    row.forEach((role, c) => {
      const last = runs[runs.length - 1];
      if (!role) return;
      if (last && last.role === role && last.col + last.cols === c) last.cols++;
      else runs.push({ role, row: r, col: c, rows: 1, cols: 1 });
    });
    const next: RoleBlock[] = [];
    for (const run of runs) {
      const above = open.find((b) => b.role === run.role && b.col === run.col && b.cols === run.cols && b.row + b.rows === r);
      if (above) {
        above.rows++;
        next.push(above);
      } else {
        out.push(run);
        next.push(run);
      }
    }
    open = next;
  });
  return out;
}

/**
 * The cells a frame covers once snapped to the cell grid: the first cell
 * is the one whose start is nearest the frame's start, the last the one
 * whose end is nearest the frame's end (at least two cells).
 *
 * Args:
 *   starts: Where each cell starts (left or top), in order.
 *   ends: Where each cell ends.
 *   from: Where the frame starts.
 *   to: Where the frame ends.
 *
 * Returns:
 *   Indexes of the first and last cell.
 */
export function snapSpan(starts: number[], ends: number[], from: number, to: number): [number, number] {
  const nearest = (edges: number[], v: number) => edges.reduce((best, e, i) => (Math.abs(e - v) < Math.abs(edges[best] - v) ? i : best), 0);
  const first = nearest(starts, from);
  let last = nearest(ends, to);
  if (last <= first) last = Math.min(first + 1, ends.length - 1);
  return [first, last];
}

interface Selection {
  table: Table;
  sheet: string;
  range: string;
  /** The DATUM name of linked cells the selection is in (the range is then all of them). */
  name?: string;
  /** The preset its chart was made with. */
  preset?: Preset;
}

/**
 * Builds the Excel pane and registers the Excel ribbon commands.
 *
 * Args:
 *   main: Container to render into.
 *   theme: Company or workbook theme for the preview.
 *   status: Status line.
 */
export async function excelPane(main: HTMLElement, theme: DeepPartial<Theme>, status: Status): Promise<void> {
  const full = mergeTheme(DEFAULT_THEME, theme);
  const presets = PRESETS.filter((p) => p.spec.type !== 'gantt');
  let preset = presets[0];
  let chosen = false;
  let current: Selection | null = null;
  /** An error about the selection is shown: it goes when the selection changes. */
  let selectError = false;
  const desktop = await connectDesktop('excel', Office.context.document.url ?? '');
  const where = h('p', { class: 'muted' });
  const preview = h('div', { class: 'preview', 'aria-label': 'Chart preview' });
  const copy = h('button', { class: 'primary dirty', type: 'button' }, desktop ? 'Copy chart' : 'Copy chart for PowerPoint') as HTMLButtonElement;
  copy.title = desktop ? 'Then press Ctrl+V in PowerPoint' : 'Then paste it in DATUM in PowerPoint';
  copy.addEventListener('click', () => void share('copy'));
  const send = button('Send to PowerPoint', () => void share('send'), 'ghost', 'Insert it where you click next in PowerPoint');
  send.hidden = !desktop;
  const linked = h('div', {});

  const tiles = presets.map((p) => {
    const b = h('button', { class: 'tile small', type: 'button', title: p.label });
    b.innerHTML = p.icon;
    b.append(h('span', {}, p.label));
    b.addEventListener('click', () => pick(p));
    return b;
  });
  const pick = (p: Preset) => {
    preset = p;
    chosen = true;
    tiles.forEach((t, i) => t.classList.toggle('on', presets[i] === p));
    draw();
  };
  tiles[0].classList.add('on');

  /** Linked cells shown last, so the pane opens once per click into them. */
  let lastShown = '';
  const specFor = (sel: Selection): ChartSpec => {
    // Linked cells: their empty rows and columns count, as in PowerPoint.
    const data = tableToData(sel.table, preset.spec.type, false, Boolean(sel.name));
    const base = structuredClone(preset.spec);
    return { ...base, ...data, id: sel.name?.slice('DATUM_'.length), decorations: undefined, title: data.title, subtitle: undefined, note: undefined };
  };

  const fail = (text: string) => {
    selectError = true;
    status(text, true);
  };

  function draw(): void {
    const again = Boolean(current?.name && desktop);
    send.textContent = again ? 'Update in PowerPoint' : 'Send to PowerPoint';
    where.textContent = current ? `${cellsLabel(current)}${current.name ? ' · linked' : ''}` : '';
    if (!current || current.table.length < 2 || current.table[0].length < 2) {
      preview.replaceChildren(h('p', { class: 'hint' }, 'Select at least two rows and two columns: categories in the first row, one series per row.'));
      send.disabled = copy.disabled = true;
      return;
    }
    try {
      preview.innerHTML = toSvg(layout(specFor(current), full));
      send.disabled = copy.disabled = false;
    } catch (e) {
      const issues = e instanceof SpecError ? e.issues : [(e as Error).message];
      preview.replaceChildren(h('ul', { class: 'issues' }, ...issues.map((i) => h('li', {}, i))));
      send.disabled = copy.disabled = true;
    }
  }

  /**
   * Names the selected cells and hands the chart to PowerPoint: copied for
   * Ctrl+V there, or sent to be placed where the user clicks next.
   */
  async function share(how: 'copy' | 'send'): Promise<void> {
    if (!current) return fail('Select the cells to chart first.');
    const url = Office.context.document.url ?? '';
    if (!url) return fail('Save the workbook first, so PowerPoint can find it later.');
    try {
      // Ids made here are valid in Excel names, so name and id map 1:1.
      const spec = normalizeSpec({ ...specFor(current), id: current.name ? current.name.slice('DATUM_'.length) : newId().replace('-', '_') });
      const name = rangeName(spec.id!);
      await Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange();
        const existing = ctx.workbook.names.getItemOrNullObject(name);
        await ctx.sync();
        if (existing.isNullObject) ctx.workbook.names.add(name, range, COMMENT + preset.key);
        else existing.comment = COMMENT + preset.key;
        await ctx.sync();
      });
      const first = !current.preset;
      current.name = name;
      current.preset = preset;
      spec.data = { source: url, name, sheet: current.sheet, range: current.range, updated: new Date().toISOString() };
      if (desktop) autoload();
      frames.adopt(name);
      void frames.sync();
      if (desktop && how === 'copy') {
        try {
          status('Copying…');
          await desktop.copy(spec, theme);
          status('Copied. Press Ctrl+V in PowerPoint: the chart follows these cells.');
          draw();
          return void (await listLinked());
        } catch (e) {
          status(`${(e as Error).message} Copied as data instead: in PowerPoint, click DATUM › Paste from Excel and press Ctrl+V.`, true);
        }
      } else if (desktop) {
        try {
          const { queued } = await desktop.send(spec);
          status(
            queued
              ? 'Open your presentation in PowerPoint: the chart waits there for you to click where it goes.'
              : !first
                ? 'Chart updated in PowerPoint. (A presentation without it asks where it goes.)'
                : 'Now click in PowerPoint where the chart should go: an empty placeholder, or a box you draw.',
          );
          draw();
          return void (await listLinked());
        } catch (e) {
          status(`${(e as Error).message} The chart was copied instead: paste it in DATUM in PowerPoint.`, true);
        }
      }
      await copyText(CLIPBOARD_TOKEN + JSON.stringify(spec));
      if (!desktop) status('Copied. In PowerPoint, click DATUM › Paste from Excel and press Ctrl+V.');
      draw();
      await listLinked();
    } catch (e) {
      status((e as Error).message, true);
    }
  }

  async function readSelection(): Promise<void> {
    current = await Excel.run(async (ctx) => {
      const selected = ctx.workbook.getSelectedRange();
      selected.load('address,rowCount,columnCount');
      const names = ctx.workbook.names;
      names.load('items/name,items/comment');
      await ctx.sync();
      const refs = names.items.filter((n) => n.name.startsWith('DATUM_')).map((n) => [n, n.getRangeOrNullObject()] as const);
      refs.forEach(([, r]) => r.load('address'));
      await ctx.sync();
      // A cell (or more) inside linked cells stands for all of them: their chart shows.
      const inside = refs.map(([n, r]) => ({ n, r, cut: r.isNullObject ? null : r.getIntersectionOrNullObject(selected) }));
      inside.forEach((x) => x.cut?.load('address'));
      await ctx.sync();
      const hit = inside.find((x) => x.cut && !x.cut.isNullObject && x.cut.address === selected.address);
      const range = hit ? hit.r : selected;
      if (!hit && selected.rowCount * selected.columnCount > 5000) return null;
      range.load('values,text,numberFormat,address');
      await ctx.sync();
      return { table: toTable(range.values as unknown[][], range.text, range.numberFormat), ...splitAddress(range.address), name: hit?.n.name, preset: hit ? presetOf(hit.n.comment) : undefined };
    }).catch(() => null);
    // Clicking into linked cells opens the pane, like clicking a chart in PowerPoint.
    if (current?.name && current.name !== lastShown && !paneShown()) void showPane();
    lastShown = current?.name ?? '';
    // Linked cells show the chart they make, unless the user picked a type.
    if (current?.preset && !chosen) {
      preset = current.preset;
      tiles.forEach((t, i) => t.classList.toggle('on', presets[i] === preset));
    }
    if (selectError && current) {
      selectError = false;
      status('');
    }
    draw();
  }

  const tintsBox = h('input', { type: 'checkbox' }) as HTMLInputElement;
  tintsBox.checked = tintsOn();
  tintsBox.addEventListener('change', () => {
    Office.context.document.settings.set(TINTS, tintsBox.checked);
    Office.context.document.settings.saveAsync(() => undefined);
    void frames.sync();
  });
  const key = h(
    'div',
    { class: 'role-key' },
    ...Object.values(ROLE_TINTS).map((t) => h('span', {}, h('i', { style: `background:${t.fill}` }), t.label)),
  );

  async function listLinked(): Promise<void> {
    const [items, uses] = await Promise.all([linkedRanges().catch(() => []), desktop ? desktop.connections().catch(() => []) : Promise.resolve([])]);
    if (!items.length && !uses.length) return linked.replaceChildren();
    const usesOf = (name: string) => uses.filter((u) => u.name?.toLowerCase() === name.toLowerCase());
    // Where each block of cells is used: presentation, slide and chart.
    const useRow = (u: Connection) =>
      h(
        'span',
        { class: 'muted use', title: u.deck },
        [`${u.open ? '● ' : ''}${baseName(u.deck)}`, u.chart ? `slide ${u.chart.slide}` : '', u.chart?.title ?? ''].filter(Boolean).join(' · '),
      );
    const rows = items.map((it) => {
      const row = h(
        'button',
        { class: 'linked-item pick', type: 'button', title: 'Select these cells' },
        h('span', {}, cellsLabel(it)),
        h('span', { class: 'muted' }, it.preset ? ` · ${it.preset.label}` : ''),
      );
      row.addEventListener('click', () => void selectName(it.name));
      const used = usesOf(it.name);
      return h(
        'div',
        { class: 'connection' },
        row,
        ...(used.length ? used.map(useRow) : desktop ? [h('span', { class: 'muted use' }, 'Not in a presentation DATUM has seen open')] : []),
      );
    });
    // Charts that use cells by address (no DATUM name), or a name that is gone.
    const others = uses.filter((u) => !u.name || !items.some((it) => it.name.toLowerCase() === u.name!.toLowerCase()));
    linked.replaceChildren(
      h('h3', {}, 'Linked to PowerPoint'),
      ...(desktop ? [h('p', { class: 'hint' }, 'Each block of cells, and the presentations, slides and charts it feeds (● open now).')] : []),
      ...rows,
      ...(others.length ? [h('h3', {}, 'Other links to this workbook'), ...others.map((u) => h('div', { class: 'connection' }, h('span', {}, u.range ? `${u.sheet ?? ''}!${u.range}` : (u.name ?? '')), useRow(u)))] : []),
      h('label', { class: 'check' }, tintsBox, 'Show what the cells are'),
      key,
      h(
        'p',
        { class: 'hint' },
        `${desktop ? 'Charts follow these cells as you type.' : 'Save the workbook, then click Update in DATUM in PowerPoint.'} ` +
          "Drag a frame's corners or edges to change its cells; delete the frame to unlink them.",
      ),
    );
  }

  /** Sends the linked cells to PowerPoint again (DATUM Desktop). */
  let resend = () => {};
  const frames = startFrames({
    desktop,
    unlinked: (_name, address, undo) => {
      status(`${cellsLabel(splitAddress(address))} unlinked: the chart in PowerPoint keeps its data.`, false, { action: { label: 'Undo', run: () => void undo() } });
      void listLinked();
    },
    relinked: (address) => {
      status(`${cellsLabel(splitAddress(address))} is linked again.`);
      void listLinked();
    },
    moved: (address) => {
      // Moving a name changes no cell: send the cells now.
      resend();
      status(`The chart now uses ${cellsLabel(splitAddress(address))}.`);
      void readSelection();
      void listLinked();
    },
  });

  main.replaceChildren(
    h(
      'section',
      {},
      h('h2', {}, 'Chart from cells'),
      where,
      h('div', { class: 'tiles compact' }, ...tiles),
      preview,
      linked,
      h('p', { class: 'hint' }, 'Categories in the first row, one series per row; a title in the row above.'),
      h('div', { class: 'footer' }, send, copy),
    ),
  );

  // Data links: the pane, at the list of connections.
  onCommand('showConnections', async () => {
    await showPane();
    await listLinked();
    linked.scrollIntoView({ block: 'start' });
  });
  // Ribbon and cell menu: copy the selection as a chart of that type.
  for (const p of presets) {
    onCommand(`send${p.key}`, async () => {
      await readSelection();
      pick(p);
      await share('copy');
    });
  }

  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
    chosen = false;
    void readSelection();
  });
  await readSelection();
  await listLinked();
  await frames.sync();
  frames.watch();
  if (desktop) resend = await sendCellsLive(desktop, listLinked, () => void frames.sync());
}

function presetOf(comment: string | undefined): Preset | undefined {
  const key = comment?.startsWith(COMMENT) ? comment.slice(COMMENT.length).trim() : '';
  return PRESETS.find((p) => p.key === key);
}

/** The chart type linked cells were named for (column charts when unknown). */
const typeOf = (comment: string | undefined): ChartType => presetOf(comment)?.spec.type ?? 'bar';

const tintsOn = () => Office.context.document.settings.get(TINTS) !== false;

/** The workbook's DATUM names with their cells and chart type. */
async function linkedRanges(): Promise<Array<{ name: string; sheet: string; range: string; preset?: Preset }>> {
  return Excel.run(async (ctx) => {
    const names = ctx.workbook.names;
    names.load('items/name,items/comment');
    await ctx.sync();
    const refs = names.items.filter((n) => n.name.startsWith('DATUM_')).map((n) => [n, n.getRangeOrNullObject()] as const);
    refs.forEach(([, r]) => r.load('address'));
    await ctx.sync();
    return refs.filter(([, r]) => !r.isNullObject).map(([n, r]) => ({ name: n.name, ...splitAddress(r.address), preset: presetOf(n.comment) }));
  });
}

/**
 * Sends the cells PowerPoint asks for, and again whenever the workbook
 * changes or recalculates, so linked charts update as you type. Also writes
 * the data PowerPoint puts into this workbook.
 *
 * Args:
 *   desktop: Connection to DATUM Desktop.
 *   listed: Refreshes the list of linked cells.
 *   changed: The workbook changed (frames follow).
 */
async function sendCellsLive(desktop: Desktop, listed: () => Promise<void>, changed: () => void): Promise<() => void> {
  let wanted: CellRequest[] = [];
  const sent = new Map<string, string>();
  let timer = 0;
  const send = async () => {
    changed();
    if (!wanted.length) return;
    const tables = await readCells(wanted).catch(() => []);
    const fresh = tables.filter((t) => sent.get(t.key) !== JSON.stringify([t.table, t.address]));
    fresh.forEach((t) => sent.set(t.key, JSON.stringify([t.table, t.address])));
    if (fresh.length) await desktop.push(fresh).catch(() => undefined);
  };
  const soon = () => {
    clearTimeout(timer);
    timer = window.setTimeout(() => void send(), 250);
  };
  desktop.on((e) => {
    if (e.type === 'interest') {
      wanted = e.cells;
      sent.clear();
      soon();
    } else if (e.type === 'place') {
      void placeBlock(e.name, e.table, e.title)
        .then(() => {
          autoload();
          soon();
          return listed();
        })
        .catch(() => undefined);
    } else if (e.type === 'write') {
      void writeBlock(e.name, e.table)
        .then(soon)
        .catch(() => undefined);
    }
  });
  const supports = (v: string) => Office.context.requirements.isSetSupported('ExcelApi', v);
  await Excel.run(async (ctx) => {
    if (supports('1.9')) ctx.workbook.worksheets.onChanged.add(async () => soon());
    if (supports('1.8')) ctx.workbook.worksheets.onCalculated.add(async () => soon());
    await ctx.sync();
  });
  // Workbooks with links load DATUM when opened, so links stay live with the pane closed.
  if (await hasLinks()) autoload();
  return soon;
}

/**
 * Writes a chart's data below the cells in use on the first sheet (a blank
 * row and its title above it) and names it, unless the name exists already.
 *
 * Args:
 *   name: The name, e.g. `DATUM_c_1a2b`.
 *   table: The data.
 *   title: Chart title for the row above the data.
 */
async function placeBlock(name: string, table: Table, title?: string): Promise<void> {
  await Excel.run(async (ctx) => {
    const existing = ctx.workbook.names.getItemOrNullObject(name);
    const sheet = ctx.workbook.worksheets.getFirst();
    const used = sheet.getUsedRangeOrNullObject(true);
    used.load('rowIndex,rowCount');
    await ctx.sync();
    if (!existing.isNullObject) {
      existing.getRange().select();
      return void (await ctx.sync());
    }
    const top = used.isNullObject ? 0 : used.rowIndex + used.rowCount + 1;
    const cols = Math.max(1, ...table.map((r) => r.length));
    sheet.getRangeByIndexes(top, 0, 1, 1).values = [[title || 'Chart']];
    sheet.getRangeByIndexes(top, 0, 1, 1).format.font.bold = true;
    const cells = sheet.getRangeByIndexes(top + 1, 0, table.length, cols);
    cells.values = table.map((r) => Array.from({ length: cols }, (_, i) => r[i] ?? ''));
    ctx.workbook.names.add(name, cells, `${COMMENT}from PowerPoint`);
    cells.select();
    await ctx.sync();
  });
}

/**
 * Puts new values into linked cells (an agent changed the chart's data).
 * Title rows above the data stay. When the data keeps its size, only the
 * cells whose value changed are written, so formulas elsewhere stay; else
 * the block is rewritten and the name resized to it.
 *
 * Args:
 *   name: The cells' name.
 *   table: The new data, categories in the first row.
 */
async function writeBlock(name: string, table: Table): Promise<void> {
  await Excel.run(async (ctx) => {
    const item = ctx.workbook.names.getItemOrNullObject(name);
    item.load('comment');
    await ctx.sync();
    if (item.isNullObject) return;
    const range = item.getRange();
    range.load('values,rowIndex,columnIndex,rowCount,columnCount');
    await ctx.sync();
    const old = toTable(range.values as unknown[][]);
    const roles = cellRoles(old, typeOf(item.comment));
    const head = Math.max(0, roles.findIndex((r) => r.some((x) => x && x !== 'title')));
    const body = old.slice(head);
    const cols = Math.max(1, ...table.map((r) => r.length));
    const same = (a: unknown, b: unknown) => (a ?? '') === (b ?? '') || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-12);
    if (body.length === table.length && range.columnCount === cols) {
      table.forEach((row, i) =>
        row.forEach((v, c) => {
          // The corner cell often holds a unit: an empty one doesn't overwrite it.
          if ((i === 0 && c === 0 && (v ?? '') === '') || same(body[i][c], v)) return;
          range.getCell(head + i, c).values = [[v ?? '']];
        }),
      );
      return void (await ctx.sync());
    }
    const sheet = range.worksheet;
    if (range.rowCount > head) range.getCell(head, 0).getResizedRange(range.rowCount - head - 1, range.columnCount - 1).clear(Excel.ClearApplyTo.contents);
    sheet.getRangeByIndexes(range.rowIndex + head, range.columnIndex, table.length, cols).values = table.map((r) =>
      Array.from({ length: cols }, (_, i) => r[i] ?? ''),
    );
    const comment = item.comment;
    item.delete();
    await ctx.sync();
    ctx.workbook.names.add(name, sheet.getRangeByIndexes(range.rowIndex, range.columnIndex, head + table.length, cols), comment);
    await ctx.sync();
  });
}

/** Reads requested cells: named ranges, or sheet and range (used range for old links without one). */
async function readCells(cells: CellRequest[]): Promise<Array<{ key: string; table: Table; address: string }>> {
  return Excel.run(async (ctx) => {
    const book = ctx.workbook;
    const refs = cells.map((c) => ({
      c,
      name: c.name ? book.names.getItemOrNullObject(c.name) : null,
      sheet: c.sheet ? book.worksheets.getItemOrNullObject(c.sheet) : book.worksheets.getFirst(),
    }));
    await ctx.sync();
    const ranges = refs.map((r) => {
      if (r.name && !r.name.isNullObject) return r.name.getRangeOrNullObject();
      // A deleted name falls back to the cells it pointed at.
      if (r.sheet.isNullObject || (r.c.name && !r.c.range)) return null;
      return r.c.range ? r.sheet.getRange(r.c.range) : r.sheet.getUsedRangeOrNullObject(true);
    });
    ranges.forEach((r) => r?.load('values,text,numberFormat,address'));
    await ctx.sync();
    return ranges.flatMap((r, i) => (r && !r.isNullObject ? [{ key: refs[i].c.key, table: toTable(r.values, r.text, r.numberFormat), address: cellsLabel(splitAddress(r.address)) }] : []));
  });
}

/** Excel cell values as a datasheet table: empty cells become null. */
/**
 * The cells as DATUM reads them. Dates come as Excel's serial numbers; with
 * the cells' text and formats given, they are taken as shown (`Jan 25`,
 * `31.01.2025`), so categories read like the sheet.
 */
function toTable(values: unknown[][], texts?: string[][], formats?: unknown[][]): Table {
  return values.map((row, r) =>
    row.map((v, c) => {
      if (v === '' || v === null) return null;
      if (typeof v !== 'number') return String(v);
      return texts?.[r]?.[c] && isDateFormat(formats?.[r]?.[c]) ? texts[r][c].trim() : v;
    }),
  );
}

/** Whether a number format shows a date or time (`dd.mm.yyyy`, `mmm yy`, `[$-407]mmmm`). */
function isDateFormat(f: unknown): boolean {
  if (typeof f !== 'string' || /^general$/i.test(f)) return false;
  // Quoted text, [colours and locales] and \escaped characters aren't codes.
  return /[dmyhs]/i.test(f.replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''));
}

/**
 * What the pane remembers about frames while the workbook is open. Not
 * saved in the workbook: saving add-in settings empties Excel's Undo list.
 */
interface FrameMemory {
  /** Frames drawn, by name: the cells' address and the tints drawn there. */
  drawn: Record<string, { address: string; tints: string }>;
  /**
   * Links whose frame the user deleted, by name: how to bring them back, when
   * (`at`), and whether the name and tints are cleared yet (`cleared`).
   */
  unlinked: Record<string, { address: string; comment: string; at: number; cleared?: boolean }>;
}

/**
 * How long a deleted frame's name and tints stay, so Excel's Undo (Ctrl+Z)
 * brings the frame back in one step; then they are cleared.
 */
const CLEAR_AFTER = 20_000;

/** What the frames tell the pane. */
interface FrameEvents {
  desktop: Desktop | null;
  /** The user deleted a frame: its cells no longer feed the chart. `undo` brings the link back. */
  unlinked(name: string, address: string, undo: () => Promise<void>): void;
  /** A deleted frame is back (Ctrl+Z): so is its link. */
  relinked(address: string): void;
  /** The user dragged a frame onto other cells: the chart uses those now. */
  moved(address: string): void;
}

/**
 * Keeps a frame around each block of linked cells, its cells tinted by
 * role, and reads what the user does with the frames: resized or moved, the
 * link follows to the cells under it (the frame snaps to them); deleted,
 * the cells are unlinked; back after Ctrl+Z, linked again.
 *
 * Args:
 *   events: Where to report what the user did.
 *
 * Returns:
 *   `sync` to bring frames, tints and links in line now, `watch` to keep
 *   doing it while the pane is open.
 */
function startFrames(events: FrameEvents): { sync(): Promise<void>; watch(): void; adopt(name: string): void } {
  const supported = () => Office.context.requirements.isSetSupported('ExcelApi', '1.9');
  /** Frames Excel refused to draw this session (protected sheet, ...): not tried again. */
  const refused = new Set<string>();
  let chain = Promise.resolve();
  let queued = false;
  const later = (fn: () => Promise<void>) =>
    (chain = chain.then(fn).catch((e: OfficeExtension.Error) => {
      // Tried again on the next look; kept for troubleshooting (DevTools).
      const at = e?.debugInfo ? ` at ${e.debugInfo.errorLocation ?? ''}: ${e.debugInfo.statement ?? ''}` : '';
      console.warn('DATUM frames:', `${e?.message ?? e}${at}`);
    }));

  const mem: FrameMemory = { drawn: {}, unlinked: {} };
  /** Frames snapped to the cells under them, by name: the cells before, where the user dropped the frame, when. */
  const snapped = new Map<string, { from: string; box: Box; at: number }>();

  /** Puts a link back whose frame was deleted, from the pane's Undo. */
  const undo = (name: string) =>
    later(async () => {
      const gone = mem.unlinked[name];
      if (!gone) return;
      if (gone.cleared) {
        await Excel.run(async (ctx) => {
          const { sheet, range } = splitAddress(gone.address);
          ctx.workbook.names.add(name, ctx.workbook.worksheets.getItem(sheet).getRange(range), gone.comment);
          await ctx.sync();
        });
      }
      // The frame is drawn again with the name (not in `drawn`).
      delete mem.unlinked[name];
      delete mem.drawn[name];
      await events.desktop?.unlink(name, true).catch(() => undefined);
      events.relinked(gone.address);
      await run();
    });

  /** Frames selected now (by shape id): the user may be dragging one, so look often. */
  const active = new Set<string>();
  /** Frames whose selection DATUM listens to, by shape id. */
  const heard = new Set<string>();
  /** Look often until then (right after a change). */
  let busyUntil = 0;
  /** When a pass last failed: the next one waits a while instead of failing every look. */
  let failedAt = 0;

  /** Whether something is about to happen by itself (a deleted frame's name to clear, a snap Ctrl+Z may take back). */
  const pending = () => Object.values(mem.unlinked).some((u) => !u.cleared) || [...snapped.values()].some((x) => Date.now() - x.at < 5000);

  /**
   * Listens for frames being selected (Excel reports no event when a shape
   * moves or goes, but one when it is selected), so the pane looks often
   * only while the user works on a frame.
   */
  const listen = (frames: Array<{ shape: Excel.Shape }>) => {
    for (const { shape } of frames) {
      const id = shape.id;
      if (heard.has(id)) continue;
      heard.add(id);
      shape.onActivated.add(async () => {
        active.add(id);
        kick();
      });
      shape.onDeactivated.add(async () => {
        active.delete(id);
        busyUntil = Date.now() + 3000;
        kick();
      });
    }
  };

  /**
   * Looks whether the frames, names and tints need any change, without
   * changing anything: a look that only reads leaves Excel's Undo and Redo
   * buttons alone (a pass that may write opens an undo group).
   */
  async function needed(tints: boolean): Promise<boolean> {
    return Excel.run(async (ctx) => {
      const book = ctx.workbook;
      book.worksheets.load('items/name');
      book.names.load('items/name,items/comment');
      await ctx.sync();
      for (const s of book.worksheets.items) s.shapes.load('items/id,items/name,items/left,items/top,items/width,items/height');
      const links = book.names.items.filter((n) => n.name.startsWith('DATUM_')).map((item) => ({ item, range: item.getRangeOrNullObject() }));
      links.forEach((l) => l.range.load('address,left,top,width,height,values,rowIndex,columnIndex'));
      await ctx.sync();
      const shapes = new Map<string, { shape: Excel.Shape; sheet: string }>();
      for (const s of book.worksheets.items) {
        for (const shape of s.shapes.items) if (shape.name.startsWith(FRAME)) shapes.set(shape.name.slice(FRAME.length), { shape, sheet: s.name });
      }
      // A deleted frame may never report that it lost the selection.
      const ids = new Set([...shapes.values()].map((f) => f.shape.id));
      for (const id of active) if (id !== '*' && !ids.has(id)) active.delete(id);
      try {
        listen([...shapes.values()]);
        await ctx.sync();
      } catch {
        // No shape events here: the pane looks often instead.
        heard.clear();
        active.add('*');
      }
      let work = false;
      const unknown: Array<{ name: string; range: Excel.Range; comment?: string }> = [];
      for (const { item, range } of links) {
        const name = item.name;
        const frame = shapes.get(name);
        shapes.delete(name);
        if (range.isNullObject) {
          work ||= Boolean(frame || mem.drawn[name]);
          continue;
        }
        if (!frame) {
          const gone = mem.unlinked[name];
          if (mem.drawn[name]) work = true;
          else if (gone) work ||= Boolean(gone.cleared) || Date.now() - gone.at > CLEAR_AFTER;
          else work ||= !refused.has(name);
          continue;
        }
        if (mem.unlinked[name] || frame.sheet !== splitAddress(range.address).sheet) {
          work = true;
          continue;
        }
        if (!fits(frame.shape, range)) {
          const box = { left: frame.shape.left, top: frame.shape.top, width: frame.shape.width, height: frame.shape.height };
          const last = snapped.get(name);
          // Waiting for a second Ctrl+Z (see `run`): nothing to do yet.
          work ||= !(last && last.from === range.address && near(box, last.box) && Date.now() - last.at < 5000);
          continue;
        }
        // Drawn before the pane (re)started: the tints there may be the right ones already.
        if (!mem.drawn[name]) unknown.push({ name, range, comment: item.comment });
        else work ||= !tinted(range, item.comment, mem, name, tints);
      }
      if (!work && unknown.length) work = !(await adoptTints(ctx, unknown, mem, tints));
      // Frames whose name went.
      return work || shapes.size > 0;
    });
  }

  async function run(): Promise<void> {
    const tints = tintsOn();
    if (Date.now() - failedAt < 5000 || !(await needed(tints))) return;
    busyUntil = Date.now() + 3000;
    try {
      await pass(tints);
    } catch (e) {
      failedAt = Date.now();
      throw e;
    }
  }

  async function pass(tints: boolean): Promise<void> {
    const cut: Array<[string, string, string]> = [];
    const back: Array<[string, string]> = [];
    let moved = '';
    // One undo step for all DATUM changes in a pass (a snapped frame, its tints).
    await Excel.run({ mergeUndoGroup: true }, async (ctx) => {
      const book = ctx.workbook;
      book.worksheets.load('items/name');
      book.names.load('items/name,items/comment');
      await ctx.sync();
      for (const s of book.worksheets.items) s.shapes.load('items/name,items/left,items/top,items/width,items/height');
      const links = book.names.items.filter((n) => n.name.startsWith('DATUM_')).map((item) => ({ item, range: item.getRangeOrNullObject() }));
      links.forEach((l) => l.range.load('address,left,top,width,height,values,rowIndex,columnIndex,rowCount,columnCount'));
      await ctx.sync();
      const shapes = new Map<string, { shape: Excel.Shape; sheet: string }>();
      for (const s of book.worksheets.items) {
        for (const shape of s.shapes.items) if (shape.name.startsWith(FRAME)) shapes.set(shape.name.slice(FRAME.length), { shape, sheet: s.name });
      }
      const draw: Array<{ name: string; range: Excel.Range; comment?: string }> = [];
      for (const { item, range } of links) {
        const name = item.name;
        const frame = shapes.get(name);
        shapes.delete(name);
        if (range.isNullObject) {
          // The cells are gone (deleted rows or sheet): so is the frame.
          frame?.shape.delete();
          delete mem.drawn[name];
          continue;
        }
        if (!frame) {
          const gone = mem.unlinked[name];
          if (mem.drawn[name]) {
            // The user deleted the frame: the chart lets go of the cells at once.
            // Excel is left alone for a while, so Ctrl+Z brings the frame back in one step.
            cut.push([name, range.address, item.comment ?? '']);
          } else if (gone) {
            // Waiting for Ctrl+Z; or Ctrl+Z took back the clearing (name and tints are back): wait again.
            if (gone.cleared) Object.assign(gone, { cleared: false, at: Date.now() });
            else if (Date.now() - gone.at > CLEAR_AFTER) {
              await clearTints(ctx, name, range);
              item.delete();
              gone.cleared = true;
            }
          } else if (!refused.has(name)) draw.push({ name, range, comment: item.comment });
          continue;
        }
        if (mem.unlinked[name]) {
          // The deleted frame is back (Ctrl+Z): so is the link (once this pass went through).
          back.push([name, range.address]);
        }
        let cells = range;
        if (frame.sheet !== splitAddress(range.address).sheet) {
          // Cut and pasted to another sheet: drawn again there.
          frame.shape.delete();
          draw.push({ name, range, comment: item.comment });
          continue;
        }
        if (!fits(frame.shape, range)) {
          const box = { left: frame.shape.left, top: frame.shape.top, width: frame.shape.width, height: frame.shape.height };
          const last = snapped.get(name);
          // Ctrl+Z took a snap back (the name is where it was, the frame where the user
          // dropped it): the next Ctrl+Z puts the frame back too. Wait for it a moment.
          if (last && last.from === range.address && near(box, last.box) && Date.now() - last.at < 5000) continue;
          snapped.delete(name);
          const under = await cellsUnder(ctx, range, frame.shape);
          if (under.address !== range.address && !(last && last.from === range.address)) {
            // Resized or moved by the user: the link follows to the cells under the frame.
            await clearTints(ctx, name, range);
            item.delete();
            await ctx.sync();
            book.names.add(name, under, item.comment);
            snapped.set(name, { from: range.address, box, at: Date.now() });
            cells = under;
            moved = under.address;
            if (mem.drawn[name]) mem.drawn[name].tints = '';
          }
          Object.assign(frame.shape, { left: cells.left, top: cells.top, width: cells.width, height: cells.height });
        }
        await tint(ctx, name, cells, item.comment, mem, tints);
      }
      for (const [name, frame] of shapes) {
        const gone = mem.unlinked[name];
        if (gone) {
          // The deleted frame is back after its name was cleared: so is the link.
          const { sheet, range } = splitAddress(gone.address);
          const cells = book.worksheets.getItem(sheet).getRange(range);
          book.names.add(name, cells, gone.comment);
          delete mem.unlinked[name];
          mem.drawn[name] = { address: gone.address, tints: '' };
          back.push([name, gone.address]);
        } else {
          // Its name was deleted some other way: the frame and tints go too.
          frame.shape.delete();
          const was = mem.drawn[name];
          if (was) {
            const { sheet, range } = splitAddress(was.address);
            const ws = book.worksheets.getItemOrNullObject(sheet);
            await ctx.sync();
            if (!ws.isNullObject) await clearTints(ctx, name, ws.getRange(range));
            delete mem.drawn[name];
          }
        }
      }
      await ctx.sync();
      if (draw.length) await drawFrames(ctx, draw, mem, tints, refused);
    });
    // What this pass found, remembered once it went through (a failed pass is tried again).
    for (const [name] of back) {
      delete mem.unlinked[name];
      mem.drawn[name] ??= { address: '', tints: '' };
    }
    for (const [name, address, comment] of cut) {
      mem.unlinked[name] = { address, comment, at: Date.now() };
      delete mem.drawn[name];
    }
    for (const [name, address] of cut) {
      await events.desktop?.unlink(name).catch(() => undefined);
      events.unlinked(name, address, () => undo(name));
    }
    for (const [name, address] of back) {
      await events.desktop?.unlink(name, true).catch(() => undefined);
      events.relinked(address);
    }
    if (moved) events.moved(moved);
  }

  const sync = () => {
    if (!supported() || queued) return chain;
    queued = true;
    return later(async () => {
      queued = false;
      await run();
    });
  };
  let timer = 0;
  let watching = false;
  /**
   * Excel reports no event when a frame is resized, moved or deleted: look
   * often while a frame is selected or something is about to happen, and
   * now and then otherwise (a name added elsewhere, Ctrl+Z long after).
   */
  const tick = () => {
    clearTimeout(timer);
    void sync();
    const often = active.size > 0 || Date.now() < busyUntil || pending();
    timer = window.setTimeout(tick, often ? 400 : 3000);
  };
  const kick = () => {
    if (watching) tick();
    else void sync();
  };
  return {
    sync,
    // Named again by the user (sent to PowerPoint): a frame of its own, whatever happened before.
    adopt: (name) => {
      delete mem.unlinked[name];
      delete mem.drawn[name];
      snapped.delete(name);
    },
    watch: () => {
      watching = true;
      tick();
    },
  };
}

/** A shape's position and size, in points. */
interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** Whether two boxes are the same (within what Excel rounds shape positions to). */
function near(a: Box, b: Box): boolean {
  const close = (x: number, y: number) => Math.abs(x - y) < 1.5;
  return close(a.left, b.left) && close(a.top, b.top) && close(a.width, b.width) && close(a.height, b.height);
}

/** Whether a frame sits on its cells (within what Excel rounds shape positions to). */
function fits(shape: Excel.Shape, r: Excel.Range): boolean {
  const close = (a: number, b: number) => Math.abs(a - b) < 1.5;
  return close(shape.left, r.left) && close(shape.top, r.top) && close(shape.width, r.width) && close(shape.height, r.height);
}

/**
 * The cells under a frame the user dragged, snapped to the cell grid.
 *
 * Args:
 *   ctx: The request context.
 *   range: The cells the frame was on.
 *   shape: The frame.
 *
 * Returns:
 *   The cells, loaded like `range`.
 */
async function cellsUnder(ctx: Excel.RequestContext, range: Excel.Range, shape: Excel.Shape): Promise<Excel.Range> {
  const sheet = range.worksheet;
  const c0 = Math.max(0, range.columnIndex - 40);
  const r0 = Math.max(0, range.rowIndex - 80);
  const nc = Math.min(16384 - c0, range.columnCount + 80);
  const nr = Math.min(1048576 - r0, range.rowCount + 160);
  const cols = Array.from({ length: nc }, (_, i) => sheet.getCell(range.rowIndex, c0 + i));
  const rows = Array.from({ length: nr }, (_, i) => sheet.getCell(r0 + i, range.columnIndex));
  cols.forEach((c) => c.load('left,width'));
  rows.forEach((r) => r.load('top,height'));
  await ctx.sync();
  const [a, b] = snapSpan(
    cols.map((c) => c.left),
    cols.map((c) => c.left + c.width),
    shape.left,
    shape.left + shape.width,
  );
  const [p, q] = snapSpan(
    rows.map((r) => r.top),
    rows.map((r) => r.top + r.height),
    shape.top,
    shape.top + shape.height,
  );
  const under = sheet.getRangeByIndexes(r0 + p, c0 + a, q - p + 1, b - a + 1);
  under.load('address,left,top,width,height,values,rowIndex,columnIndex,rowCount,columnCount');
  await ctx.sync();
  return under;
}

/** Tints linked cells by role, when what they hold (or where they are) changed since last time. */
async function tint(ctx: Excel.RequestContext, name: string, range: Excel.Range, comment: string | undefined, mem: FrameMemory, on: boolean): Promise<void> {
  const blocks = tintBlocks(range, comment, on);
  const sig = JSON.stringify(blocks);
  const was = mem.drawn[name];
  if (was && was.tints === sig && was.address === range.address) return;
  if (was && was.address !== range.address) {
    const { sheet, range: cells } = splitAddress(was.address);
    const ws = ctx.workbook.worksheets.getItemOrNullObject(sheet);
    await ctx.sync();
    if (!ws.isNullObject) await clearTints(ctx, name, ws.getRange(cells));
  }
  await clearTints(ctx, name, range);
  for (const b of blocks) {
    const cells = range.getCell(b.row, b.col).getResizedRange(b.rows - 1, b.cols - 1);
    const cf = cells.conditionalFormats.add(Excel.ConditionalFormatType.custom);
    // Always true; the name in it tells DATUM's formats apart from the user's.
    cf.custom.rule.formula = `=ISTEXT("${name}")`;
    cf.custom.format.fill.color = ROLE_TINTS[b.role].fill;
  }
  await ctx.sync();
  mem.drawn[name] = { address: range.address, tints: sig };
}

/** The tints linked cells get (none when tints are off). */
function tintBlocks(range: Excel.Range, comment: string | undefined, on: boolean): ReturnType<typeof roleBlocks> {
  // The whole frame counts: empty rows and columns at its end are room for more data (tinted too).
  return on ? roleBlocks(cellRoles(toTable(range.values as unknown[][]), typeOf(comment), false, true)) : [];
}

/**
 * The tints a block of linked cells needs, as `cells|colour` (`B9:D9|#D6E4FD`), sorted.
 *
 * Args:
 *   blocks: From `roleBlocks`.
 *   row0: The block's first row (0-based).
 *   col0: Its first column (0-based).
 */
export function tintKeys(blocks: ReturnType<typeof roleBlocks>, row0: number, col0: number): string[] {
  return blocks
    .map((b) => {
      const first = `${columnName(col0 + b.col + 1)}${row0 + b.row + 1}`;
      const last = `${columnName(col0 + b.col + b.cols)}${row0 + b.row + b.rows}`;
      return `${first === last ? first : `${first}:${last}`}|${ROLE_TINTS[b.role].fill.toUpperCase()}`;
    })
    .sort();
}

/**
 * Takes the tints found on linked cells as DATUM's own when they are the
 * ones the cells need (drawn before the pane started), so opening a
 * workbook leaves it unchanged: no redrawing, no undo step.
 *
 * Returns:
 *   Whether all of them were.
 */
async function adoptTints(ctx: Excel.RequestContext, blocks: Array<{ name: string; range: Excel.Range; comment?: string }>, mem: FrameMemory, on: boolean): Promise<boolean> {
  const lists = blocks.map((b) => b.range.conditionalFormats.load('items/type'));
  await ctx.sync();
  const found = lists.map((list) =>
    list.items
      .filter((f) => f.type === Excel.ConditionalFormatType.custom)
      .map((f) => ({ rule: f.custom.rule.load('formula'), fill: f.custom.format.fill.load('color'), cells: f.getRange().load('address') })),
  );
  await ctx.sync();
  let all = true;
  blocks.forEach(({ name, range, comment }, i) => {
    const want = tintKeys(tintBlocks(range, comment, on), range.rowIndex, range.columnIndex);
    const have = found[i]
      .filter((f) => f.rule.formula.includes(`"${name}"`))
      .map((f) => `${f.cells.address.split('!').pop()!.replace(/\$/g, '')}|${(f.fill.color ?? '').toUpperCase()}`)
      .sort();
    if (JSON.stringify(want) === JSON.stringify(have)) mem.drawn[name] = { address: range.address, tints: JSON.stringify(tintBlocks(range, comment, on)) };
    else all = false;
  });
  return all;
}

/** Whether the tints drawn on linked cells are the ones they need now. */
function tinted(range: Excel.Range, comment: string | undefined, mem: FrameMemory, name: string, on: boolean): boolean {
  const was = mem.drawn[name];
  return Boolean(was && was.address === range.address && was.tints === JSON.stringify(tintBlocks(range, comment, on)));
}

/** Removes DATUM's tints for `name` from the cells. */
async function clearTints(ctx: Excel.RequestContext, name: string, range: Excel.Range): Promise<void> {
  const formats = range.conditionalFormats;
  formats.load('items/type');
  await ctx.sync();
  const custom = formats.items.filter((f) => f.type === Excel.ConditionalFormatType.custom);
  const rules = custom.map((f) => f.custom.rule);
  rules.forEach((r) => r.load('formula'));
  await ctx.sync();
  // A conditional format is found by its place in the list, which closes up
  // behind each one deleted: delete from the end, so the places of the
  // others still hold (from the front, a later one would miss, or hit the
  // user's own format). Done at once, before another list is read.
  const mine = custom.filter((_, i) => rules[i].formula.includes(`"${name}"`));
  if (!mine.length) return;
  for (const f of mine.reverse()) f.delete();
  await ctx.sync();
}

/** Draws frames around linked cells that have none yet, and tints them. */
async function drawFrames(
  ctx: Excel.RequestContext,
  todo: Array<{ name: string; range: Excel.Range; comment?: string }>,
  mem: FrameMemory,
  tints: boolean,
  refused: Set<string>,
): Promise<void> {
  // Excel selects a shape it adds: give the user their cells back afterwards.
  let selected: Excel.Range | null = ctx.workbook.getSelectedRange();
  selected.load('address');
  // Fails when a shape or chart is selected: then there are no cells to give back.
  await ctx.sync().catch(() => (selected = null));
  for (const { name, range, comment } of todo) {
    const shape = range.worksheet.shapes.addGeometricShape(Excel.GeometricShapeType.rectangle);
    try {
      Object.assign(shape, { left: range.left, top: range.top, width: range.width, height: range.height });
      shape.fill.clear();
      shape.lineFormat.color = FRAME_COLOR;
      // Excel takes whole points only here.
      shape.lineFormat.weight = 2;
      shape.placement = Excel.Placement.twoCell;
      shape.altTextTitle = 'Linked to PowerPoint';
      shape.altTextDescription = "These cells feed a DATUM chart in PowerPoint. Drag the frame's corners to change the cells; delete it to unlink them.";
      // Named last: a frame that failed halfway is not taken for a finished one.
      shape.name = FRAME + name;
      await ctx.sync();
      mem.drawn[name] = { address: range.address, tints: '' };
      await tint(ctx, name, range, comment, mem, tints);
    } catch {
      refused.add(name);
      shape.delete();
      await ctx.sync().catch(() => undefined);
    }
  }
  if (selected) {
    (selected as Excel.Range).select();
    await ctx.sync();
  }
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
