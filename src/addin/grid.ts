/**
 * Datasheet editor: an editable grid of categories x series (or Gantt tasks).
 * Pasting a range copied from Excel replaces the data in one go.
 */
import type { ChartSpec } from '../core/types.ts';
import { readTable } from '../data/source.ts';
import { parseDelimited, parseNumber, tableToData } from '../data/table.ts';
import { readXlsx } from '../data/xlsx.ts';

type Change = (spec: ChartSpec) => void;

/** Creates an element with attributes and children. */
export function h(tag: string, attrs: Record<string, string> = {}, ...kids: Array<Node | string>): HTMLElement {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  el.append(...kids);
  return el;
}

function input(value: string, onInput: (v: string) => void, attrs: Record<string, string> = {}): HTMLElement {
  const el = h('input', { value, spellcheck: 'false', ...attrs }) as HTMLInputElement;
  el.addEventListener('input', () => onInput(el.value));
  return el;
}

/**
 * Renders the datasheet for a spec.
 *
 * Args:
 *   root: Container element; its content is replaced.
 *   spec: Current chart spec (not mutated).
 *   onChange: Receives an updated copy on every edit.
 */
export function renderGrid(root: HTMLElement, spec: ChartSpec, onChange: Change): void {
  const s = structuredClone(spec);
  const commit = (rerender = false) => {
    onChange(structuredClone(s));
    if (rerender) renderGrid(root, s, onChange);
  };
  const table = s.type === 'gantt' ? ganttTable(s, commit) : seriesTable(s, commit);

  table.addEventListener('paste', (e) => {
    const text = e.clipboardData?.getData('text/plain') ?? '';
    if (!/[\t\n]/.test(text.trim())) return; // single value: normal paste into the cell
    e.preventDefault();
    Object.assign(s, tableToData(parseDelimited(text, '\t'), s.type));
    commit(true);
  });

  const isGantt = s.type === 'gantt';
  const btn = (label: string, title: string, fn: () => void) => {
    const b = h('button', { class: 'ghost', title, type: 'button' }, label);
    b.addEventListener('click', () => {
      fn();
      commit(true);
    });
    return b;
  };
  const cats = () => s.categories ?? [];
  const tools = isGantt
    ? [
        btn('+ Task', 'Add a task', () => s.tasks!.push({ name: 'New task', start: s.tasks!.at(-1)?.start ?? today() })),
        btn('− Task', 'Remove the last task', () => {
          if (s.tasks!.length > 1) s.tasks!.pop();
        }),
      ]
    : [
        btn('+ Series', 'Add a series (row)', () => s.series!.push({ name: `Series ${s.series!.length + 1}`, values: cats().map(() => 0) })),
        btn('− Series', 'Remove the last series', () => {
          if (s.series!.length > 1) s.series!.pop();
        }),
        btn('+ Category', 'Add a category (column)', () => {
          s.categories = [...cats(), `Cat ${cats().length + 1}`];
          s.series!.forEach((r) => r.values.push(0));
        }),
        btn('− Category', 'Remove the last category', () => {
          if (cats().length < 2) return;
          s.categories = cats().slice(0, -1);
          s.series!.forEach((r) => r.values.pop());
          s.decorations = s.decorations?.filter((d) => d.type === 'valueLine' || (d.from < cats().length && d.to < cats().length));
        }),
      ];

  const importer = h('div', { class: 'importer' });
  const pickFile = h('button', { class: 'ghost', type: 'button', title: 'Import data from an Excel or CSV file' }, 'Import file…');
  pickFile.addEventListener('click', () => chooseFile(importer, s, () => commit(true)));

  root.replaceChildren(
    h('div', { class: 'grid-wrap' }, table),
    h('div', { class: 'row tools' }, ...tools, pickFile),
    importer,
    h('p', { class: 'hint' }, isGantt ? 'Tip: paste rows from Excel (Task, Start, End, Note).' : 'Tip: copy a range in Excel and paste it here.'),
  );
}

function seriesTable(s: ChartSpec, commit: (rerender?: boolean) => void): HTMLElement {
  const cats = s.categories ?? [];
  const head = h(
    'tr',
    {},
    h('th', { class: 'corner' }),
    ...cats.map((c, i) =>
      h(
        'th',
        {},
        input(c, (v) => {
          s.categories![i] = v;
          commit();
        }),
      ),
    ),
  );
  const rows = (s.series ?? []).map((se) =>
    h(
      'tr',
      {},
      h(
        'th',
        {},
        input(se.name, (v) => {
          se.name = v;
          commit();
        }),
      ),
      ...se.values.map((v, j) =>
        h(
          'td',
          {},
          input(v === null ? '' : String(v), (text) => {
            se.values[j] = s.type === 'waterfall' && /^(=|e)$/i.test(text.trim()) ? '=' : parseNumber(text);
            commit();
          }, { inputmode: 'decimal', class: 'num' }),
        ),
      ),
    ),
  );
  return h('table', { class: 'grid' }, h('thead', {}, head), h('tbody', {}, ...rows));
}

function ganttTable(s: ChartSpec, commit: (rerender?: boolean) => void): HTMLElement {
  const head = h('tr', {}, ...['Task', 'Start', 'End', 'Note'].map((t) => h('th', { class: 'label' }, t)));
  const rows = (s.tasks ?? []).map((t) => {
    const cell = (key: 'name' | 'start' | 'end' | 'note', type = 'text') =>
      h(
        'td',
        {},
        input(t[key] ?? '', (v) => {
          if (key === 'name' || key === 'start') t[key] = v;
          else t[key] = v || undefined;
          commit();
        }, { type }),
      );
    return h('tr', {}, cell('name'), cell('start', 'date'), cell('end', 'date'), cell('note'));
  });
  return h('table', { class: 'grid gantt' }, h('thead', {}, head), h('tbody', {}, ...rows));
}

/**
 * Lets the user pick an .xlsx/.csv file and import a sheet and range from it.
 * The file name is kept as a data link, so `datum refresh` can update the
 * chart later when the file sits next to the deck.
 */
function chooseFile(panel: HTMLElement, s: ChartSpec, done: () => void): void {
  const file = h('input', { type: 'file', accept: '.xlsx,.xlsm,.csv,.tsv,.txt' }) as HTMLInputElement;
  file.addEventListener('change', async () => {
    const f = file.files?.[0];
    if (!f) return;
    const bytes = new Uint8Array(await f.arrayBuffer());
    const isExcel = /\.xls[xm]$/i.test(f.name);
    const sheet = h('select', { 'aria-label': 'Sheet' }, ...(isExcel ? readXlsx(bytes).sheets : []).map((n) => h('option', { value: n }, n))) as HTMLSelectElement;
    const range = h('input', { class: 'small', placeholder: 'A1:F6', 'aria-label': 'Range (optional)' }) as HTMLInputElement;
    const ok = h('button', { class: 'ghost', type: 'button' }, 'Import');
    const msg = h('span', { class: 'hint' });
    ok.addEventListener('click', () => {
      try {
        const link = { source: f.name, sheet: isExcel ? sheet.value : undefined, range: range.value.trim() || undefined };
        Object.assign(s, tableToData(readTable(bytes, f.name, link.sheet, link.range), s.type), { data: link });
        panel.replaceChildren();
        done();
      } catch (e) {
        msg.textContent = (e as Error).message;
      }
    });
    panel.replaceChildren(h('div', { class: 'row wrap' }, h('strong', {}, f.name), ...(isExcel ? [sheet] : []), range, ok), msg);
  });
  file.click();
}

function today(): string {
  return new Date().toISOString().slice(0, 10);
}
