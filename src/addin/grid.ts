/**
 * Datasheet editor: an editable grid of categories x series (or Gantt tasks).
 * Works like a small spreadsheet: Enter moves down, Tab moves right, and
 * pasting a range copied from Excel replaces the data in one go.
 */
import { editableNumber } from '../core/locale.ts';
import type { ChartSpec } from '../core/types.ts';
import { parseDelimited, parseNumber, tableToData } from '../data/table.ts';
import { button, h } from './ui.ts';

type Commit = (rerender?: boolean) => void;

function input(value: string, onInput: (v: string) => void, attrs: Record<string, string> = {}): HTMLElement {
  const el = h('input', { value, spellcheck: 'false', ...attrs }) as HTMLInputElement;
  el.addEventListener('input', () => onInput(el.value));
  return el;
}

/** Small "×" button that removes a row or column. */
function remover(title: string, fn: () => void, commit: Commit, enabled: boolean): HTMLElement {
  const b = button('×', () => {
    fn();
    commit(true);
  }, 'ghost icon remove', title);
  b.disabled = !enabled;
  return b;
}

/**
 * Renders the datasheet for a spec.
 *
 * Args:
 *   root: Container element; its content is replaced.
 *   spec: Current chart spec (not mutated).
 *   onChange: Receives an updated copy on every edit.
 *   decimal: Decimal separator numbers are shown and typed with (the
 *     presentation's number format, which starts as the computer's).
 */
export function renderGrid(root: HTMLElement, spec: ChartSpec, onChange: (s: ChartSpec) => void, decimal = '.'): void {
  const s = structuredClone(spec);
  const commit: Commit = (rerender = false) => {
    onChange(structuredClone(s));
    if (rerender) renderGrid(root, s, onChange, decimal);
  };
  const isGantt = s.type === 'gantt';
  const table = isGantt ? ganttTable(s, commit) : seriesTable(s, commit, decimal);

  table.addEventListener('paste', (e) => {
    const text = e.clipboardData?.getData('text/plain') ?? '';
    if (!/[\t\n]/.test(text.trim())) return; // single value: normal paste into the cell
    e.preventDefault();
    Object.assign(s, tableToData(parseDelimited(text, '\t'), s.type));
    if (s.type === 'pie' || s.type === 'waterfall') s.series = s.series?.slice(0, 1);
    commit(true);
  });
  // Enter moves to the cell below, like in Excel.
  table.addEventListener('keydown', (e) => {
    const cell = (e.target as HTMLElement).closest('td, th');
    if (e.key !== 'Enter' || !cell) return;
    e.preventDefault();
    const row = cell.parentElement as HTMLTableRowElement;
    const next = (e.shiftKey ? row.previousElementSibling : row.nextElementSibling) ?? (e.shiftKey ? null : row.parentElement?.nextElementSibling?.firstElementChild);
    (next as HTMLTableRowElement | null)?.cells[(cell as HTMLTableCellElement).cellIndex]?.querySelector('input')?.focus();
  });

  const add = (label: string, title: string, fn: () => void) =>
    button(label, () => {
      fn();
      commit(true);
    }, 'ghost', title);
  const cats = () => s.categories ?? [];
  const single = s.type === 'pie' || s.type === 'waterfall';
  const tools = isGantt
    ? [add('+ Task', 'Add a task', () => s.tasks!.push({ name: 'New task', start: s.tasks!.at(-1)?.start ?? today() }))]
    : [
        ...(single ? [] : [add('+ Series', 'Add a series (row)', () => s.series!.push({ name: `Series ${s.series!.length + 1}`, values: cats().map(() => 0) }))]),
        add('+ Category', 'Add a category (column)', () => {
          s.categories = [...cats(), `Cat ${cats().length + 1}`];
          s.series!.forEach((r) => r.values.push(0));
        }),
      ];

  root.replaceChildren(
    h('div', { class: 'grid-wrap' }, table),
    h('div', { class: 'row tools' }, ...tools),
    h('p', { class: 'hint' }, isGantt ? 'Tip: paste rows from Excel (Task, Start, End, Note).' : 'Tip: copy a range in Excel and paste it into the grid.'),
  );
}

function seriesTable(s: ChartSpec, commit: Commit, decimal: string): HTMLElement {
  const cats = s.categories ?? [];
  const series = s.series ?? [];
  const removeCat = (i: number) => () => {
    s.categories = cats.filter((_, j) => j !== i);
    for (const se of series) {
      se.values.splice(i, 1);
      se.pointColors?.splice(i, 1);
    }
    // Keep annotations pointing at the same columns.
    s.decorations = s.decorations
      ?.filter((d) => d.type === 'valueLine' || (d.from !== i && d.to !== i))
      .map((d) => (d.type === 'valueLine' ? d : { ...d, from: d.from > i ? d.from - 1 : d.from, to: d.to > i ? d.to - 1 : d.to }));
    if (s.widths) s.widths = s.widths.filter((_, j) => j !== i);
  };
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
        }, { 'aria-label': `Category ${i + 1}` }),
        remover(`Delete column "${c}"`, removeCat(i), commit, cats.length > 1),
      ),
    ),
  );
  const rows = series.map((se, r) =>
    h(
      'tr',
      {},
      h(
        'th',
        {},
        input(se.name, (v) => {
          se.name = v;
          commit();
        }, { 'aria-label': `Series ${r + 1} name` }),
        remover(`Delete series "${se.name}"`, () => series.splice(r, 1), commit, series.length > 1),
      ),
      ...se.values.map((v, j) =>
        h(
          'td',
          {},
          input(v === null ? '' : typeof v === 'number' ? editableNumber(v, decimal) : String(v), (text) => {
            se.values[j] = s.type === 'waterfall' && /^(=|e|total)$/i.test(text.trim()) ? '=' : parseNumber(text, decimal);
            commit();
          }, { inputmode: 'decimal', class: 'num', 'aria-label': `${se.name}, ${cats[j]}` }),
        ),
      ),
    ),
  );
  return h('table', { class: 'grid' }, h('thead', {}, head), h('tbody', {}, ...rows));
}

function ganttTable(s: ChartSpec, commit: Commit): HTMLElement {
  const tasks = s.tasks ?? [];
  const head = h('tr', {}, ...['Task', 'Start', 'End (empty = milestone)', 'Note'].map((t) => h('th', { class: 'label' }, t)));
  const rows = tasks.map((t, r) => {
    const cell = (key: 'start' | 'end' | 'note', type = 'text') =>
      h(
        'td',
        {},
        input(t[key] ?? '', (v) => {
          if (key === 'start') t.start = v;
          else t[key] = v || undefined;
          commit();
        }, { type, 'aria-label': `${t.name} ${key}` }),
      );
    const name = h(
      'th',
      {},
      input(t.name, (v) => {
        t.name = v;
        commit();
      }, { 'aria-label': `Task ${r + 1} name` }),
      remover(`Delete task "${t.name}"`, () => tasks.splice(r, 1), commit, tasks.length > 1),
    );
    return h('tr', {}, name, cell('start', 'date'), cell('end', 'date'), cell('note'));
  });
  return h('table', { class: 'grid gantt' }, h('thead', {}, head), h('tbody', {}, ...rows));
}

function today(): string {
  return new Date().toISOString().slice(0, 10);
}
