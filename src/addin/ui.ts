/**
 * Small DOM helpers and form widgets shared by the task pane views.
 */
import type { Theme } from '../core/types.ts';

/** Creates an element with attributes and children. */
export function h(tag: string, attrs: Record<string, string> = {}, ...kids: Array<Node | string>): HTMLElement {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  el.append(...kids);
  return el;
}

/**
 * A button.
 *
 * Args:
 *   label: Visible text.
 *   onClick: Click handler.
 *   cls: CSS class (`ghost`, `primary`, `secondary`).
 *   title: Tooltip.
 */
export function button(label: string, onClick: () => void, cls = 'ghost', title = ''): HTMLButtonElement {
  const b = h('button', { class: cls, type: 'button', ...(title ? { title } : {}) }, label) as HTMLButtonElement;
  b.addEventListener('click', onClick);
  return b;
}

/** A labelled settings row. */
export function field(label: string, ...controls: HTMLElement[]): HTMLElement {
  return h('div', { class: 'field' }, h('label', {}, label), ...controls);
}

/** A group of settings with a heading, collapsible like a native disclosure. */
export function group(title: string, open: boolean, ...kids: HTMLElement[]): HTMLElement {
  const el = h('details', { class: 'group', ...(open ? { open: '' } : {}) }, h('summary', {}, title), ...kids);
  return el;
}

/** Segmented control (one of a few options). */
export function segmented<T extends string>(options: Array<[T, string]>, value: T, onPick: (v: T) => void): HTMLElement {
  return h(
    'div',
    { class: 'segmented', role: 'radiogroup' },
    ...options.map(([v, label]) => {
      const b = h('button', { type: 'button', role: 'radio', 'aria-checked': String(v === value), class: v === value ? 'on' : '' }, label);
      b.addEventListener('click', () => onPick(v));
      return b;
    }),
  );
}

/** On/off chip. */
export function toggle(label: string, on: boolean, onToggle: (v: boolean) => void, title = ''): HTMLElement {
  const b = h('button', { type: 'button', role: 'switch', 'aria-checked': String(on), class: `chip${on ? ' on' : ''}`, ...(title ? { title } : {}) }, label);
  b.addEventListener('click', () => onToggle(!on));
  return b;
}

/**
 * Text input that reports its value when editing is finished.
 *
 * Args:
 *   placeholder: Placeholder and accessible label.
 *   value: Current value.
 *   onSet: Receives the new value on change (blur or Enter).
 *   cls: `small` (short values) or `wide` (titles).
 */
export function textInput(placeholder: string, value: string, onSet: (v: string) => void, cls = 'small'): HTMLInputElement {
  const el = h('input', { class: cls, placeholder, value, 'aria-label': placeholder }) as HTMLInputElement;
  el.addEventListener('change', () => onSet(el.value));
  return el;
}

/** Drop-down list. */
export function select<T extends string>(options: Array<[T, string]>, value: T, onPick: (v: T) => void, label = ''): HTMLSelectElement {
  const el = h(
    'select',
    label ? { 'aria-label': label } : {},
    ...options.map(([v, text]) => h('option', { value: v, ...(v === value ? { selected: '' } : {}) }, text)),
  ) as HTMLSelectElement;
  el.addEventListener('change', () => onPick(el.value as T));
  return el;
}

/** Decimal places stepper showing `0`, `0.0`, `0.00`, ... */
export function stepper(value: number, onSet: (v: number) => void): HTMLElement {
  const minus = button('−', () => onSet(Math.max(0, value - 1)), 'ghost icon', 'Fewer decimals');
  const plus = button('+', () => onSet(Math.min(6, value + 1)), 'ghost icon', 'More decimals');
  return h('div', { class: 'stepper', title: 'Decimal places' }, minus, h('span', {}, value ? `0.${'0'.repeat(value)}` : '0'), plus);
}

/**
 * A number with − and + buttons, e.g. a line width.
 *
 * Args:
 *   value: Current value.
 *   step: Change per click.
 *   min: Smallest value.
 *   max: Largest value.
 *   unit: Shown after the value, e.g. ` pt`.
 *   onSet: Receives the new value.
 *   title: Tooltip.
 */
export function nudge(value: number, step: number, min: number, max: number, unit: string, onSet: (v: number) => void, title = ''): HTMLElement {
  const round = (v: number) => Math.round(v * 100) / 100;
  const minus = button('−', () => onSet(round(Math.max(min, value - step))), 'ghost icon', 'Less');
  const plus = button('+', () => onSet(round(Math.min(max, value + step))), 'ghost icon', 'More');
  return h('div', { class: 'stepper', title }, minus, h('span', {}, `${round(value)}${unit}`), plus);
}

/**
 * Colour picker: theme palette dots plus a custom colour.
 *
 * Args:
 *   theme: Theme providing the palette.
 *   current: Currently resolved colour (`#RRGGBB`).
 *   onPick: Receives `accentN` for palette colours or a hex value.
 *   extra: Optional additional theme colours, e.g. `positive`.
 */
export function swatches(theme: Theme, current: string, onPick: (key: string) => void, extra: string[] = []): HTMLElement {
  const dot = (color: string, key: string) => {
    const b = h('button', { type: 'button', class: `dot${color.toUpperCase() === current.toUpperCase() ? ' on' : ''}`, style: `background:${color}`, title: key, 'aria-label': key });
    b.addEventListener('click', () => onPick(key));
    return b;
  };
  const named = theme.colors as unknown as Record<string, string>;
  const custom = h('input', { type: 'color', value: current, title: 'Custom colour', 'aria-label': 'Custom colour', class: 'custom' }) as HTMLInputElement;
  custom.addEventListener('change', () => onPick(custom.value.toUpperCase()));
  // Skip extra colours that repeat a palette colour (e.g. total = accent1).
  const own = extra.filter((k) => !theme.palette.some((c) => c.toUpperCase() === named[k]?.toUpperCase()));
  return h('div', { class: 'row swatches' }, ...theme.palette.map((c, i) => dot(c, `accent${i + 1}`)), ...own.map((k) => dot(named[k], k)), custom);
}

/**
 * Copies text to the clipboard, falling back to `execCommand` where the
 * async clipboard API is blocked (some Office webviews).
 */
export async function copyText(text: string): Promise<void> {
  try {
    await navigator.clipboard.writeText(text);
    return;
  } catch {
    const area = h('textarea', { style: 'position:fixed;opacity:0' }) as HTMLTextAreaElement;
    area.value = text;
    document.body.append(area);
    area.select();
    const ok = document.execCommand('copy');
    area.remove();
    if (!ok) throw new Error('The clipboard is not available here. Use Export to Excel instead.');
  }
}

/** Triggers a browser download of `bytes`. */
export function download(bytes: Uint8Array, filename: string, mime: string): void {
  const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime }));
  h('a', { href: url, download: filename }).click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** Human-friendly age of an ISO timestamp: `just now`, `5 min ago`, `3 h ago` or a date. */
export function ago(iso: string | undefined): string {
  if (!iso) return 'never';
  const min = Math.round((Date.now() - Date.parse(iso)) / 60_000);
  if (min < 1) return 'just now';
  if (min < 60) return `${min} min ago`;
  if (min < 24 * 60) return `${Math.round(min / 60)} h ago`;
  return new Date(iso).toLocaleDateString();
}

/** Capitalises the first letter. */
export function cap(s: string): string {
  return s.charAt(0).toUpperCase() + s.slice(1);
}

/**
 * Asks a question over the pane (the pane's own dialog: Office dialogs are
 * separate windows).
 *
 * Args:
 *   title: The question.
 *   text: More about it.
 *   choices: Buttons, the first one the default; each closes the dialog.
 */
export function ask(title: string, text: string, choices: Array<{ label: string; cls?: string; run: () => void }>): void {
  document.querySelector('.modal')?.remove();
  const close = () => back.remove();
  const buttons = choices.map((c) => button(c.label, () => (close(), c.run()), c.cls ?? 'ghost'));
  const box = h('div', { class: 'dialog', role: 'dialog', 'aria-modal': 'true', 'aria-label': title }, h('h3', {}, title), h('p', {}, text), h('div', { class: 'row end' }, ...buttons));
  const back = h('div', { class: 'modal' }, box);
  back.addEventListener('click', (e) => {
    if (e.target === back) close();
  });
  back.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') close();
  });
  document.body.append(back);
  buttons[0]?.focus();
}
