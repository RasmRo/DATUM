/**
 * The pane's appearance: light or dark. It follows Office's theme (or the
 * system's, in the browser) until the user picks one with the button in the
 * pane's header; the pick is kept by this computer's DATUM.
 */

/** Light or dark pane. */
export type Appearance = 'light' | 'dark';

const KEY = 'datum.appearance';

/**
 * Whether a background colour is dark.
 *
 * Args:
 *   color: `#RRGGBB` (with or without `#`).
 *
 * Returns:
 *   True when text on it should be light; false for light colours and
 *   anything that isn't a colour.
 */
export function isDark(color: string | undefined): boolean {
  const hex = /^#?([0-9a-f]{6})$/i.exec(color?.trim() ?? '')?.[1];
  if (!hex) return false;
  const n = parseInt(hex, 16);
  const [r, g, b] = [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  return 0.299 * r + 0.587 * g + 0.114 * b < 128;
}

/** The appearance Office (or the system) suggests. */
function suggested(): Appearance {
  try {
    const office = typeof Office !== 'undefined' ? Office.context?.officeTheme : undefined;
    if (office?.bodyBackgroundColor) return isDark(office.bodyBackgroundColor) ? 'dark' : 'light';
  } catch {
    // Not in Office, or Office doesn't say.
  }
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
}

/** The user's pick, if they made one. */
function picked(): Appearance | null {
  const v = localStorage.getItem(KEY);
  return v === 'light' || v === 'dark' ? v : null;
}

/** Shows the pane light or dark and names what the button does next. */
function show(a: Appearance, button: HTMLElement | null): void {
  document.documentElement.dataset.appearance = a;
  if (!button) return;
  const next = a === 'dark' ? 'Light pane' : 'Dark pane';
  button.title = next;
  button.setAttribute('aria-label', next);
}

/**
 * Sets the pane light or dark and wires the header's button, which switches
 * between them.
 *
 * Args:
 *   button: The header's light/dark button.
 */
export function initAppearance(button: HTMLElement | null): void {
  show(picked() ?? suggested(), button);
  button?.addEventListener('click', () => {
    const a: Appearance = document.documentElement.dataset.appearance === 'dark' ? 'light' : 'dark';
    localStorage.setItem(KEY, a);
    show(a, button);
  });
  // Follows Office's theme while the user hasn't picked one.
  const follow = () => {
    if (!picked()) show(suggested(), button);
  };
  try {
    Office.context.document.addHandlerAsync(Office.EventType.OfficeThemeChanged, follow);
  } catch {
    // Not in Office, or this Office doesn't report theme changes.
  }
  window.matchMedia?.('(prefers-color-scheme: dark)').addEventListener?.('change', follow);
}
