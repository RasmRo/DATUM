/**
 * Number and date formats of a language and region (`de-DE`, `en-US`), so
 * DATUM writes numbers the way the computer (or Office) does: `1.234,5` in
 * Germany, `1,234.5` in the US. New presentations start with them; the theme
 * keeps them, so a chart looks the same on every computer afterwards.
 */
import type { Theme } from './types.ts';

/** The separators DATUM uses for labels. */
export interface NumberSeparators {
  decimal: string;
  thousands: string;
}

/**
 * The decimal and thousands separators of a locale.
 *
 * Args:
 *   locale: E.g. `de-DE`; the runtime's default when empty or unknown.
 *
 * Returns:
 *   The separators (a no-break space where the locale groups with spaces).
 */
export function separatorsOf(locale?: string): NumberSeparators {
  let parts: Intl.NumberFormatPart[];
  try {
    parts = new Intl.NumberFormat(locale || undefined).formatToParts(1234567.5);
  } catch {
    parts = new Intl.NumberFormat('en-US').formatToParts(1234567.5);
  }
  const decimal = parts.find((p) => p.type === 'decimal')?.value ?? '.';
  const group = parts.find((p) => p.type === 'group')?.value ?? ',';
  // Narrow and normal no-break spaces read alike in a chart; keep one kind.
  return { decimal, thousands: /\s/.test(group) ? ' ' : group };
}

/**
 * The number part of a theme for a locale (or for separators the computer
 * reports, e.g. Windows' regional settings).
 *
 * Args:
 *   found: Separators, or a locale to take them from.
 *
 * Returns:
 *   `{decimal, thousands}` to merge into `theme.number`.
 */
export function numberTheme(found: NumberSeparators | string | undefined): Pick<Theme['number'], 'decimal' | 'thousands'> {
  return typeof found === 'object' ? { decimal: found.decimal, thousands: found.thousands } : separatorsOf(found);
}

/**
 * Writes a number for editing (the datasheet): every digit, no thousands
 * separators, the locale's decimal separator.
 *
 * Args:
 *   v: The number.
 *   decimal: Decimal separator, e.g. `,`.
 */
export function editableNumber(v: number, decimal: string): string {
  const s = String(Number(v.toPrecision(15)));
  return decimal === '.' ? s : s.replace('.', decimal);
}

/** Separator presets offered in the theme page: key, example and the separators. */
export const NUMBER_STYLES: Array<{ key: string; example: string; decimal: string; thousands: string }> = [
  { key: 'en', example: '1,234.5', decimal: '.', thousands: ',' },
  { key: 'de', example: '1.234,5', decimal: ',', thousands: '.' },
  { key: 'fr', example: '1 234,5', decimal: ',', thousands: ' ' },
  { key: 'ch', example: "1'234.5", decimal: '.', thousands: "'" },
  { key: 'plain', example: '1234.5', decimal: '.', thousands: '' },
];
