/**
 * Number formatting for chart labels.
 */
import type { Labels, Theme } from './types.ts';

/** Divisors for `labels.scale`. */
export const SCALES = { none: 1, thousands: 1e3, millions: 1e6, billions: 1e9 } as const;

/**
 * Formats a number using theme separators and label options.
 *
 * Args:
 *   value: The number to format (unscaled).
 *   theme: Supplies default decimals and separators.
 *   labels: Optional decimals, scale, prefix, suffix and negative style.
 *   signed: Prefix positive numbers with `+` (used for deltas).
 *
 * Returns:
 *   The formatted label, e.g. `1,234.5m`, `+12%` or `(5)`.
 */
export function formatNumber(value: number, theme: Theme, labels: Labels = {}, signed = false): string {
  const decimals = labels.decimals ?? theme.number.decimals;
  const scaled = value / SCALES[labels.scale ?? 'none'];
  const fixed = Math.abs(scaled).toFixed(decimals);
  const [int, frac] = fixed.split('.');
  const grouped = int.replace(/\B(?=(\d{3})+(?!\d))/g, theme.number.thousands);
  const body = `${labels.prefix ?? ''}${frac ? `${grouped}${theme.number.decimal}${frac}` : grouped}${labels.suffix ?? ''}`;
  const isZero = Number(fixed) === 0;
  if (scaled < 0 && !isZero) return labels.negative === 'parentheses' ? `(${body})` : `−${body}`;
  return signed && !isZero ? `+${body}` : body;
}

/**
 * Formats a ratio as a percentage, e.g. `0.123` -> `12%`.
 *
 * Args:
 *   ratio: Fraction to format.
 *   theme: Supplies separators.
 *   decimals: Decimal places.
 *   signed: Prefix positive values with `+`.
 *
 * Returns:
 *   The percentage label.
 */
export function formatPercent(ratio: number, theme: Theme, decimals = 0, signed = false): string {
  return formatNumber(ratio * 100, theme, { decimals, suffix: '%' }, signed);
}
