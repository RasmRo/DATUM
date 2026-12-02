/**
 * Number formatting for chart labels.
 */
import type { Labels, Theme } from './types.ts';

/**
 * Formats a number using theme separators and label options.
 *
 * Args:
 *   value: The number to format.
 *   theme: Supplies default decimals and separators.
 *   labels: Optional per-chart decimals, prefix and suffix.
 *   signed: Prefix positive numbers with `+` (used for deltas).
 *
 * Returns:
 *   The formatted label, e.g. `1,234.5m` or `+12%`.
 */
export function formatNumber(value: number, theme: Theme, labels: Labels = {}, signed = false): string {
  const decimals = labels.decimals ?? theme.number.decimals;
  const fixed = Math.abs(value).toFixed(decimals);
  const [int, frac] = fixed.split('.');
  const grouped = int.replace(/\B(?=(\d{3})+(?!\d))/g, theme.number.thousands);
  const body = frac ? `${grouped}${theme.number.decimal}${frac}` : grouped;
  const isZero = Number(fixed) === 0;
  const sign = value < 0 && !isZero ? '−' : signed && !isZero ? '+' : '';
  return `${sign}${labels.prefix ?? ''}${body}${labels.suffix ?? ''}`;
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
