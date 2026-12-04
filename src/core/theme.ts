/**
 * Theme handling: defaults, merging and colour resolution.
 *
 * A theme file only needs the keys it wants to change; everything else falls
 * back to `themes/default.json`.
 */
import defaults from '../../themes/default.json' with { type: 'json' };
import type { DeepPartial, Theme } from './types.ts';

/** The built-in default theme. */
export const DEFAULT_THEME: Theme = defaults as Theme;

/**
 * Deep-merges partial theme overrides over a base theme.
 *
 * Args:
 *   base: Complete theme to start from.
 *   overrides: Partial themes applied left to right; `undefined` is skipped.
 *
 * Returns:
 *   A new, complete theme. Arrays (e.g. `palette`) are replaced, not merged.
 */
export function mergeTheme(base: Theme, ...overrides: Array<DeepPartial<Theme> | undefined>): Theme {
  let out: Record<string, unknown> = structuredClone(base) as unknown as Record<string, unknown>;
  for (const o of overrides) if (o) out = deepMerge(out, o as Record<string, unknown>);
  return out as unknown as Theme;
}

function deepMerge(a: Record<string, unknown>, b: Record<string, unknown>): Record<string, unknown> {
  const out = { ...a };
  for (const [k, v] of Object.entries(b)) {
    const cur = out[k];
    out[k] = isPlainObject(v) && isPlainObject(cur) ? deepMerge(cur, v) : v;
  }
  return out;
}

function isPlainObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}

/**
 * Resolves a colour reference to a hex string.
 *
 * Args:
 *   theme: Active theme.
 *   ref: `#RRGGBB`, `accentN` (1-based palette index) or a key of `theme.colors`.
 *     When undefined, the palette colour at `index` is used.
 *   index: Fallback palette index (0-based), wraps around.
 *
 * Returns:
 *   An upper-case `#RRGGBB` string.
 */
export function resolveColor(theme: Theme, ref: string | undefined, index = 0): string {
  if (ref) {
    if (/^#[0-9a-f]{6}$/i.test(ref)) return ref.toUpperCase();
    const accent = /^accent(\d+)$/i.exec(ref);
    if (accent) return pick(theme.palette, Number(accent[1]) - 1);
    const named = (theme.colors as Record<string, string>)[ref];
    if (named) return named.toUpperCase();
  }
  return pick(theme.palette, index);
}

function pick(palette: string[], i: number): string {
  return palette[((i % palette.length) + palette.length) % palette.length].toUpperCase();
}

/**
 * Picks black-ish or white text for legibility on a given fill.
 *
 * Args:
 *   fill: Background colour as `#RRGGBB`.
 *   dark: Colour to use on light backgrounds.
 *
 * Returns:
 *   `#FFFFFF` for dark fills, otherwise `dark` (or near-black when `dark`
 *   is itself light).
 */
export function contrastText(fill: string, dark: string): string {
  if (luminance(fill) < 0.179) return '#FFFFFF';
  // A light text colour (a theme for dark slides) can't be read on a light fill.
  return /^#[0-9a-f]{6}$/i.test(dark) && luminance(dark) >= 0.179 ? '#1F2328' : dark;
}

/** Relative luminance of a `#RRGGBB` colour (0 black to 1 white). */
function luminance(color: string): number {
  const n = parseInt(color.slice(1), 16);
  const [r, g, b] = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}
