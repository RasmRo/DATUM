/**
 * The computer's number format, as set in Windows (Settings › Time &
 * language › Region): new presentations start with it, so DATUM writes
 * `1.234,5` where the computer does. Elsewhere the system language decides.
 */
import { execFile } from 'node:child_process';

/** The computer's region settings DATUM uses. */
export interface Region {
  /** E.g. `de-DE`. */
  locale?: string;
  /** Decimal separator, e.g. `,`. */
  decimal?: string;
  /** Thousands separator, e.g. `.` (a space where the region groups with spaces). */
  thousands?: string;
}

let cached: Promise<Region> | null = null;

/** Reads the region settings once (Windows registry, else the runtime's locale). */
export function region(): Promise<Region> {
  cached ??= read();
  return cached;
}

async function read(): Promise<Region> {
  const fallback: Region = { locale: Intl.DateTimeFormat().resolvedOptions().locale };
  if (process.platform !== 'win32') return fallback;
  const out = await new Promise<string>((resolve) =>
    execFile('reg', ['query', 'HKCU\\Control Panel\\International'], { windowsHide: true, timeout: 5000 }, (err, stdout) => resolve(err ? '' : stdout)),
  );
  const found = parseRegistry(out);
  return { ...fallback, ...found };
}

/**
 * Reads `reg query "HKCU\Control Panel\International"` output.
 *
 * Args:
 *   out: The command's output.
 *
 * Returns:
 *   The locale and separators found.
 */
export function parseRegistry(out: string): Region {
  const value = (name: string) => {
    const m = new RegExp(`^\\s*${name}\\s+REG_SZ\\s?(.*)$`, 'm').exec(out);
    return m ? m[1].replace(/\r$/, '') : undefined;
  };
  // A no-break space (French, Swiss) arrives garbled or blank: it is a space.
  const sep = (v: string | undefined) => (v === undefined ? undefined : /^[\s �]*$/.test(v) || /[^\x20-\x7e]/.test(v) ? ' ' : v.trim());
  const r: Region = {};
  const locale = value('LocaleName')?.trim();
  if (locale) r.locale = locale;
  const decimal = sep(value('sDecimal'));
  if (decimal) r.decimal = decimal;
  const thousands = sep(value('sThousand'));
  if (thousands !== undefined) r.thousands = thousands;
  return r;
}
