/**
 * The fonts PowerPoint can use on this computer, for the theme's font list:
 * the fonts installed in Windows, and Office's cloud fonts (Aptos and the
 * others Office downloads when a document uses them), which Windows doesn't
 * list.
 */
import { execFile } from 'node:child_process';
import { readdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

/** Font family names, sorted. */
export interface Fonts {
  /** Installed in Windows (for every app). */
  installed: string[];
  /** Office's cloud fonts already on this computer. */
  office: string[];
}

let installedOnce: Promise<string[]> | null = null;

/**
 * The fonts on this computer. The installed ones are read once; the cloud
 * fonts each time, as Office downloads more while it runs.
 */
export async function fonts(): Promise<Fonts> {
  installedOnce ??= installed();
  const list = await installedOnce;
  // Windows didn't answer: ask again next time.
  if (!list.length) installedOnce = null;
  return { installed: list, office: cloudFonts() };
}

/**
 * Office's cloud fonts: one folder per family in Office's font cache.
 *
 * Args:
 *   dir: The cache folder (Office's own by default).
 */
export function cloudFonts(dir = join(process.env.LOCALAPPDATA ?? join(homedir(), 'AppData', 'Local'), 'Microsoft', 'FontCache', '4', 'CloudFonts')): string[] {
  try {
    return readdirSync(dir, { withFileTypes: true })
      .filter((d) => d.isDirectory())
      .map((d) => d.name)
      .sort((a, b) => a.localeCompare(b));
  } catch {
    return [];
  }
}

/** Font families installed in Windows (none elsewhere: the pane offers its own list). */
async function installed(): Promise<string[]> {
  if (process.platform !== 'win32') return [];
  const script =
    '[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false; Add-Type -AssemblyName System.Drawing; ' +
    '(New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name }';
  const out = await new Promise<string>((resolve) =>
    execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', script], { windowsHide: true, timeout: 20_000, maxBuffer: 4 << 20 }, (err, stdout) =>
      resolve(err ? '' : stdout),
    ),
  );
  return [...new Set(out.split(/\r?\n/).map((l) => l.trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b));
}
