/**
 * Finds linked workbooks on this computer.
 *
 * Office reports a document's location as a local path or, for files in
 * OneDrive and SharePoint, as a web URL. Synced cloud files also exist in a
 * local folder; this module maps URLs to those folders, like think-cell
 * follows a link to wherever the workbook is.
 */
import { execFileSync } from 'node:child_process';
import { existsSync, readdirSync, statSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { baseName, isAbsoluteRef } from '../data/links.ts';

/** Where DATUM Desktop keeps its certificate, manifest, log and agent key. */
export function appDir(): string {
  if (process.platform === 'win32') return join(process.env.LOCALAPPDATA ?? join(homedir(), 'AppData', 'Local'), 'DATUM');
  if (process.platform === 'darwin') return join(homedir(), 'Library', 'Application Support', 'DATUM');
  return join(process.env.XDG_DATA_HOME ?? join(homedir(), '.local', 'share'), 'datum');
}

/** A local folder mirroring a cloud location. `url` is known on Windows only. */
export interface SyncRoot {
  path: string;
  url?: string;
}

let cached: SyncRoot[] | undefined;

/** Local folders of OneDrive and synced SharePoint libraries (cached). */
export function syncRoots(): SyncRoot[] {
  if (cached) return cached;
  const roots: SyncRoot[] = [];
  if (process.platform === 'win32') {
    try {
      // Each synced library records its web address and local folder.
      const out = execFileSync('reg', ['query', 'HKCU\\Software\\SyncEngines\\Providers\\OneDrive', '/s'], { encoding: 'utf8', windowsHide: true });
      for (const block of out.split(/\r?\n(?=HKEY_)/)) {
        const value = (name: string) => new RegExp(`^\\s+${name}\\s+REG_\\w+\\s+(.+)$`, 'm').exec(block)?.[1].trim();
        const path = value('MountPoint');
        if (path) roots.push({ path, url: value('UrlNamespace') });
      }
    } catch {
      // No OneDrive sync client.
    }
    for (const key of ['OneDriveCommercial', 'OneDriveConsumer', 'OneDrive']) {
      const path = process.env[key];
      if (path) roots.push({ path });
    }
  } else {
    const cloud = join(homedir(), 'Library', 'CloudStorage');
    for (const name of list(cloud).filter((n) => n.startsWith('OneDrive'))) {
      const path = join(cloud, name);
      // Shared libraries sit one level deeper: "<Site> - <Library>".
      if (name.startsWith('OneDrive-SharedLibraries')) roots.push(...list(path).map((n) => ({ path: join(path, n) })));
      else roots.push({ path });
    }
    roots.push(...list(homedir()).filter((n) => n.startsWith('OneDrive')).map((n) => ({ path: join(homedir(), n) })));
  }
  cached = roots.filter((r) => existsSync(r.path));
  return cached;
}

function list(dir: string): string[] {
  try {
    return readdirSync(dir);
  } catch {
    return [];
  }
}

const isFile = (p: string) => {
  try {
    return statSync(p).isFile();
  } catch {
    return false;
  }
};

/**
 * Maps a document reference to a local path, without checking that it exists.
 *
 * Args:
 *   ref: Local path, `file:` URL, or OneDrive/SharePoint URL.
 *   roots: Sync folders to search for cloud files.
 *
 * Returns:
 *   An absolute local path, or null for relative references and cloud files
 *   that aren't synced to this computer.
 */
export function localPath(ref: string, roots: SyncRoot[] = syncRoots()): string | null {
  if (!ref) return null;
  if (/^file:/i.test(ref)) return fileURLToPath(ref);
  if (/^https?:/i.test(ref)) return cloudPath(ref, roots);
  return isAbsoluteRef(ref) ? ref : null;
}

function cloudPath(url: string, roots: SyncRoot[]): string | null {
  const decoded = safeDecode(url.split(/[?#]/)[0]);
  // Exact: Windows records each library's URL.
  for (const r of roots) {
    const prefix = r.url && safeDecode(r.url).replace(/\/?$/, '/');
    if (prefix && decoded.toLowerCase().startsWith(prefix.toLowerCase())) {
      const path = join(r.path, ...decoded.slice(prefix.length).split('/').filter(Boolean));
      if (isFile(path)) return path;
    }
  }
  // Otherwise the longest tail of the URL path that exists in a sync folder.
  const parts = new URL(url).pathname.split('/').filter(Boolean).map(safeDecode);
  for (let k = parts.length; k >= 1; k--) {
    for (const r of roots) {
      const path = join(r.path, ...parts.slice(-k));
      if (isFile(path)) return path;
    }
  }
  return null;
}

function safeDecode(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

/**
 * Finds the workbook a chart is linked to.
 *
 * Tries, in order: the reference itself (path or synced URL), the reference
 * relative to the deck's folder, and a file of the same name next to the deck
 * (for decks and workbooks moved together).
 *
 * Args:
 *   source: The link's `source`.
 *   doc: The deck's own location as Office reports it (may be empty).
 *   roots: Sync folders.
 *
 * Returns:
 *   The local path of an existing file, or null.
 */
export function resolveSource(source: string, doc = '', roots?: SyncRoot[]): string | null {
  const direct = localPath(source, roots);
  if (direct && isFile(direct)) return direct;
  const deck = localPath(doc, roots);
  if (!deck) return null;
  const dir = dirname(deck);
  if (!isAbsoluteRef(source)) {
    const relative = resolve(dir, source);
    if (isFile(relative)) return relative;
  }
  const sibling = join(dir, baseName(source));
  return isFile(sibling) ? sibling : null;
}

/** Forgets the cached sync folders (e.g. after OneDrive was set up). */
export function resetSyncRoots(): void {
  cached = undefined;
}
