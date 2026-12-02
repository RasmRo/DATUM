/**
 * Access to linked Excel and CSV files from the task pane.
 *
 * Where the File System Access API is available (Chromium-based Office on
 * Windows, Office on the web in some browsers), DATUM remembers a handle per
 * file name, so "Update" re-reads the saved workbook in one click. Elsewhere,
 * the user picks the file again; DATUM then checks that the name matches.
 */
import { h } from './ui.ts';

/** File handle with the permission methods Chromium provides. */
interface Handle extends FileSystemFileHandle {
  queryPermission?(o: { mode: 'read' | 'readwrite' }): Promise<PermissionState>;
  requestPermission?(o: { mode: 'read' | 'readwrite' }): Promise<PermissionState>;
}

interface PickerWindow {
  showOpenFilePicker?(o: object): Promise<Handle[]>;
  showSaveFilePicker?(o: object): Promise<Handle>;
}

const picker = window as unknown as PickerWindow;
const TYPES = [
  {
    description: 'Excel or CSV',
    accept: {
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'],
      'text/csv': ['.csv', '.tsv', '.txt'],
    },
  },
];

/** A file the user picked, with its handle when it can be remembered. */
export interface Picked {
  name: string;
  bytes: Uint8Array;
  handle?: Handle;
}

/**
 * Asks the user for an Excel or CSV file.
 *
 * Returns:
 *   The file, or null if the user cancelled.
 */
export async function openFile(): Promise<Picked | null> {
  if (picker.showOpenFilePicker) {
    try {
      const [handle] = await picker.showOpenFilePicker({ types: TYPES, multiple: false });
      const file = await handle.getFile();
      return { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()), handle };
    } catch (e) {
      if ((e as Error).name === 'AbortError') return null;
      // Blocked in this frame (e.g. cross-origin iframe): use a file input.
    }
  }
  return new Promise((resolve) => {
    const input = h('input', { type: 'file', accept: '.xlsx,.xlsm,.csv,.tsv,.txt' }) as HTMLInputElement;
    input.addEventListener('change', async () => {
      const file = input.files?.[0];
      resolve(file ? { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) } : null);
    });
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}

/**
 * Saves a file, preferring a save dialog whose handle can be remembered.
 *
 * Args:
 *   name: Suggested file name.
 *   bytes: Contents.
 *   mime: MIME type for the download fallback.
 *
 * Returns:
 *   The chosen file name, or null if the user cancelled.
 */
export async function saveFile(name: string, bytes: Uint8Array, mime: string): Promise<string | null> {
  if (picker.showSaveFilePicker) {
    try {
      const handle = await picker.showSaveFilePicker({ suggestedName: name, types: TYPES });
      const out = await handle.createWritable();
      await out.write(bytes as BlobPart);
      await out.close();
      await remember(handle.name, handle);
      return handle.name;
    } catch (e) {
      if ((e as Error).name === 'AbortError') return null;
    }
  }
  const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime }));
  h('a', { href: url, download: name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return name;
}

/**
 * Reads a linked file: from a remembered handle when possible, otherwise by
 * asking the user to pick it.
 *
 * Args:
 *   name: File name stored in the chart's data link.
 *
 * Returns:
 *   The file contents, or null if the user cancelled.
 *
 * Raises:
 *   Error: If the user picked a different file.
 */
export async function readLinked(name: string): Promise<Uint8Array | null> {
  const handle = await recall(name);
  if (handle) {
    try {
      const mode = { mode: 'read' as const };
      const state = (await handle.queryPermission?.(mode)) ?? 'granted';
      if (state === 'granted' || (await handle.requestPermission?.(mode)) === 'granted') {
        return new Uint8Array(await (await handle.getFile()).arrayBuffer());
      }
    } catch {
      // Moved or deleted: fall back to picking it again.
    }
  }
  const picked = await openFile();
  if (!picked) return null;
  if (picked.name.toLowerCase() !== baseName(name).toLowerCase()) {
    throw new Error(`This chart is linked to "${baseName(name)}", but "${picked.name}" was chosen.`);
  }
  if (picked.handle) await remember(picked.name, picked.handle);
  return picked.bytes;
}

/** Last path segment of a file name or URL. */
export function baseName(path: string): string {
  return decodeURIComponent(path.split(/[\\/]/).pop() ?? path);
}

// ------------------------------------------------- remembered handles (IndexedDB)

const STORE = 'handles';

function db(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open('datum', 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

/** Remembers a file handle under its file name. */
export async function remember(name: string, handle: Handle): Promise<void> {
  try {
    const d = await db();
    d.transaction(STORE, 'readwrite').objectStore(STORE).put(handle, baseName(name).toLowerCase());
  } catch {
    // Storage unavailable (private mode): linking still works by re-picking.
  }
}

async function recall(name: string): Promise<Handle | undefined> {
  try {
    const d = await db();
    return await new Promise((resolve) => {
      const req = d.transaction(STORE).objectStore(STORE).get(baseName(name).toLowerCase());
      req.onsuccess = () => resolve(req.result as Handle | undefined);
      req.onerror = () => resolve(undefined);
    });
  } catch {
    return undefined;
  }
}
