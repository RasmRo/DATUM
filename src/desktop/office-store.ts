/**
 * The Microsoft Store version of Office (Windows).
 *
 * It runs in an app package with a private copy of
 * `HKCU\Software\Microsoft\Office` (in
 * `%LOCALAPPDATA%\Packages\Microsoft.Office.Desktop_8wekyb3d8bbwe\SystemAppData\Helium\User.dat`).
 * That copy has its own `16.0\WEF` key, which hides the real one: a value that
 * `reg add` writes under `WEF\Developer` never reaches PowerPoint or Excel.
 * DATUM therefore reads and changes the value from a process inside Office's
 * package, started with PowerShell's `Invoke-CommandInDesktopPackage`.
 */
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join, relative } from 'node:path';

const PACKAGE = 'Microsoft.Office.Desktop';
const FAMILY = `${PACKAGE}_8wekyb3d8bbwe`;

/** What the Store version of Office sees of DATUM. */
export interface StoreOffice {
  version: string;
  /** The add-in file Office's own copy of the settings names, or null when DATUM isn't registered there. */
  manifest: string | null;
  /** Why DATUM could not reach Office's settings (then `manifest` is unknown). */
  error?: string;
}

/** What to do with the registry value inside Office's package. */
export interface StoreRequest {
  action: 'query' | 'add' | 'remove';
  /** The value, e.g. `HKCU\Software\Microsoft\Office\16.0\WEF\Developer\<add-in id>`. */
  value: string;
  /** The add-in file to register (`add` only). */
  manifest?: string;
  /** Folder for the helper script and its answer (DATUM's app folder, under %LOCALAPPDATA%). */
  dir: string;
}

/** A JScript string literal in plain ASCII, so Windows Script Host reads it right in any code page. */
const jsString = (s: string) => JSON.stringify(s).replace(/[\u007f-\uffff]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, '0')}`);

/**
 * Reads, adds or removes DATUM's registration as the Store version of Office
 * sees it. Takes a few seconds: PowerShell starts a script in Office's package.
 *
 * Args:
 *   req: The action, the registry value and where to put the helper script.
 *
 * Returns:
 *   The value Office sees after the action, or null when the Store version is
 *   not installed for this user (and on other platforms).
 */
export async function storeOffice(req: StoreRequest): Promise<StoreOffice | null> {
  const local = process.env.LOCALAPPDATA;
  // Windows creates this folder when the package is installed for the user;
  // checking it first spares everyone else a slow PowerShell start.
  if (process.platform !== 'win32' || !local || !existsSync(join(local, 'Packages', FAMILY))) return null;

  const script = join(req.dir, 'office-store.js');
  const answer = join(req.dir, 'office-store.txt');
  // A packaged process's AppData writes may be redirected into the package.
  const answers = [answer, join(local, 'Packages', FAMILY, 'LocalCache', 'Local', relative(local, answer))];
  answers.forEach((f) => rmSync(f, { force: true }));
  mkdirSync(req.dir, { recursive: true });
  writeFileSync(
    script,
    [
      '// Changes DATUM\'s add-in registration in the Microsoft Store Office\'s own settings. Created by "datum install".',
      "var shell = new ActiveXObject('WScript.Shell'), fso = new ActiveXObject('Scripting.FileSystemObject');",
      `var value = ${jsString(req.value)}, out;`,
      'try {',
      req.action === 'add' ? `  shell.RegWrite(value, ${jsString(req.manifest ?? '')}, 'REG_SZ');` : '',
      req.action === 'remove' ? '  try { shell.RegDelete(value); } catch (e) {}' : '',
      "  try { out = 'value:' + shell.RegRead(value); } catch (e) { out = 'value:'; }",
      "} catch (e) { out = 'error:' + e.message; }",
      `var f = fso.CreateTextFile(${jsString(`${answer}.tmp`)}, true, true); f.Write(out); f.Close();`,
      `fso.MoveFile(${jsString(`${answer}.tmp`)}, ${jsString(answer)});`,
      '',
    ].join('\n'),
  );

  const ps = [
    "$ProgressPreference = 'SilentlyContinue'",
    '[Console]::OutputEncoding = [Text.Encoding]::UTF8',
    `$p = Get-AppxPackage -Name '${PACKAGE}' | Select-Object -First 1`,
    'if (-not $p) { exit 0 }',
    '$p.Version.ToString()',
    'try {',
    '  $app = @((Get-AppxPackageManifest $p).Package.Applications.Application)[0].Id',
    // -PreventBreakaway keeps the script host inside the package, where the registry is Office's.
    `  Invoke-CommandInDesktopPackage -PackageFamilyName $p.PackageFamilyName -AppId $app -Command "$env:SystemRoot\\System32\\wscript.exe" -Args '//B //Nologo "${script.replaceAll("'", "''")}"' -PreventBreakaway -ErrorAction Stop`,
    '} catch { $_.Exception.Message; exit 1 }',
  ].join('\n');
  try {
    const r = spawnSync('powershell', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(ps, 'utf16le').toString('base64')], { encoding: 'utf8', windowsHide: true });
    const [version = '', ...rest] = (r.stdout ?? '').trim().split(/\r?\n/);
    if (!version) return null;
    if (r.status !== 0) return { version, manifest: null, error: rest.join(' ').trim() || `PowerShell exit ${r.status}` };

    // The script runs on its own; its answer usually arrives within a second or two.
    for (let i = 0; i < 300; i++) {
      const hit = answers.find((f) => existsSync(f));
      if (hit) {
        const text = readFileSync(hit, 'utf16le').replace(/^\uFEFF/, '');
        rmSync(hit, { force: true });
        return text.startsWith('error:') ? { version, manifest: null, error: text.slice(6) } : { version, manifest: text.slice(6) || null };
      }
      await new Promise((resolve) => setTimeout(resolve, 100));
    }
    return { version, manifest: null, error: 'Office did not answer within 30 seconds' };
  } finally {
    rmSync(script, { force: true });
  }
}
