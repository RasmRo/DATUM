/**
 * Installs DATUM Desktop for the current user, like think-cell's per-user
 * installer: no admin rights, nothing outside the user profile.
 *
 * `datum install`:
 *   1. creates a certificate for https://localhost and asks the OS to trust it
 *      (Windows and macOS show a confirmation dialog);
 *   2. registers the add-in with PowerPoint and Excel (Windows: the WEF
 *      Developer registry key; macOS: the Office "wef" folders);
 *   3. starts DATUM Desktop now and at every sign-in (Windows: Run key with a
 *      windowless launcher; macOS: a LaunchAgent).
 * `datum uninstall` reverses all of it.
 */
import { execFileSync, spawn, spawnSync } from 'node:child_process';
import { appendFileSync, copyFileSync, existsSync, mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { get } from 'node:https';
import { homedir, tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { type CertPair, createCert, needsRenewal, thumbprint } from './cert.ts';
import { DESKTOP_ID, renderManifest } from './manifest.ts';
import { DEFAULT_PORT, startServer } from './server.ts';

export { DEFAULT_PORT };

const LABEL = 'io.github.rasmro.datum';
const RUN_KEY = 'HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run';
const WEF_KEY = 'HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer';
/** Office apps DATUM adds itself to (id: the macOS bundle id). */
const APPS = [
  { id: 'com.microsoft.Powerpoint', name: 'PowerPoint' },
  { id: 'com.microsoft.Excel', name: 'Excel' },
];
const isWin = process.platform === 'win32';
const isMac = process.platform === 'darwin';

/** Where DATUM Desktop keeps its certificate, manifest and log. */
export function appDir(): string {
  if (isWin) return join(process.env.LOCALAPPDATA ?? join(homedir(), 'AppData', 'Local'), 'DATUM');
  if (isMac) return join(homedir(), 'Library', 'Application Support', 'DATUM');
  return join(process.env.XDG_DATA_HOME ?? join(homedir(), '.local', 'share'), 'datum');
}

/** The running program's files: the script, the task pane and the manifest template. */
export interface Package {
  script: string;
  root: string;
  template: string;
}

/**
 * Finds the task pane files: next to the bundle (installed package), or in
 * dist/ and src/ when run from a source checkout.
 */
export function findPackage(): Package {
  const script = resolve(process.argv[1] ?? fileURLToPath(import.meta.url));
  const here = dirname(script);
  const first = (paths: string[], what: string) => {
    const hit = paths.find((p) => existsSync(p));
    if (!hit) throw new Error(`Can't find ${what}. Run "npm run build" first.`);
    return hit;
  };
  const root = first([join(here, 'addin'), join(here, '..', 'dist', 'addin'), join(here, '..', '..', 'dist', 'addin')], 'the task pane (addin folder)');
  const template = first(
    [join(root, 'manifest.template.xml'), join(here, '..', 'src', 'addin', 'manifest.xml'), join(here, '..', '..', 'src', 'addin', 'manifest.xml')],
    'the manifest template',
  );
  return { script, root, template };
}

// ----------------------------------------------------------- certificate

const certFiles = () => ({ cert: join(appDir(), 'cert', 'localhost.crt'), key: join(appDir(), 'cert', 'localhost.key') });

/** Loads the certificate, creating a new one when missing or about to expire. */
export function ensureCert(): { pair: CertPair; fresh: boolean; old?: string } {
  const f = certFiles();
  const old = existsSync(f.cert) ? readFileSync(f.cert, 'utf8') : undefined;
  if (old && existsSync(f.key) && !needsRenewal(old)) return { pair: { cert: old, key: readFileSync(f.key, 'utf8') }, fresh: false };
  const pair = createCert();
  mkdirSync(dirname(f.cert), { recursive: true });
  writeFileSync(f.cert, pair.cert);
  writeFileSync(f.key, pair.key, { mode: 0o600 });
  return { pair, fresh: true, old };
}

/** Asks the OS to trust the certificate (shows a confirmation dialog). */
function trust(pem: string, log: (s: string) => void): boolean {
  const file = certFiles().cert;
  if (isWin) {
    log('Windows asks you to confirm the DATUM certificate: click Yes.');
    return spawnSync('certutil', ['-user', '-addstore', 'Root', file], { stdio: 'ignore' }).status === 0;
  }
  if (isMac) {
    log('macOS asks for your password to trust the DATUM certificate.');
    const keychain = join(homedir(), 'Library', 'Keychains', 'login.keychain-db');
    return spawnSync('security', ['add-trusted-cert', '-r', 'trustRoot', '-p', 'ssl', '-k', keychain, file], { stdio: 'inherit' }).status === 0;
  }
  log(`Trust ${file} in your browser to use the task pane (Linux has no system-wide step).`);
  return pem.length > 0;
}

/** Removes a certificate from the trusted list. */
function untrust(pem: string): void {
  if (isWin) spawnSync('certutil', ['-user', '-delstore', 'Root', thumbprint(pem)], { stdio: 'ignore' });
  if (isMac) {
    const tmp = join(tmpdir(), `datum-old-${process.pid}.crt`);
    writeFileSync(tmp, pem);
    spawnSync('security', ['remove-trusted-cert', tmp], { stdio: 'ignore' });
    spawnSync('security', ['delete-certificate', '-Z', thumbprint(pem), join(homedir(), 'Library', 'Keychains', 'login.keychain-db')], { stdio: 'ignore' });
    rmSync(tmp, { force: true });
  }
}

/** Whether the OS trusts the certificate for https://localhost. */
function trusted(): boolean | null {
  const file = certFiles().cert;
  if (!existsSync(file)) return false;
  if (isWin) return spawnSync('certutil', ['-user', '-verifystore', 'Root', thumbprint(readFileSync(file, 'utf8'))], { stdio: 'ignore' }).status === 0;
  if (isMac) return spawnSync('security', ['verify-cert', '-c', file, '-p', 'ssl', '-s', 'localhost'], { stdio: 'ignore' }).status === 0;
  return null;
}

// --------------------------------------------------- Office registration

/** The app's sandbox folder and where its add-in file goes (macOS). */
const macPaths = (id: string) => {
  const container = join(homedir(), 'Library', 'Containers', id);
  return { container, file: join(container, 'Data', 'Documents', 'wef', 'datum-desktop.manifest.xml') };
};

/**
 * Registers the add-in with PowerPoint and Excel.
 *
 * Returns:
 *   The apps it was registered with.
 */
function register(manifest: string, log: (s: string) => void): string[] {
  if (isWin) {
    execFileSync('reg', ['add', WEF_KEY, '/v', DESKTOP_ID, '/t', 'REG_SZ', '/d', manifest, '/f'], { stdio: 'ignore' });
    return APPS.map((a) => a.name);
  }
  if (!isMac) return [];
  const done: string[] = [];
  for (const app of APPS) {
    const { container, file } = macPaths(app.id);
    // macOS creates the folder the first time the app runs; never fake it.
    if (!existsSync(container)) {
      log(`${app.name} has not been opened on this Mac yet: open it once, then run the installer again.`);
      continue;
    }
    try {
      mkdirSync(dirname(file), { recursive: true });
      copyFileSync(manifest, file);
      done.push(app.name);
    } catch {
      log(`macOS did not allow adding DATUM to ${app.name}. Run the installer again and click Allow, or copy ${manifest} into ${dirname(file)} in Finder.`);
    }
  }
  return done;
}

function unregister(): void {
  if (isWin) spawnSync('reg', ['delete', WEF_KEY, '/v', DESKTOP_ID, '/f'], { stdio: 'ignore' });
  if (isMac) APPS.forEach((a) => rmSync(macPaths(a.id).file, { force: true }));
}

/** The apps the add-in is registered with. */
function registered(): string[] {
  if (isWin) return spawnSync('reg', ['query', WEF_KEY, '/v', DESKTOP_ID], { stdio: 'ignore' }).status === 0 ? APPS.map((a) => a.name) : [];
  if (isMac) return APPS.filter((a) => existsSync(macPaths(a.id).file)).map((a) => a.name);
  return [];
}

// ------------------------------------------------------------- autostart

const plistPath = () => join(homedir(), 'Library', 'LaunchAgents', `${LABEL}.plist`);
const launcherPath = () => join(appDir(), 'datum-start.js');
const xml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Starts DATUM Desktop at sign-in, without a window. */
function enableAutostart(script: string, port: number): void {
  const args = [process.execPath, script, 'serve', ...(port === DEFAULT_PORT ? [] : ['--port', String(port)])];
  if (isWin) {
    // Windows Script Host starts the server hidden; a console program started
    // from the Run key would show a window.
    const command = args.map((a) => `"${a}"`).join(' ');
    writeFileSync(launcherPath(), `// Starts DATUM Desktop in the background. Created by "datum install".\nnew ActiveXObject('WScript.Shell').Run(${JSON.stringify(command)}, 0, false);\n`);
    execFileSync('reg', ['add', RUN_KEY, '/v', 'DATUM Desktop', '/t', 'REG_SZ', '/d', `wscript.exe //B //Nologo "${launcherPath()}"`, '/f'], { stdio: 'ignore' });
  }
  if (isMac) {
    const log = join(homedir(), 'Library', 'Logs', 'DATUM.log');
    const plist =
      `<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n` +
      `<plist version="1.0"><dict>\n  <key>Label</key><string>${LABEL}</string>\n` +
      `  <key>ProgramArguments</key><array>${args.map((a) => `<string>${xml(a)}</string>`).join('')}</array>\n` +
      `  <key>RunAtLoad</key><true/>\n  <key>KeepAlive</key><true/>\n` +
      `  <key>StandardOutPath</key><string>${xml(log)}</string>\n  <key>StandardErrorPath</key><string>${xml(log)}</string>\n</dict></plist>\n`;
    mkdirSync(dirname(plistPath()), { recursive: true });
    writeFileSync(plistPath(), plist);
  }
}

function disableAutostart(): void {
  if (isWin) {
    spawnSync('reg', ['delete', RUN_KEY, '/v', 'DATUM Desktop', '/f'], { stdio: 'ignore' });
    rmSync(launcherPath(), { force: true });
  }
  if (isMac) {
    launchctl('bootout');
    rmSync(plistPath(), { force: true });
  }
}

function launchctl(action: 'bootstrap' | 'bootout'): void {
  const uid = process.getuid?.() ?? 0;
  spawnSync('launchctl', action === 'bootstrap' ? ['bootstrap', `gui/${uid}`, plistPath()] : ['bootout', `gui/${uid}/${LABEL}`], { stdio: 'ignore' });
}

// -------------------------------------------------------- server control

/** Asks a running DATUM Desktop for its status. */
export function running(port: number): Promise<{ version: string; pid: number } | null> {
  return new Promise((resolve) => {
    const req = get({ host: '127.0.0.1', port, path: '/api/status', headers: { host: `localhost:${port}` }, rejectUnauthorized: false, timeout: 1500 }, (res) => {
      let body = '';
      res.on('data', (c) => (body += c));
      res.on('end', () => {
        try {
          const s = JSON.parse(body);
          resolve(s.app === 'DATUM Desktop' ? s : null);
        } catch {
          resolve(null);
        }
      });
    });
    req.on('error', () => resolve(null));
    req.on('timeout', () => req.destroy());
  });
}

async function stop(port: number): Promise<void> {
  if (isMac) launchctl('bootout');
  const s = await running(port);
  if (!s) return;
  try {
    process.kill(s.pid);
  } catch {
    // Already gone.
  }
  for (let i = 0; i < 30 && (await running(port)); i++) await sleep(100);
}

function start(script: string, port: number): void {
  if (isWin) spawn('wscript.exe', ['//B', '//Nologo', launcherPath()], { detached: true, stdio: 'ignore' }).unref();
  else if (isMac) launchctl('bootstrap');
  else spawn(process.execPath, [script, 'serve', '--port', String(port)], { detached: true, stdio: 'ignore' }).unref();
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

// ------------------------------------------------------------- commands

/** Options for `install`. */
export interface InstallOptions {
  port?: number;
  /** Company theme (JSON) to use as the default for new charts. */
  theme?: string;
  version: string;
  log: (line: string) => void;
}

/**
 * Installs and starts DATUM Desktop for the current user.
 *
 * Returns:
 *   What was set up, for the CLI to print.
 */
export async function install(opts: InstallOptions): Promise<Record<string, unknown>> {
  const port = opts.port ?? DEFAULT_PORT;
  const pkg = findPackage();
  mkdirSync(appDir(), { recursive: true });
  if (opts.theme) copyFileSync(opts.theme, join(pkg.root, 'theme.json'));

  const cert = ensureCert();
  let isTrusted = trusted();
  if (cert.fresh || !isTrusted) {
    if (cert.old && cert.old !== cert.pair.cert) untrust(cert.old);
    isTrusted = trust(cert.pair.cert, opts.log);
  }

  if (isWin || isMac) opts.log(!isTrusted ? 'Certificate NOT trusted: DATUM will not open in Office. Run the installer again and confirm.' : 'Certificate for https://localhost trusted.');

  const manifest = join(appDir(), 'manifest.xml');
  writeFileSync(manifest, renderManifest(readFileSync(pkg.template, 'utf8'), `https://localhost:${port}/`, opts.version, DESKTOP_ID));
  const apps = register(manifest, opts.log);
  if (apps.length) opts.log(`Add-in registered with ${apps.join(' and ')}.`);

  await stop(port);
  enableAutostart(pkg.script, port);
  start(pkg.script, port);
  let up = null;
  for (let i = 0; i < 50 && !(up = await running(port)); i++) await sleep(200);
  opts.log(up ? `DATUM Desktop is running on https://localhost:${port}/${isWin || isMac ? ' and starts when you sign in' : ''}.` : `DATUM Desktop did not start: see ${join(appDir(), 'datum.log')}.`);

  return {
    installed: appDir(),
    certificateTrusted: isTrusted,
    manifest,
    registeredWith: apps,
    running: Boolean(up),
    url: `https://localhost:${port}/`,
    next: isWin || isMac ? 'Restart PowerPoint and Excel, then open Home › DATUM › Charts.' : 'Linux: Office desktop is not available; use https://localhost:' + port + '/ in a browser.',
  };
}

/** Stops DATUM Desktop and removes everything `install` set up (except the program folder). */
export async function uninstall(port = DEFAULT_PORT): Promise<Record<string, unknown>> {
  await stop(port);
  disableAutostart();
  unregister();
  const f = certFiles();
  if (existsSync(f.cert)) untrust(readFileSync(f.cert, 'utf8'));
  rmSync(dirname(f.cert), { recursive: true, force: true });
  rmSync(join(appDir(), 'manifest.xml'), { force: true });
  return { removed: true, folder: appDir(), note: 'Restart PowerPoint and Excel. You can delete the folder above.' };
}

/** Reports what is installed and running, for troubleshooting. */
export async function status(port = DEFAULT_PORT): Promise<Record<string, unknown>> {
  const f = certFiles();
  const up = await running(port);
  return {
    folder: appDir(),
    running: up ? `yes (version ${up.version}, process ${up.pid})` : 'no',
    url: `https://localhost:${port}/`,
    certificate: existsSync(f.cert) ? { file: f.cert, trusted: trusted(), renewSoon: needsRenewal(readFileSync(f.cert, 'utf8')) } : 'missing',
    registeredWith: registered(),
    startsAtSignIn: isWin ? spawnSync('reg', ['query', RUN_KEY, '/v', 'DATUM Desktop'], { stdio: 'ignore' }).status === 0 : isMac ? existsSync(plistPath()) : false,
  };
}

/**
 * Runs DATUM Desktop in the foreground (what the sign-in launcher starts).
 *
 * Args:
 *   port: Port to listen on.
 *   version: Package version.
 */
export async function serve(port: number, version: string): Promise<void> {
  const pkg = findPackage();
  const { pair, fresh } = ensureCert();
  const logFile = join(appDir(), 'datum.log');
  const log = (line: string) => {
    const text = `${new Date().toISOString()} ${line}\n`;
    process.stdout.write(text);
    try {
      if (existsSync(logFile) && statSync(logFile).size > 1_000_000) writeFileSync(logFile, '');
      appendFileSync(logFile, text);
    } catch {
      // Logging is best effort.
    }
  };
  if (fresh) log('New certificate created; run "datum install" to trust it.');
  const server = await startServer({ port, root: pkg.root, tls: pair, version, manifest: readFileSync(pkg.template, 'utf8'), log }).catch((e: NodeJS.ErrnoException) => {
    throw new Error(e.code === 'EADDRINUSE' ? `Port ${port} is in use (is DATUM Desktop already running?)` : e.message);
  });
  const quit = () => void server.close().then(() => process.exit(0));
  process.on('SIGINT', quit);
  process.on('SIGTERM', quit);
}
