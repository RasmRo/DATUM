/**
 * Installs DATUM Desktop for the current user, like think-cell's per-user
 * installer: no admin rights, nothing outside the user profile.
 *
 * `datum install`:
 *   1. creates a certificate for https://localhost and asks the OS to trust it
 *      (Windows and macOS show a confirmation dialog);
 *   2. registers the add-in with PowerPoint and Excel (Windows: the WEF
 *      Developer registry key, and for the Microsoft Store version of Office
 *      also its own copy of that key; macOS: the Office "wef" folders);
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
import { newAgentKey, removeAgentKey, writeAgentKey } from './agent.ts';
import { type AgentSetup, agentsWithDatum, registerAgents, unregisterAgents } from './agent-apps.ts';
import { type CertPair, createCert, needsRenewal, thumbprint } from './cert.ts';
import { DESKTOP_ID, renderManifest } from './manifest.ts';
import { type StoreOffice, type StoreRequest, storeOffice } from './office-store.ts';
import { appDir } from './paths.ts';
import { DEFAULT_PORT, startServer } from './server.ts';

export { appDir, DEFAULT_PORT };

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
function trust(log: (s: string) => void): void {
  const file = certFiles().cert;
  if (isWin) {
    log('Windows asks you to confirm the DATUM certificate: click Yes.');
    spawnSync('certutil', ['-user', '-addstore', 'Root', file], { stdio: 'ignore' });
  } else if (isMac) {
    log('macOS asks for your password to trust the DATUM certificate.');
    const keychain = join(homedir(), 'Library', 'Keychains', 'login.keychain-db');
    spawnSync('security', ['add-trusted-cert', '-r', 'trustRoot', '-p', 'ssl', '-k', keychain, file], { stdio: 'inherit' });
  } else {
    log(`Trust ${file} in your browser to use the task pane (Linux has no system-wide step).`);
  }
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

/** DATUM's value in the Microsoft Store Office's own copy of the WEF Developer key (Windows). */
const inStoreOffice = (action: StoreRequest['action'], manifest?: string) => storeOffice({ action, value: `${WEF_KEY}\\${DESKTOP_ID}`, manifest, dir: appDir() });

/**
 * Registers the add-in with PowerPoint and Excel.
 *
 * Returns:
 *   The apps it was registered with.
 */
async function register(manifest: string, log: (s: string) => void): Promise<string[]> {
  if (isWin) {
    execFileSync('reg', ['add', WEF_KEY, '/v', DESKTOP_ID, '/t', 'REG_SZ', '/d', manifest, '/f'], { stdio: 'ignore' });
    // The Microsoft Store version doesn't see the key above: register there too.
    const store = await inStoreOffice('add', manifest);
    if (store?.error) log(`Could not add DATUM to the Microsoft Store version of Office: ${store.error}`);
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

async function unregister(): Promise<void> {
  if (isWin) {
    spawnSync('reg', ['delete', WEF_KEY, '/v', DESKTOP_ID, '/f'], { stdio: 'ignore' });
    await inStoreOffice('remove');
  }
  if (isMac) APPS.forEach((a) => rmSync(macPaths(a.id).file, { force: true }));
}

/** Whether the Microsoft Store version of Office is known to lack DATUM. */
const storeLacksDatum = (store: StoreOffice | null) => Boolean(store && !store.error && !store.manifest);

/** The apps the add-in is registered with. */
function registered(store: StoreOffice | null): string[] {
  if (isWin) return registryFile() && !storeLacksDatum(store) ? APPS.map((a) => a.name) : [];
  if (isMac) return APPS.filter((a) => existsSync(macPaths(a.id).file)).map((a) => a.name);
  return [];
}

/** The add-in file named in the WEF Developer key (Windows). */
function registryFile(): string | undefined {
  const r = spawnSync('reg', ['query', WEF_KEY, '/v', DESKTOP_ID], { encoding: 'utf8' });
  return r.status === 0 ? /REG_SZ\s+(.+?)\s*$/m.exec(r.stdout)?.[1] : undefined;
}

/** The add-in files Office reads: the ones in the registry (Windows, also the Store version's own copy), the copies in the apps (macOS). */
function addinFiles(store: StoreOffice | null): string[] {
  if (isWin) return [...new Set([registryFile(), store?.manifest].filter((p): p is string => Boolean(p)))];
  return isMac ? APPS.map((a) => macPaths(a.id).file).filter((f) => existsSync(f)) : [];
}

/** The add-in file this version of DATUM writes. */
function addinXml(port: number, version: string): string {
  return renderManifest(readFileSync(findPackage().template, 'utf8'), `https://localhost:${port}/`, version, DESKTOP_ID);
}

/** The desktop Office on this PC (Windows). */
export interface Office {
  /** `click-to-run`: installed from microsoft365.com; `store`: Microsoft Store version; `other`: e.g. a volume-licence (MSI) install. */
  kind: 'click-to-run' | 'store' | 'other';
  version?: string;
  /** Where PowerPoint is (`other` only). */
  path?: string;
}

/**
 * Finds out how Office is installed (Windows), or null when there's no desktop PowerPoint.
 *
 * Args:
 *   store: The Microsoft Store version, if `storeOffice` found it.
 */
function findOffice(store: StoreOffice | null): Office | null {
  if (!isWin) return null;
  const query = (key: string, value?: string) => {
    const r = spawnSync('reg', ['query', key, ...(value ? ['/v', value] : ['/ve'])], { encoding: 'utf8' });
    return r.status === 0 ? /REG_(?:EXPAND_)?SZ\s+(.+?)\s*$/m.exec(r.stdout)?.[1] : undefined;
  };
  const version = query('HKLM\\SOFTWARE\\Microsoft\\Office\\ClickToRun\\Configuration', 'VersionToReport');
  if (version) return { kind: 'click-to-run', version };
  if (store) return { kind: 'store', version: store.version };
  const path = query('HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\powerpnt.exe');
  return path ? { kind: 'other', path } : null;
}

/** Office add-in policies set by an organisation (Windows), as "name = value". */
function addinPolicies(): string[] {
  if (!isWin) return [];
  return ['HKCU', 'HKLM'].flatMap((hive) => {
    const r = spawnSync('reg', ['query', `${hive}\\Software\\Policies\\Microsoft\\Office\\16.0\\WEF`, '/s'], { encoding: 'utf8' });
    return r.status === 0 ? [...r.stdout.matchAll(/^ {4}(.+?) {4}REG_\w+ {4}(.*)$/gm)].map((m) => `${m[1]} = ${m[2].trim()}`) : [];
  });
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
export async function install(opts: InstallOptions): Promise<Status & { next: string }> {
  const port = opts.port ?? DEFAULT_PORT;
  const pkg = findPackage();
  mkdirSync(appDir(), { recursive: true });
  if (opts.theme) copyFileSync(opts.theme, join(pkg.root, 'theme.json'));

  const cert = ensureCert();
  if (cert.fresh || !trusted()) {
    if (cert.old && cert.old !== cert.pair.cert) untrust(cert.old);
    trust(opts.log);
  }

  const manifest = join(appDir(), 'manifest.xml');
  writeFileSync(manifest, addinXml(port, opts.version));
  await register(manifest, opts.log);

  await stop(port);
  enableAutostart(pkg.script, port);
  start(pkg.script, port);
  for (let i = 0; i < 50 && !(await running(port)); i++) await sleep(200);
  // AI agents (Copilot in VS Code, Claude Desktop) get DATUM's tools.
  const agents = registerAgents(process.execPath, [pkg.script, 'mcp']);

  return {
    ...(await status(port, opts.version, agents)),
    next:
      isWin || isMac
        ? 'Restart PowerPoint and Excel: DATUM has its own DATUM tab. If it is not there, choose Home › Add-ins and pick DATUM under Developer Add-ins (once per app).'
        : `Office desktop is not available on Linux; open https://localhost:${port}/ in a browser.`,
  };
}

/** Stops DATUM Desktop and removes everything `install` set up (except the program folder). */
export async function uninstall(port = DEFAULT_PORT): Promise<{ removed: boolean; folder: string; note: string }> {
  await stop(port);
  disableAutostart();
  await unregister();
  unregisterAgents();
  const f = certFiles();
  if (existsSync(f.cert)) untrust(readFileSync(f.cert, 'utf8'));
  rmSync(dirname(f.cert), { recursive: true, force: true });
  rmSync(join(appDir(), 'manifest.xml'), { force: true });
  return { removed: true, folder: appDir(), note: `DATUM Desktop removed. Restart PowerPoint and Excel. You can delete ${appDir()}.` };
}

/** One line of the status checklist. */
export interface Check {
  /** `problem`: DATUM won't work until it is fixed; `warning`: it may not. */
  level: 'ok' | 'warning' | 'problem';
  text: string;
}

/** What `status` reports. */
export interface Status {
  folder: string;
  running: string;
  url: string;
  certificate: { file: string; trusted: boolean | null; renewSoon: boolean } | 'missing';
  registeredWith: string[];
  addinFiles: string[];
  startsAtSignIn: boolean;
  office: Office | null;
  policies: string[];
  /** Everything above as a checklist, each problem with its fix. */
  checks: Check[];
}

/**
 * Reports what is installed and running, as data and as a checklist.
 *
 * Args:
 *   port: Port DATUM Desktop was installed with.
 *   version: Version of this DATUM, to spot an outdated add-in file.
 *   agents: What the installer just did for AI agents, if it ran.
 *
 * Returns:
 *   The status, with `checks` naming each problem and its fix.
 */
export async function status(port = DEFAULT_PORT, version = 'dev', agents?: AgentSetup[]): Promise<Status> {
  const f = certFiles();
  const up = await running(port);
  const cert = existsSync(f.cert) ? trusted() : false;
  const store = await inStoreOffice('query');
  const apps = registered(store);
  const files = addinFiles(store);
  let expected: string | null = null;
  try {
    expected = addinXml(port, version);
  } catch {
    // No task pane next to this program (source checkout not built): skip the comparison.
  }
  const current = files.length > 0 && files.every((p) => existsSync(p) && (expected === null || readFileSync(p, 'utf8') === expected));
  const autostart = isWin ? spawnSync('reg', ['query', RUN_KEY, '/v', 'DATUM Desktop'], { stdio: 'ignore' }).status === 0 : isMac && existsSync(plistPath());
  const office = findOffice(store);
  const policies = addinPolicies();

  const checks: Check[] = [];
  const check = (ok: boolean, good: string, bad: string, level: Check['level'] = 'problem') => checks.push(ok ? { level: 'ok', text: good } : { level, text: bad });
  check(Boolean(up), `DATUM Desktop ${up?.version} is running on https://localhost:${port}/.`, `DATUM Desktop is not running (log: ${join(appDir(), 'datum.log')}). Run the installer again.`);
  if (isWin || isMac) {
    check(cert === true, 'The certificate for https://localhost is trusted.', 'The certificate for https://localhost is not trusted. Run the installer again and confirm the security prompt.');
    const missing = APPS.filter((a) => !apps.includes(a.name)).map((a) => a.name);
    check(
      current && !missing.length,
      'The add-in is registered with PowerPoint and Excel.',
      storeLacksDatum(store)
        ? 'The add-in is not registered in the Microsoft Store version of Office, which keeps its own copy of the Office settings. Run the installer again.'
        : !apps.length
          ? 'The add-in is not registered with PowerPoint and Excel. Run the installer again.'
          : !current
            ? 'The add-in file Office reads is missing or out of date. Run the installer again.'
            : `${missing.join(' and ')} has no DATUM yet: open it once, then run the installer again.`,
    );
    check(autostart, 'DATUM Desktop starts when you sign in.', 'DATUM Desktop does not start when you sign in. Run the installer again.');
  }
  if (isWin) {
    if (office?.kind === 'click-to-run') checks.push({ level: 'ok', text: `Microsoft 365 / Office ${office.version} is installed.` });
    else if (office?.kind === 'store' && store?.error) checks.push({ level: 'warning', text: `Office is the Microsoft Store version (${office.version}), which keeps its own copy of the Office settings, and DATUM could not check them: ${store.error}` });
    else if (office?.kind === 'store') checks.push({ level: 'ok', text: `Office is the Microsoft Store version (${office.version}).` });
    else if (office) checks.push({ level: 'warning', text: `PowerPoint is at ${office.path}, but Microsoft 365 was not found. DATUM needs Microsoft 365 or Office 2021 or later.` });
    else checks.push({ level: 'warning', text: 'No desktop PowerPoint found. For PowerPoint in the browser, see "Without installing anything" in the user guide.' });
    if (policies.length) checks.push({ level: 'warning', text: `Your organisation sets Office add-in policies (${policies.join(', ')}). If DATUM does not show up, ask IT to allow sideloaded add-ins.` });
  }
  for (const a of agents ?? []) if (!a.done) checks.push({ level: 'warning', text: a.note! });
  const withDatum = agentsWithDatum();
  if (withDatum.length) checks.push({ level: 'ok', text: `AI agents can work on your charts in ${withDatum.join(' and ')} (restart them once).` });

  return {
    folder: appDir(),
    running: up ? `yes (version ${up.version}, process ${up.pid})` : 'no',
    url: `https://localhost:${port}/`,
    certificate: existsSync(f.cert) ? { file: f.cert, trusted: cert, renewSoon: needsRenewal(readFileSync(f.cert, 'utf8')) } : 'missing',
    registeredWith: apps,
    addinFiles: files,
    startsAtSignIn: autostart,
    office,
    policies,
    checks,
  };
}

/**
 * Formats the checklist for a person at a terminal.
 *
 * Args:
 *   s: Result of `status` or `install`.
 *
 * Returns:
 *   One line per check ("OK", "NOTE" or "FIX"), then the next step if any.
 */
export function checklist(s: Status & { next?: string }): string {
  const tag = { ok: 'OK  ', warning: 'NOTE', problem: 'FIX ' };
  const lines = s.checks.map((c) => `  ${tag[c.level]}  ${c.text}`);
  return [...lines, ...(s.next ? ['', s.next] : [])].join('\n');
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
  const agentKey = newAgentKey();
  const server = await startServer({ port, root: pkg.root, tls: pair, version, manifest: readFileSync(pkg.template, 'utf8'), log, agentKey }).catch((e: NodeJS.ErrnoException) => {
    throw new Error(e.code === 'EADDRINUSE' ? `Port ${port} is in use (is DATUM Desktop already running?)` : e.message);
  });
  // Only once listening: a second DATUM Desktop that failed to start must not replace the key.
  writeAgentKey(port, agentKey);
  const quit = () => {
    removeAgentKey();
    void server.close().then(() => process.exit(0));
  };
  process.on('SIGINT', quit);
  process.on('SIGTERM', quit);
}
