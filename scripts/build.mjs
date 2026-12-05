/**
 * Builds the CLI (dist/cli.js), the add-in (dist/addin/) and the DATUM Desktop
 * package (dist/desktop/, zipped as dist/addin/datum-desktop.zip next to the
 * one-line installers install.ps1 and install.sh, so the web site serves them).
 *
 * Usage:
 *   node scripts/build.mjs [--watch] [--serve] [--base-url URL] [--download-url URL] [--theme FILE]
 *
 * --base-url  Where the add-in will be hosted (default https://localhost:3000/).
 *             Also read from the DATUM_BASE_URL environment variable.
 * --download-url  Where the installers and the install page get datum-desktop.zip
 *             (default: next to them, <base-url>datum-desktop.zip). DATUM's own
 *             site points at the GitHub release, which counts downloads.
 *             Also read from DATUM_DOWNLOAD_URL.
 * --theme     Company default theme baked into the add-in (default themes/default.json).
 * --serve     Serve dist/addin on https://localhost:3000 using Office dev certificates.
 * --watch     Rebuild on changes.
 */
import { cpSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:https';
import { createServer as createHttpServer } from 'node:http';
import { homedir } from 'node:os';
import { extname, join, normalize } from 'node:path';
import { parseArgs } from 'node:util';
import * as esbuild from 'esbuild';
import { zipSync } from 'fflate';
import { writeRibbonIcons } from './icons.mjs';

const { values: opt } = parseArgs({
  options: {
    watch: { type: 'boolean' },
    serve: { type: 'boolean' },
    'base-url': { type: 'string' },
    'download-url': { type: 'string' },
    theme: { type: 'string', default: 'themes/default.json' },
  },
});
const PORT = 3000;
const base = (opt['base-url'] ?? process.env.DATUM_BASE_URL ?? `https://localhost:${PORT}/`).replace(/\/?$/, '/');
const download = opt['download-url'] ?? process.env.DATUM_DOWNLOAD_URL ?? `${base}datum-desktop.zip`;
const { version } = JSON.parse(readFileSync('package.json', 'utf8'));
const define = { __VERSION__: JSON.stringify(version) };
const out = 'dist/addin';

let iconsDone = false;

/** Copies static add-in files, draws the ribbon icons and renders the manifest for `base`. */
function copyStatic() {
  mkdirSync(out, { recursive: true });
  for (const f of ['taskpane.html', 'taskpane.css']) cpSync(`src/addin/${f}`, `${out}/${f}`);
  cpSync('src/addin/assets', `${out}/assets`, { recursive: true });
  if (!iconsDone) writeRibbonIcons(`${out}/assets/ribbon`);
  iconsDone = true;
  cpSync(opt.theme, `${out}/theme.json`);
  for (const f of ['index.html', 'manifest.xml']) writeFileSync(`${out}/${f}`, render(readFileSync(`src/addin/${f}`, 'utf8')));
  // For search engines: the install page is the site's one page.
  writeFileSync(`${out}/robots.txt`, `User-agent: *
Allow: /
Sitemap: ${base}sitemap.xml
`);
  writeFileSync(`${out}/sitemap.xml`, `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9"><url><loc>${base}</loc><lastmod>${new Date().toISOString().slice(0, 10)}</lastmod></url></urlset>
`);
}

/** Fills in where the add-in is hosted and the version. */
function render(text) {
  return text.replaceAll('{ZIP}', download).replaceAll('{BASE}', base).replaceAll('{VERSION}', version);
}

const cli = {
  entryPoints: ['src/cli/main.ts'],
  outfile: 'dist/cli.js',
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node20',
  define,
  // xmldom is CommonJS; give the ESM bundle a `require` for it.
  banner: { js: "import { createRequire as __cr } from 'node:module'; const require = __cr(import.meta.url);" },
};
const addin = {
  entryPoints: ['src/addin/app.ts'],
  outfile: `${out}/taskpane.js`,
  bundle: true,
  platform: 'browser',
  format: 'esm',
  target: 'es2022',
  minify: true,
  sourcemap: true,
  define,
  // Browsers have a native DOMParser; the Node fallback is never loaded.
  external: ['@xmldom/xmldom'],
  plugins: [{ name: 'static', setup: (b) => b.onEnd(copyStatic) }],
};

if (opt.watch) {
  await (await esbuild.context(cli)).watch();
  await (await esbuild.context(addin)).watch();
} else {
  await esbuild.build(cli);
  await esbuild.build(addin);
  packageDesktop();
}
console.log(`Built dist/cli.js, ${out}/ (manifest for ${base}) and dist/desktop/`);

/**
 * Assembles DATUM Desktop: the CLI as datum.mjs, the task pane, the manifest
 * template and the install scripts; zips it for download.
 */
function packageDesktop() {
  const dir = 'dist/desktop';
  rmSync(dir, { recursive: true, force: true });
  mkdirSync(dir, { recursive: true });
  cpSync('dist/cli.js', `${dir}/datum.mjs`);
  cpSync(out, `${dir}/addin`, { recursive: true, filter: (src) => !/(manifest\.xml|\.zip|install\.(ps1|sh)|\.map)$/.test(src) });
  cpSync('src/addin/manifest.xml', `${dir}/addin/manifest.template.xml`);
  for (const f of readdirSync('scripts/desktop')) {
    let text = render(readFileSync(`scripts/desktop/${f}`, 'utf8'));
    // Windows scripts with Windows line endings.
    if (/\.(cmd|ps1)$/.test(f)) text = text.replace(/\r?\n/g, '\r\n');
    writeFileSync(`${dir}/${f}`, text);
  }
  const files = {};
  const walk = (rel) => {
    for (const name of readdirSync(`${dir}/${rel}`)) {
      const path = rel ? `${rel}/${name}` : name;
      if (statSync(`${dir}/${path}`).isDirectory()) walk(path);
      // Unix permissions, so install.command and install.sh stay executable.
      else files[path] = [readFileSync(`${dir}/${path}`), { os: 3, attrs: (/\.(sh|command)$/.test(name) ? 0o100755 : 0o100644) * 65536 }];
    }
  };
  walk('');
  writeFileSync(`${out}/datum-desktop.zip`, zipSync(files, { level: 9 }));
  for (const f of ['install.ps1', 'install.sh']) cpSync(`${dir}/${f}`, `${out}/${f}`);
}

if (opt.serve) serve();

/** Serves the add-in over HTTPS with Office dev certificates (HTTP fallback). */
function serve() {
  const certDir = join(homedir(), '.office-addin-dev-certs');
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.woff2': 'font/woff2', '.txt': 'text/plain', '.xml': 'application/xml', '.map': 'application/json' };
  const handler = (req, res) => {
    const path = normalize(decodeURIComponent(new URL(req.url, 'http://x').pathname)).replace(/^([/\\])+/, '');
    const file = join(out, path || 'taskpane.html');
    if (!file.startsWith(normalize(out)) || !existsSync(file)) {
      res.writeHead(404).end('Not found');
      return;
    }
    res.writeHead(200, { 'Content-Type': types[extname(file)] ?? 'application/octet-stream', 'Cache-Control': 'no-store' });
    res.end(readFileSync(file));
  };
  if (existsSync(join(certDir, 'localhost.crt'))) {
    const tls = { cert: readFileSync(join(certDir, 'localhost.crt')), key: readFileSync(join(certDir, 'localhost.key')) };
    createServer(tls, handler).listen(PORT, 'localhost');
    console.log(`Serving https://localhost:${PORT}/  -  sideload ${out}/manifest.xml in PowerPoint`);
  } else {
    createHttpServer(handler).listen(PORT, 'localhost');
    console.log(`Serving http://localhost:${PORT}/ (playground only).`);
    console.log('For PowerPoint, install trusted dev certificates once: npx office-addin-dev-certs install');
  }
}
