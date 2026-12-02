/**
 * Builds the CLI (dist/cli.js) and the PowerPoint add-in (dist/addin/).
 *
 * Usage:
 *   node scripts/build.mjs [--watch] [--serve] [--base-url URL] [--theme FILE]
 *
 * --base-url  Where the add-in will be hosted (default https://localhost:3000/).
 *             Also read from the DATUM_BASE_URL environment variable.
 * --theme     Company default theme baked into the add-in (default themes/default.json).
 * --serve     Serve dist/addin on https://localhost:3000 using Office dev certificates.
 * --watch     Rebuild on changes.
 */
import { cpSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:https';
import { createServer as createHttpServer } from 'node:http';
import { homedir } from 'node:os';
import { extname, join, normalize } from 'node:path';
import { parseArgs } from 'node:util';
import * as esbuild from 'esbuild';

const { values: opt } = parseArgs({
  options: {
    watch: { type: 'boolean' },
    serve: { type: 'boolean' },
    'base-url': { type: 'string' },
    theme: { type: 'string', default: 'themes/default.json' },
  },
});
const PORT = 3000;
const base = (opt['base-url'] ?? process.env.DATUM_BASE_URL ?? `https://localhost:${PORT}/`).replace(/\/?$/, '/');
const { version } = JSON.parse(readFileSync('package.json', 'utf8'));
const define = { __VERSION__: JSON.stringify(version) };
const out = 'dist/addin';

/** Copies static add-in files and renders the manifest for `base`. */
function copyStatic() {
  mkdirSync(out, { recursive: true });
  for (const f of ['index.html', 'taskpane.html', 'taskpane.css']) cpSync(`src/addin/${f}`, `${out}/${f}`);
  cpSync('src/addin/assets', `${out}/assets`, { recursive: true });
  cpSync(opt.theme, `${out}/theme.json`);
  const manifest = readFileSync('src/addin/manifest.xml', 'utf8').replaceAll('{BASE}', base).replaceAll('{VERSION}', version);
  writeFileSync(`${out}/manifest.xml`, manifest);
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
}
console.log(`Built dist/cli.js and ${out}/ (manifest for ${base})`);

if (opt.serve) serve();

/** Serves the add-in over HTTPS with Office dev certificates (HTTP fallback). */
function serve() {
  const certDir = join(homedir(), '.office-addin-dev-certs');
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.xml': 'application/xml', '.map': 'application/json' };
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
