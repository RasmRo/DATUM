/**
 * DATUM Desktop: certificate, finding linked files, the link hub and the
 * HTTPS server's request checks.
 */
import assert from 'node:assert/strict';
import { X509Certificate } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { request } from 'node:https';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { linkKey, sameBook } from '../src/data/links.ts';
import { writeXlsx } from '../src/data/xlsx.ts';
import { createCert, needsRenewal } from '../src/desktop/cert.ts';
import { localPath, resolveSource } from '../src/desktop/paths.ts';
import type { DesktopEvent } from '../src/desktop/protocol.ts';
import { Hub } from '../src/desktop/hub.ts';
import { startServer } from '../src/desktop/server.ts';

const tmp = () => mkdtempSync(join(tmpdir(), 'datum-'));
const book = (rows: Array<Array<string | number>>) => writeXlsx([{ name: 'Data', rows }], { DATUM_c_1: { sheet: 'Data', range: `A1:${'ABCDEFG'[rows[0].length - 1]}${rows.length}` } });

test('certificate is valid for localhost only and not a CA', () => {
  const { cert } = createCert(new Date('2026-01-01T00:00:00Z'));
  const x = new X509Certificate(cert);
  assert.equal(x.checkHost('localhost'), 'localhost');
  assert.equal(x.checkIP('127.0.0.1'), '127.0.0.1');
  assert.equal(x.checkHost('example.com'), undefined);
  assert.equal(x.ca, false);
  assert.ok(x.verify(x.publicKey));
  assert.ok((Date.parse(x.validTo) - Date.parse(x.validFrom)) / 86_400_000 <= 825);
  assert.equal(needsRenewal(cert, new Date('2026-06-01')), false);
  assert.equal(needsRenewal(cert, new Date('2028-03-01')), true);
});

test('links match workbooks by key and by path or name', () => {
  assert.equal(linkKey({ name: 'DATUM_C_1' }), 'name:datum_c_1');
  assert.equal(linkKey({ sheet: 'Data', range: 'a1:c3' }), 'range:data!A1:C3');
  assert.ok(sameBook('C:\\Users\\me\\Sales.xlsx', 'c:/users/me/Sales.xlsx'));
  assert.ok(sameBook('Sales.xlsx', 'https://contoso.sharepoint.com/sites/x/Shared%20Documents/Sales.xlsx'));
  assert.ok(!sameBook('/a/Sales.xlsx', '/b/Sales.xlsx'));
});

test('linked files are found by path, next to the deck, or in a sync folder', () => {
  const dir = tmp();
  mkdirSync(join(dir, 'data'));
  mkdirSync(join(dir, 'OneDrive', 'Reports'), { recursive: true });
  writeFileSync(join(dir, 'data', 'a.xlsx'), 'x');
  writeFileSync(join(dir, 'b.xlsx'), 'x');
  writeFileSync(join(dir, 'OneDrive', 'Reports', 'c.xlsx'), 'x');
  const deck = join(dir, 'deck.pptx');
  const roots = [{ path: join(dir, 'OneDrive') }];
  assert.equal(resolveSource('data/a.xlsx', deck, roots), join(dir, 'data', 'a.xlsx'));
  assert.equal(resolveSource(join(dir, 'b.xlsx'), '', roots), join(dir, 'b.xlsx'));
  // Moved together: the absolute path is stale, but the file sits next to the deck.
  assert.equal(resolveSource('/elsewhere/b.xlsx', deck, roots), join(dir, 'b.xlsx'));
  assert.equal(resolveSource('https://d.docs.live.net/abc123/Reports/c.xlsx', '', roots), join(dir, 'OneDrive', 'Reports', 'c.xlsx'));
  // Windows records the URL of each synced library.
  const lib = [{ path: join(dir, 'OneDrive'), url: 'https://contoso.sharepoint.com/sites/Fin/Shared Documents/' }];
  assert.equal(localPath('https://contoso.sharepoint.com/sites/Fin/Shared%20Documents/Reports/c.xlsx', lib), join(dir, 'OneDrive', 'Reports', 'c.xlsx'));
  assert.equal(resolveSource('missing.xlsx', deck, roots), null);
});

test('hub relays live cells from Excel and saved files to PowerPoint', async () => {
  const dir = tmp();
  const file = join(dir, 'Sales.xlsx');
  writeFileSync(file, book([['', '2024', '2025'], ['EU', 1, 2]]));
  const hub = new Hub();
  const pp: DesktopEvent[] = [];
  const xl: DesktopEvent[] = [];
  hub.connect('p1', 'powerpoint', join(dir, 'deck.pptx'), (e) => pp.push(e));

  // Workbook closed: values come from the saved file.
  hub.interest('p1', [{ source: 'Sales.xlsx', name: 'DATUM_c_1' }]);
  const fromFile = pp.find((e) => e.type === 'data');
  assert.deepEqual(fromFile, { type: 'data', source: 'Sales.xlsx', key: 'name:datum_c_1', table: [[null, '2024', '2025'], ['EU', 1, 2]], live: false });
  assert.deepEqual(pp.find((e) => e.type === 'links'), { type: 'links', links: [{ source: 'Sales.xlsx', key: 'name:datum_c_1', path: file, live: false, error: undefined }] });

  // Workbook opens in Excel: it is told which cells to send, and they arrive live.
  hub.connect('x1', 'excel', file, (e) => xl.push(e));
  assert.deepEqual(xl.at(-1), { type: 'interest', cells: [{ key: 'name:datum_c_1', name: 'DATUM_c_1', sheet: undefined, range: undefined }] });
  assert.equal((pp.at(-1) as { links: Array<{ live: boolean }> }).links[0].live, true);
  hub.data('x1', [{ key: 'name:datum_c_1', table: [['', '2024', '2025'], ['EU', 1, 5]] }]);
  assert.deepEqual(pp.at(-1), { type: 'data', source: 'Sales.xlsx', key: 'name:datum_c_1', table: [['', '2024', '2025'], ['EU', 1, 5]], live: true });

  // Other workbooks' cells are ignored.
  hub.connect('x2', 'excel', join(dir, 'Other.xlsx'), () => undefined);
  const before = pp.length;
  hub.data('x2', [{ key: 'name:datum_c_1', table: [['', 'a'], ['b', 9]] }]);
  assert.equal(pp.length, before);

  // "Send to PowerPoint" goes to the window used last.
  hub.connect('p2', 'powerpoint', '', () => undefined);
  hub.active('p1');
  assert.ok(hub.send({ type: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }] }));
  assert.equal(pp.at(-1)?.type, 'insert');
  hub.close();
});

/** Makes an HTTPS request to the test server. */
function call(port: number, path: string, opts: { method?: string; headers?: Record<string, string>; body?: unknown } = {}): Promise<{ status: number; body: string }> {
  return new Promise((resolve, reject) => {
    const body = opts.body === undefined ? undefined : JSON.stringify(opts.body);
    const req = request(
      {
        host: '127.0.0.1',
        port,
        path,
        method: opts.method ?? 'GET',
        rejectUnauthorized: false,
        headers: { host: `localhost:${port}`, ...(body ? { 'content-type': 'application/json' } : {}), ...opts.headers },
      },
      (res) => {
        let text = '';
        res.on('data', (c) => (text += c));
        res.on('end', () => resolve({ status: res.statusCode ?? 0, body: text }));
      },
    );
    req.on('error', reject);
    req.end(body);
  });
}

test('server serves the pane and only answers its own pages', async () => {
  const root = tmp();
  writeFileSync(join(root, 'taskpane.html'), '<p>pane</p>');
  const port = 41000 + Math.floor(Math.random() * 2000);
  const opened: string[] = [];
  const server = await startServer({ port, root, tls: createCert(), version: '1.2.3', manifest: readFileSync('src/addin/manifest.xml', 'utf8'), open: (p) => opened.push(p) });
  try {
    assert.equal((await call(port, '/taskpane.html')).body, '<p>pane</p>');
    assert.equal((await call(port, '/../package.json')).status, 404);
    const manifest = (await call(port, '/manifest.xml')).body;
    assert.match(manifest, new RegExp(`https://localhost:${port}/taskpane.html`));
    assert.match(manifest, /<Version>1\.1\.2\.3<\/Version>/);

    assert.equal(JSON.parse((await call(port, '/api/status')).body).app, 'DATUM Desktop');
    // DNS rebinding, other web sites and cross-site requests are refused.
    assert.equal((await call(port, '/api/status', { headers: { host: 'evil.example:80' } })).status, 403);
    assert.equal((await call(port, '/api/status', { headers: { origin: 'https://evil.example' } })).status, 403);
    assert.equal((await call(port, '/api/status', { headers: { 'sec-fetch-site': 'cross-site' } })).status, 403);
    assert.equal((await call(port, '/api/send', { method: 'POST', headers: { 'content-type': 'text/plain' }, body: {} })).status, 415);
    assert.equal((await call(port, '/api/send', { method: 'POST', body: { spec: { type: 'bar' } } })).status, 409);

    // Export writes next to the deck without overwriting, and opens the file.
    const deck = join(root, 'deck.pptx');
    const first = JSON.parse((await call(port, '/api/export', { method: 'POST', body: { doc: deck, name: 'Sales.xlsx', data: 'eA==', open: true } })).body);
    const second = JSON.parse((await call(port, '/api/export', { method: 'POST', body: { doc: deck, name: 'Sales.xlsx', data: 'eA==' } })).body);
    assert.equal(first.path, join(root, 'Sales.xlsx'));
    assert.equal(second.path, join(root, 'Sales (2).xlsx'));
    assert.deepEqual(opened, [first.path]);
    // Only spreadsheets can be opened.
    assert.equal((await call(port, '/api/open', { method: 'POST', body: { source: 'taskpane.html', doc: join(root, 'x.pptx') } })).status, 404);
  } finally {
    await server.close();
  }
});

test('status names each problem with its fix', async () => {
  process.env.XDG_DATA_HOME = tmp();
  const { checklist, status } = await import('../src/desktop/install.ts');
  const s = await status(43000 + Math.floor(Math.random() * 2000), '0.1.0');
  assert.equal(s.running, 'no');
  assert.equal(s.checks[0].level, 'problem');
  assert.match(s.checks[0].text, /not running.*Run the installer again/);
  const text = checklist({ ...s, next: 'Restart Office.' });
  assert.ok(text.startsWith('  FIX   DATUM Desktop is not running'));
  assert.ok(text.endsWith('\n\nRestart Office.'));
});
