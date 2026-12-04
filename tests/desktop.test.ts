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
import { Hub, type KnownDeck } from '../src/desktop/hub.ts';
import { cloudFonts } from '../src/desktop/fonts.ts';
import { parseRegistry } from '../src/desktop/region.ts';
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
  assert.equal(hub.send({ type: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }] }), 'sent');
  assert.equal(pp.at(-1)?.type, 'insert');

  // Excel reports where the cells are, so PowerPoint can show it.
  hub.data('x1', [{ key: 'name:datum_c_1', table: [['', '2024'], ['EU', 7]], address: 'Data!A1:B2' }]);
  assert.equal((pp.at(-1) as { address?: string }).address, 'Data!A1:B2');
  hub.close();
});

test('a chart sent before PowerPoint opens waits for it', () => {
  const hub = new Hub();
  const spec = { type: 'bar' as const, categories: ['a'], series: [{ name: 's', values: [1] }] };
  assert.equal(hub.send(spec), 'queued');
  const pp: DesktopEvent[] = [];
  hub.connect('p1', 'powerpoint', '', (e) => pp.push(e));
  assert.deepEqual(pp, [{ type: 'insert', spec }]);
  // Delivered once.
  hub.connect('p2', 'powerpoint', '', (e) => pp.push(e));
  assert.equal(pp.length, 1);
  hub.close();
});

test('one workbook feeds every deck that links to it', () => {
  const dir = tmp();
  const file = join(dir, 'Sales.xlsx');
  writeFileSync(file, book([['', '2024'], ['EU', 1]]));
  const hub = new Hub();
  const a: DesktopEvent[] = [];
  const b: DesktopEvent[] = [];
  hub.connect('p1', 'powerpoint', join(dir, 'Board.pptx'), (e) => a.push(e));
  hub.connect('p2', 'powerpoint', join(dir, 'Team.pptx'), (e) => b.push(e));
  hub.interest('p1', [{ source: 'Sales.xlsx', name: 'DATUM_c_1' }]);
  hub.interest('p2', [{ source: 'Sales.xlsx', name: 'DATUM_c_1' }]);
  const xl: DesktopEvent[] = [];
  hub.connect('x1', 'excel', file, (e) => xl.push(e));
  // Excel is asked for the cells once, however many decks use them.
  assert.equal((xl.at(-1) as { cells: unknown[] }).cells.length, 1);
  hub.data('x1', [{ key: 'name:datum_c_1', table: [['', '2024'], ['EU', 9]] }]);
  for (const deck of [a, b]) assert.deepEqual((deck.at(-1) as { table: unknown }).table, [['', '2024'], ['EU', 9]]);
  // A deck that closes stops getting data; the other keeps it.
  hub.disconnect('p2');
  hub.data('x1', [{ key: 'name:datum_c_1', table: [['', '2024'], ['EU', 10]] }]);
  assert.deepEqual((a.at(-1) as { table: unknown }).table, [['', '2024'], ['EU', 10]]);
  assert.deepEqual((b.at(-1) as { table: unknown }).table, [['', '2024'], ['EU', 9]]);
  hub.close();
});

test('Excel lists the presentations its cells feed, open or not, across restarts', () => {
  const dir = tmp();
  const file = join(dir, 'Sales.xlsx');
  let saved: KnownDeck[] = [];
  const memory = { read: () => saved, write: (d: KnownDeck[]) => (saved = structuredClone(d)) };
  const hub = new Hub(() => {}, memory);
  const deck = join(dir, 'Board.pptx');
  hub.connect('p1', 'powerpoint', deck, () => {});
  hub.interest('p1', [
    { source: 'Sales.xlsx', name: 'DATUM_c_1', chart: { id: 'c_1', title: 'Revenue', slide: 3 } },
    { source: 'Other.xlsx', name: 'DATUM_c_2' },
  ]);
  const listed = hub.connections(file);
  assert.equal(listed.length, 1);
  assert.deepEqual({ ...listed[0], seen: undefined }, { deck, open: true, seen: undefined, name: 'DATUM_c_1', sheet: undefined, range: undefined, chart: { id: 'c_1', title: 'Revenue', slide: 3 } });
  hub.disconnect('p1');
  assert.equal(hub.connections(file)[0].open, false, 'still listed once the presentation is closed');
  hub.close();
  // DATUM Desktop restarted: the list is read back.
  const again = new Hub(() => {}, memory);
  assert.equal(again.connections(file)[0].chart?.title, 'Revenue');
  // The presentation no longer links anything: it leaves the list.
  again.connect('p1', 'powerpoint', deck, () => {});
  again.interest('p1', []);
  assert.deepEqual(again.connections(file), []);
  assert.deepEqual(saved, []);
  again.close();
});

test("the computer's number format is read from the Windows region settings", () => {
  const out = [
    'HKEY_CURRENT_USER\\Control Panel\\International',
    '    LocaleName    REG_SZ    de-DE',
    '    sDecimal    REG_SZ    ,',
    '    sThousand    REG_SZ    .',
    '',
  ].join('\r\n');
  assert.deepEqual(parseRegistry(out), { locale: 'de-DE', decimal: ',', thousands: '.' });
  // French: a no-break space groups thousands; it arrives garbled.
  assert.equal(parseRegistry('    sThousand    REG_SZ    ÿ\r\n').thousands, ' ');
  assert.deepEqual(parseRegistry(''), {});
});

test('agent requests go to the right presentation and come back', async () => {
  const dir = tmp();
  const hub = new Hub();
  const got: Record<string, DesktopEvent[]> = { p1: [], p2: [] };
  hub.connect('p1', 'powerpoint', join(dir, 'Board.pptx'), (e) => got.p1.push(e));
  hub.connect('p2', 'powerpoint', 'https://d.docs.live.net/abc/Team%20deck.pptx', (e) => got.p2.push(e));
  hub.active('p1');
  assert.deepEqual(hub.decks().map((d) => [d.doc.split(/[\\/]/).pop(), d.current]), [['Board.pptx', true], ['Team%20deck.pptx', false]]);
  const request = (k: string) => got[k].at(-1) as Extract<DesktopEvent, { type: 'agent' }>;

  // No deck: the window used last. The answer comes from the pane that was asked, only.
  const list = hub.agent('list', {});
  assert.equal(request('p1').op, 'list');
  hub.reply('p2', request('p1').id, ['wrong']);
  hub.reply('p1', request('p1').id, ['c1']);
  assert.deepEqual(await list, ['c1']);

  // By path, or by file name (OneDrive URLs too); errors come back as errors.
  const get = hub.agent('get', { id: 'x' }, 'Team deck.pptx');
  hub.reply('p2', request('p2').id, undefined, 'No chart with id "x"');
  await assert.rejects(get, /No chart with id/);
  await assert.rejects(hub.agent('list', {}, join(dir, 'Missing.pptx')), /not open in PowerPoint/);
  await assert.rejects(hub.agent('format-disk', {}), /Unknown operation/);

  // A presentation closed while working on a request.
  const show = hub.agent('show', { id: 'c1' }, join(dir, 'Board.pptx'));
  hub.disconnect('p1');
  await assert.rejects(show, /closed the presentation/);
  hub.close();
});

test('hub puts chart data into a workbook once it is open in Excel', () => {
  const dir = tmp();
  const file = join(dir, 'Deck data.xlsx');
  const hub = new Hub();
  const xl: DesktopEvent[] = [];
  const table = [[null, '2024'], ['EU', 1]];
  // Not open yet: the data waits (a second request for the same name replaces the first).
  assert.equal(hub.place(file, 'DATUM_c_2', [[null, 'old']]), false);
  assert.equal(hub.place(file, 'DATUM_c_2', table, 'Revenue'), false);
  hub.connect('x1', 'excel', file, (e) => xl.push(e));
  assert.deepEqual(
    xl.filter((e) => e.type === 'place'),
    [{ type: 'place', name: 'DATUM_c_2', table, title: 'Revenue' }],
  );
  // Open: straight to Excel.
  assert.equal(hub.place(file, 'DATUM_c_3', table), true);
  assert.equal((xl.at(-1) as { name: string }).name, 'DATUM_c_3');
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
    // No PowerPoint yet: the chart waits for it.
    const queued = await call(port, '/api/send', { method: 'POST', body: { spec: { type: 'bar' } } });
    assert.deepEqual(JSON.parse(queued.body), { ok: true, queued: true });

    // Export writes next to the deck without overwriting, and opens the file.
    const deck = join(root, 'deck.pptx');
    const first = JSON.parse((await call(port, '/api/export', { method: 'POST', body: { doc: deck, name: 'Sales.xlsx', data: 'eA==', open: true } })).body);
    const second = JSON.parse((await call(port, '/api/export', { method: 'POST', body: { doc: deck, name: 'Sales.xlsx', data: 'eA==' } })).body);
    assert.equal(first.path, join(root, 'Sales.xlsx'));
    assert.equal(second.path, join(root, 'Sales (2).xlsx'));
    assert.deepEqual(opened, [first.path]);
    // Theme files keep their extension; anything else is saved as a workbook.
    const theme = JSON.parse((await call(port, '/api/export', { method: 'POST', body: { doc: deck, name: 'Acme.json', data: 'e30=' } })).body);
    assert.equal(theme.path, join(root, 'Acme.json'));
    const other = JSON.parse((await call(port, '/api/export', { method: 'POST', body: { doc: deck, name: 'run.exe', data: 'eA==' } })).body);
    assert.equal(other.path, join(root, 'run.exe.xlsx'));
    // Only spreadsheets can be opened.
    assert.equal((await call(port, '/api/open', { method: 'POST', body: { source: 'taskpane.html', doc: join(root, 'x.pptx') } })).status, 404);
  } finally {
    await server.close();
  }
});

test('agents need the key and are never web pages', async () => {
  const root = tmp();
  const port = 43000 + Math.floor(Math.random() * 2000);
  const server = await startServer({ port, root, tls: createCert(), version: '1', agentKey: 'k'.repeat(64) });
  const agent = (headers: Record<string, string>) => call(port, '/api/agent', { method: 'POST', headers, body: { op: 'decks' } });
  try {
    const key = { authorization: `Bearer ${'k'.repeat(64)}` };
    assert.equal((await agent({})).status, 403);
    assert.equal((await agent({ authorization: 'Bearer nope' })).status, 403);
    assert.equal((await agent({ ...key, origin: `https://localhost:${port}` })).status, 403);
    assert.equal((await agent({ ...key, 'sec-fetch-site': 'same-origin' })).status, 403);
    const ok = await agent(key);
    assert.equal(ok.status, 200);
    assert.deepEqual(JSON.parse(ok.body), { result: [] });
    // Nothing open in PowerPoint: the agent is told so.
    const list = await call(port, '/api/agent', { method: 'POST', headers: key, body: { op: 'list' } });
    assert.equal(list.status, 404);
    assert.match(JSON.parse(list.body).error, /No presentation is open/);
  } finally {
    await server.close();
  }
});

test('without the Microsoft Store version of Office there is nothing to register there', async () => {
  const { storeOffice } = await import('../src/desktop/office-store.ts');
  const saved = process.env.LOCALAPPDATA;
  process.env.LOCALAPPDATA = tmp();
  try {
    const dir = join(process.env.LOCALAPPDATA, 'DATUM');
    assert.equal(await storeOffice({ action: 'add', value: 'HKCU\\Software\\Test\\x', manifest: 'C:\\m.xml', dir }), null);
  } finally {
    if (saved === undefined) delete process.env.LOCALAPPDATA;
    else process.env.LOCALAPPDATA = saved;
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

test('server copies charts for Ctrl+V and refuses bad names', async () => {
  const root = tmp();
  const port = 45000 + Math.floor(Math.random() * 2000);
  const copied: unknown[] = [];
  const server = await startServer({ port, root, tls: createCert(), version: '1', copy: async (spec, theme) => void copied.push([spec.id, theme]) });
  try {
    const ok = await call(port, '/api/copy', { method: 'POST', body: { spec: { id: 'c_1', type: 'bar' }, theme: { palette: ['#000000'] } } });
    assert.equal(ok.status, 200);
    assert.deepEqual(copied, [['c_1', { palette: ['#000000'] }]]);
    assert.equal((await call(port, '/api/copy', { method: 'POST', body: {} })).status, 400);
    // Not open in Excel: nothing written, and the caller learns it.
    assert.deepEqual(JSON.parse((await call(port, '/api/write', { method: 'POST', body: { source: 'x.xlsx', name: 'DATUM_c_1', table: [] } })).body), { written: false });
    assert.equal((await call(port, '/api/write', { method: 'POST', body: { source: 'x.xlsx', name: 'Sheet1!A1', table: [] } })).status, 400);
    assert.equal((await call(port, '/api/unlink', { method: 'POST', body: { source: 'x.xlsx', name: '../x' } })).status, 400);
    assert.equal((await call(port, '/api/unlink', { method: 'POST', body: { source: 'x.xlsx', name: 'DATUM_c_1' } })).status, 200);
  } finally {
    await server.close();
  }
});

test('server selects shapes inside a chart for the pane', async () => {
  const root = tmp();
  const port = 45000 + Math.floor(Math.random() * 2000);
  const asked: unknown[] = [];
  const server = await startServer({
    port,
    root,
    tls: createCert(),
    version: '1',
    select: async (req) => {
      if (req.chart === 'gone') throw new Error('The chart is not on this slide.');
      asked.push(req);
    },
  });
  try {
    const body = { doc: 'C:\deck.pptx', slide: '256#1', chart: 'c_1', names: ['Sales A', 'Sales B'] };
    assert.equal((await call(port, '/api/select', { method: 'POST', body })).status, 200);
    assert.deepEqual(asked, [body]);
    // PowerPoint refused: the pane hears why.
    const refused = await call(port, '/api/select', { method: 'POST', body: { ...body, chart: 'gone' } });
    assert.ok(refused.status >= 400);
    assert.match(JSON.parse(refused.body).error, /not on this slide/);
  } finally {
    await server.close();
  }
});

test('the font list has Office cloud fonts and the installed ones', async () => {
  // Office keeps each cloud font in a folder of its name.
  const cache = tmp();
  for (const f of ['Aptos Display', 'Aptos']) mkdirSync(join(cache, f));
  writeFileSync(join(cache, 'index.dat'), '');
  assert.deepEqual(cloudFonts(cache), ['Aptos', 'Aptos Display']);
  assert.deepEqual(cloudFonts(join(cache, 'missing')), []);
  const port = 47000 + Math.floor(Math.random() * 2000);
  const server = await startServer({ port, root: tmp(), tls: createCert(), version: '1', fonts: async () => ({ installed: ['Arial', 'Calibri'], office: ['Aptos'] }) });
  try {
    const r = await call(port, '/api/fonts');
    assert.equal(r.status, 200);
    assert.deepEqual(JSON.parse(r.body), { installed: ['Arial', 'Calibri'], office: ['Aptos'] });
  } finally {
    await server.close();
  }
});
