/**
 * The add-in manifest. Office silently ignores a manifest that breaks its
 * schema (DATUM then just doesn't show up), so these checks catch the usual
 * mistakes offline. `npm run validate:manifest` runs Microsoft's full check.
 */
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { DESKTOP_ID, renderManifest } from '../src/desktop/manifest.ts';
import { parseXml } from '../src/ooxml/xml.ts';

const template = readFileSync('src/addin/manifest.xml', 'utf8');
const xml = renderManifest(template, 'https://localhost:32886/', '0.1.0', DESKTOP_ID);
const all = Array.from(parseXml(xml).getElementsByTagName('*'));
const named = (tag: string) => all.filter((e) => e.tagName === tag);

test('manifest version is 1.0 or later and rises with the package', () => {
  assert.equal(named('Version')[0].textContent, '1.0.1.0');
  assert.match(renderManifest(template, 'https://x/', '2.3.4'), /<Version>1\.2\.3\.4<\/Version>/);
  assert.equal(named('Id')[0].textContent, DESKTOP_ID);
});

test('manifest has no empty elements', () => {
  const empty = all.filter((e) => !e.attributes.length && !e.getElementsByTagName('*').length && !e.textContent?.trim());
  assert.deepEqual(
    empty.map((e) => e.tagName),
    [],
  );
});

test('every resid names a resource of at most 32 characters', () => {
  const ids = new Set(all.filter((e) => /^bt:(Image|Url|String)$/.test(e.tagName)).map((e) => e.getAttribute('id')));
  const used = all.map((e) => e.getAttribute('resid')).filter((r): r is string => Boolean(r));
  assert.ok(used.length > 0);
  for (const r of used) {
    assert.ok(ids.has(r), `resid ${r} is not defined`);
    assert.ok(r.length <= 32, `resid ${r} is too long`);
  }
});

test('texts fit Office limits and every URL uses HTTPS', () => {
  const text = (e: Element) => e.getAttribute('DefaultValue') ?? '';
  const parent = (e: Element) => (e.parentNode as Element | null)?.tagName;
  for (const e of all.filter((x) => x.tagName === 'bt:String')) {
    assert.ok(text(e).length <= (parent(e) === 'bt:LongStrings' ? 250 : 125), `${e.getAttribute('id')} is too long`);
  }
  assert.ok(text(named('Description')[0]).length <= 250);
  for (const e of all) {
    const v = text(e);
    if (/^[a-z]+:\/\//i.test(v)) assert.match(v, /^https:\/\//, `${e.tagName} must use HTTPS`);
  }
});
