import assert from 'node:assert/strict';
import { test } from 'node:test';
import type { ChartSpec } from '../src/core/types.ts';
import { Deck } from '../src/pptx/deck.ts';
import { els, NS } from '../src/ooxml/xml.ts';

const bar: ChartSpec = { id: 'sales', type: 'bar', categories: ['a', 'b'], series: [{ name: 's', values: [1, 2] }] };

/** Saves and re-opens a deck, as a real round-trip through a file would. */
const reopen = (d: Deck) => new Deck(d.save());

test('create deck, add chart, read it back', () => {
  const deck = Deck.create();
  const ref = deck.upsertChart(bar);
  assert.equal(ref.slide, 1);
  const again = reopen(deck);
  const [c] = again.charts();
  assert.equal(c.id, 'sales');
  assert.deepEqual(c.spec.series, bar.series);
  assert.deepEqual(c.spec.frame, again.defaultFrame());
});

test('update keeps position and replaces the group in place', () => {
  const deck = reopen(Deck.create());
  deck.upsertChart(bar);
  deck.upsertChart({ ...bar, series: [{ name: 's', values: [5, 6] }] });
  const again = reopen(deck);
  assert.equal(again.charts().length, 1);
  assert.deepEqual(again.chart('sales')!.spec.series![0].values, [5, 6]);
  const slide = again.pkg.xml(again.slidePaths()[0]);
  assert.equal(els(slide, NS.p, 'grpSp').length, 1);
});

test('frame follows a group moved and resized in PowerPoint', () => {
  const deck = Deck.create();
  deck.upsertChart({ ...bar, frame: { x: 100, y: 100, w: 400, h: 200 } });
  const path = deck.slidePaths()[0];
  const doc = deck.pkg.xml(path);
  const xfrm = els(doc, NS.a, 'xfrm')[0];
  const [off, ext, , chExt] = Array.from(xfrm.childNodes) as Element[];
  // Simulate the user dragging by +50pt and doubling the width.
  off.setAttribute('x', String(Number(off.getAttribute('x')) + 50 * 12700));
  ext.setAttribute('cx', String(Number(chExt.getAttribute('cx')) * 2));
  deck.pkg.write(path, doc);
  const f = deck.chart('sales')!.spec.frame!;
  assert.equal(f.w, 800);
  assert.ok(f.x > 100 + 49, `x moved: ${f.x}`);
});

test('remove chart cleans up tag parts', () => {
  const deck = Deck.create();
  deck.upsertChart(bar);
  const tagParts = () => [...deck.pkg.parts.keys()].filter((k) => k.startsWith('ppt/tags/'));
  assert.equal(tagParts().length, 1);
  assert.ok(deck.removeChart('sales'));
  assert.equal(tagParts().length, 0);
  assert.equal(reopen(deck).charts().length, 0);
});

test('deck theme is stored and applied', () => {
  const deck = Deck.create({ palette: ['#123456'] });
  deck.upsertChart(bar);
  const again = reopen(deck);
  assert.equal(again.theme.palette[0], '#123456');
  assert.match(again.pkg.text(again.slidePaths()[0]), /srgbClr val="123456"/);
  again.setTheme({ palette: ['#ABCDEF'] });
  assert.match(again.pkg.text(again.slidePaths()[0]), /srgbClr val="ABCDEF"/);
});

test('charts on several slides and explicit slide targets', () => {
  const deck = Deck.create();
  deck.addSlide('One');
  deck.addSlide('Two');
  deck.upsertChart({ ...bar, id: 'x' }, 2);
  deck.upsertChart({ ...bar, id: 'y' }, 1);
  const refs = reopen(deck).charts();
  assert.deepEqual(refs.map((r) => [r.id, r.slide]), [['y', 1], ['x', 2]]);
  assert.throws(() => deck.upsertChart({ ...bar, id: 'z' }, 9), /Slide 9 does not exist/);
});
