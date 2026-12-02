/**
 * Renders example specs into docs/images/examples.svg (README preview).
 *
 * Usage: node scripts/render-examples.ts
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { layout } from '../src/charts/index.ts';
import type { ChartSpec } from '../src/core/types.ts';
import { toSvg } from '../src/render/svg.ts';

const NAMES = ['stacked', 'waterfall', 'mekko', 'gantt'];
const [W, H, GAP] = [400, 230, 24];

const cells = NAMES.map((name, i) => {
  const spec = JSON.parse(readFileSync(`examples/${name}.json`, 'utf8')) as ChartSpec;
  const svg = toSvg(layout({ ...spec, frame: { x: 0, y: 0, w: W, h: H } }));
  const [x, y] = [(i % 2) * (W + GAP), Math.floor(i / 2) * (H + GAP)];
  return svg.replace('<svg ', `<svg x="${x + GAP}" y="${y + GAP}" `);
});
const [tw, th] = [2 * W + 3 * GAP, 2 * H + 3 * GAP];
const out = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${tw} ${th}" width="${tw}" height="${th}"><rect width="100%" height="100%" rx="12" fill="#FFFFFF"/>${cells.join('')}</svg>\n`;
mkdirSync('docs/images', { recursive: true });
writeFileSync('docs/images/examples.svg', out);
console.log('Wrote docs/images/examples.svg');
