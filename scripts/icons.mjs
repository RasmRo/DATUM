/**
 * Ribbon icons for the DATUM tab, drawn at build time: simple monochrome
 * shapes on a 16-unit grid, rasterised (4x4 supersampling) and written as
 * PNG at the sizes Office asks for (16, 32 and 80 px). No image files in the
 * repository and no image library.
 *
 * Usage (build.mjs does this):
 *   import { writeRibbonIcons } from './icons.mjs';
 *   writeRibbonIcons('dist/addin/assets/ribbon');
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { deflateSync } from 'node:zlib';

/** Sizes Office uses for ribbon buttons (16 and 32 px, 80 px for high DPI). */
export const SIZES = [16, 32, 80];

const INK = [64, 64, 64];

// Shapes on a 16 x 16 grid; `a` is opacity.
const R = (x, y, w, h, a = 1) => ({ a, in: (px, py) => px >= x && px <= x + w && py >= y && py <= y + h });
const L = (x1, y1, x2, y2, w, a = 1) => ({ a, in: (px, py) => segDist(px, py, x1, y1, x2, y2) <= w / 2 });
const C = (cx, cy, r, a = 1) => ({ a, in: (px, py) => Math.hypot(px - cx, py - cy) <= r });
const O = (cx, cy, r, w, a = 1) => ({ a, in: (px, py) => Math.abs(Math.hypot(px - cx, py - cy) - r) <= w / 2 });
const P = (pts, a = 1) => ({ a, in: (px, py) => inPoly(px, py, pts) });
/** Pie slice; angles in degrees clockwise from 12 o'clock. */
const W = (cx, cy, r, a0, a1, a = 1) => ({ a, in: (px, py) => Math.hypot(px - cx, py - cy) <= r && between(angle(px - cx, py - cy), a0, a1) });
/** Arc stroke; angles as for `W`. */
const A = (cx, cy, r, w, a0, a1, a = 1) => ({ a, in: (px, py) => Math.abs(Math.hypot(px - cx, py - cy) - r) <= w / 2 && between(angle(px - cx, py - cy), a0, a1) });
/** Dashed horizontal line. */
const dashes = (x1, x2, y, w, a = 1) => Array.from({ length: Math.ceil((x2 - x1) / 4) }, (_, i) => L(x1 + i * 4, y, Math.min(x2, x1 + i * 4 + 2), y, w, a));
/** Arrowhead on a circle at angle `deg` (degrees from 12 o'clock), pointing clockwise. */
function head(cx, cy, r, deg, size) {
  const t = (deg * Math.PI) / 180;
  const [px, py] = [cx + r * Math.sin(t), cy - r * Math.cos(t)];
  const [tx, ty] = [Math.cos(t), Math.sin(t)];
  const [nx, ny] = [Math.sin(t), -Math.cos(t)];
  return P([
    [px + tx * size, py + ty * size],
    [px + nx * size * 0.8, py + ny * size * 0.8],
    [px - nx * size * 0.8, py - ny * size * 0.8],
  ]);
}

/** Every ribbon icon by name. */
export const ICONS = {
  stacked: [R(2, 8.5, 3.5, 6), R(2, 5, 3.5, 3.5, 0.45), R(6.25, 6.5, 3.5, 8), R(6.25, 3, 3.5, 3.5, 0.45), R(10.5, 4.5, 3.5, 10), R(10.5, 1.5, 3.5, 3, 0.45)],
  clustered: [R(1.5, 7.5, 2.75, 7), R(4.5, 4.5, 2.75, 10, 0.45), R(8.75, 9.5, 2.75, 5), R(11.75, 2.5, 2.75, 12, 0.45)],
  percent: [R(2, 1.5, 3.5, 13, 0.4), R(2, 7.5, 3.5, 7), R(6.25, 1.5, 3.5, 13, 0.4), R(6.25, 5.5, 3.5, 9), R(10.5, 1.5, 3.5, 13, 0.4), R(10.5, 9.5, 3.5, 5)],
  bar: [R(1.5, 2, 13, 3), R(1.5, 6.5, 9, 3, 0.7), R(1.5, 11, 5.5, 3, 0.45)],
  waterfall: [R(1.5, 6, 3, 8.5), R(5, 3, 3, 3, 0.55), R(8.5, 3, 3, 5, 0.35), R(12, 8, 3, 6.5)],
  line: [L(1.5, 11.5, 5.5, 7.5, 1.6), L(5.5, 7.5, 9.5, 9.5, 1.6), L(9.5, 9.5, 14.5, 3, 1.6), L(1.5, 14, 6, 12.5, 1.6, 0.45), L(6, 12.5, 10, 12.5, 1.6, 0.45), L(10, 12.5, 14.5, 10, 1.6, 0.45)],
  area: [
    P([[1.5, 14.5], [1.5, 9], [6, 7], [10, 8], [14.5, 4], [14.5, 14.5]]),
    P([[1.5, 9], [6, 7], [10, 8], [14.5, 4], [14.5, 1.5], [10, 3.5], [6, 3], [1.5, 5]], 0.35),
  ],
  pie: [W(8, 8, 6.5, 0, 250), W(8, 8, 6.5, 250, 360, 0.45)],
  mekko: [R(1.5, 1.5, 5.5, 13, 0.4), R(1.5, 7, 5.5, 7.5), R(7.5, 1.5, 4, 13, 0.4), R(7.5, 5, 4, 9.5), R(12, 1.5, 2.5, 13, 0.4), R(12, 9, 2.5, 5.5)],
  gantt: [R(1.5, 2, 6, 3), R(5, 6.5, 6.5, 3, 0.65), R(9.5, 11, 5, 3, 0.45)],
  // A bookmark over a column: this look, kept.
  design: [R(1.5, 9, 3.5, 5.5, 0.45), R(5.75, 6, 3.5, 8.5, 0.45), P([[9.5, 1.5], [14.5, 1.5], [14.5, 11], [12, 8.75], [9.5, 11]])],
  elements: [R(6, 8, 3, 6.5, 0.45), R(10.5, 4.5, 3, 10, 0.45), L(3.5, 1.5, 3.5, 6.5, 1.5), L(1, 4, 6, 4, 1.5)],
  legend: [R(1.5, 2.5, 3, 3), L(6.5, 4, 14.5, 4, 1.4), R(1.5, 6.75, 3, 3, 0.6), L(6.5, 8.25, 14.5, 8.25, 1.4, 0.6), R(1.5, 11, 3, 3, 0.35), L(6.5, 12.5, 12, 12.5, 1.4, 0.35)],
  axis: [L(4.5, 1.5, 4.5, 14.5, 1.2), L(2, 3, 4.5, 3, 1.2), L(2, 7, 4.5, 7, 1.2), L(2, 11, 4.5, 11, 1.2), R(7, 8, 3, 6.5, 0.45), R(11.5, 4, 3, 10.5, 0.45)],
  gridlines: [L(1.5, 2.5, 14.5, 2.5, 1, 0.5), L(1.5, 6.5, 14.5, 6.5, 1, 0.5), L(1.5, 10.5, 14.5, 10.5, 1, 0.5), L(1.5, 14.5, 14.5, 14.5, 1.3)],
  labels: [R(2, 8, 4, 6.5, 0.45), R(10, 5.5, 4, 9, 0.45), R(1.5, 4.5, 5, 2.2), R(9.5, 2, 5, 2.2)],
  totals: [R(5, 9, 6, 5.5, 0.45), R(5, 6, 6, 3, 0.3), R(4.5, 1.5, 7, 2.6)],
  cagr: [R(1.5, 10, 3.5, 4.5, 0.45), R(11, 6, 3.5, 8.5, 0.45), L(3.25, 8.5, 3.25, 2.5, 1.2), L(3.25, 2.5, 12.75, 2.5, 1.2), P([[11, 2.75], [14.5, 2.75], [12.75, 5.25]])],
  difference: [R(1.5, 9, 3.5, 5.5, 0.45), R(11, 4, 3.5, 10.5, 0.45), L(8, 5, 8, 12, 1.2), P([[6.25, 6], [9.75, 6], [8, 3.25]]), P([[6.25, 11], [9.75, 11], [8, 13.75]])],
  valueline: [R(2, 7, 3.5, 7.5, 0.45), R(6.25, 9, 3.5, 5.5, 0.45), R(10.5, 5, 3.5, 9.5, 0.45), ...dashes(1, 15, 6, 1.4)],
  update: [A(8, 8, 5.5, 1.6, 40, 320), head(8, 8, 5.5, 320, 2.6)],
  links: [O(5.5, 8, 3.5, 1.5), O(10.5, 8, 3.5, 1.5)],
  theme: [O(8, 8, 6.5, 1.4), C(5.5, 6.5, 1.3), C(9, 4.5, 1.3), C(11.3, 8.5, 1.3)],
  send: [L(6, 2.5, 14.5, 2.5, 1.2), L(14.5, 2.5, 14.5, 13.5, 1.2), L(14.5, 13.5, 6, 13.5, 1.2), L(6, 13.5, 6, 11, 1.2), L(6, 2.5, 6, 5, 1.2), L(1, 8, 9, 8, 1.6), P([[8, 5], [11.5, 8], [8, 11]])],
  table: [R(1.5, 2.5, 13, 3, 0.35), L(1.5, 2.5, 14.5, 2.5, 1), L(1.5, 13.5, 14.5, 13.5, 1), L(1.5, 2.5, 1.5, 13.5, 1), L(14.5, 2.5, 14.5, 13.5, 1), L(1.5, 9.5, 14.5, 9.5, 1), L(6, 2.5, 6, 13.5, 1)],
};

/**
 * Writes every icon at every size as `<name>-<size>.png`.
 *
 * Args:
 *   dir: Output folder (created if missing).
 */
export function writeRibbonIcons(dir) {
  mkdirSync(dir, { recursive: true });
  for (const [name, shapes] of Object.entries(ICONS)) {
    for (const size of SIZES) writeFileSync(join(dir, `${name}-${size}.png`), png(size, raster(shapes, size)));
  }
}

/**
 * Writes the Microsoft 365 app icons for the Copilot package: `app-color.png`
 * (192 px, white columns on DATUM's navy) and `app-outline.png` (32 px,
 * white on transparent), as Teams requires.
 *
 * Args:
 *   dir: Output folder (created if missing).
 */
export function writeAppIcons(dir) {
  mkdirSync(dir, { recursive: true });
  const bars = [R(3.5, 8.5, 2.5, 4), R(3.5, 6.5, 2.5, 2, 0.6), R(6.75, 6.5, 2.5, 6), R(6.75, 4, 2.5, 2.5, 0.6), R(10, 4.5, 2.5, 8), R(10, 3, 2.5, 1.5, 0.6)];
  const navy = raster([R(0, 0, 16, 16)], 192, [15, 43, 70]);
  const white = raster(bars, 192, [255, 255, 255]);
  // White columns over the navy square.
  for (let i = 0; i < navy.length; i += 4) {
    const a = white[i + 3] / 255;
    for (let c = 0; c < 3; c++) navy[i + c] = Math.round(navy[i + c] * (1 - a) + 255 * a);
  }
  writeFileSync(join(dir, 'app-color.png'), png(192, navy));
  writeFileSync(join(dir, 'app-outline.png'), png(32, raster(bars, 32, [255, 255, 255])));
}

/** Rasterises shapes to RGBA pixels of one colour with coverage as alpha. */
function raster(shapes, size, ink = INK) {
  const N = 4;
  const scale = size / 16;
  const out = new Uint8Array(size * size * 4);
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      let clear = 1;
      for (const s of shapes) {
        let hits = 0;
        for (let i = 0; i < N; i++) for (let j = 0; j < N; j++) if (s.in((x + (i + 0.5) / N) / scale, (y + (j + 0.5) / N) / scale)) hits++;
        clear *= 1 - (s.a * hits) / (N * N);
      }
      const o = (y * size + x) * 4;
      out.set([...ink, Math.round((1 - clear) * 255)], o);
    }
  }
  return out;
}

function segDist(px, py, x1, y1, x2, y2) {
  const [dx, dy] = [x2 - x1, y2 - y1];
  const t = Math.max(0, Math.min(1, ((px - x1) * dx + (py - y1) * dy) / (dx * dx + dy * dy || 1)));
  return Math.hypot(px - (x1 + t * dx), py - (y1 + t * dy));
}

function inPoly(px, py, pts) {
  let inside = false;
  for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
    const [xi, yi] = pts[i];
    const [xj, yj] = pts[j];
    if (yi > py !== yj > py && px < ((xj - xi) * (py - yi)) / (yj - yi) + xi) inside = !inside;
  }
  return inside;
}

const angle = (dx, dy) => ((Math.atan2(dx, -dy) * 180) / Math.PI + 360) % 360;
const between = (a, a0, a1) => a >= a0 && a <= a1;

// ---------------------------------------------------------------- PNG

const CRC = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

function crc32(bytes) {
  let c = 0xffffffff;
  for (const b of bytes) c = CRC[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const body = Buffer.concat([Buffer.from(type, 'ascii'), data]);
  const out = Buffer.alloc(body.length + 8);
  out.writeUInt32BE(data.length, 0);
  body.copy(out, 4);
  out.writeUInt32BE(crc32(body), body.length + 4);
  return out;
}

/** Encodes RGBA pixels as a PNG file. */
function png(size, rgba) {
  const header = Buffer.alloc(13);
  header.writeUInt32BE(size, 0);
  header.writeUInt32BE(size, 4);
  header.set([8, 6, 0, 0, 0], 8); // 8 bits per channel, RGBA
  const rows = Buffer.alloc(size * (size * 4 + 1));
  for (let y = 0; y < size; y++) Buffer.from(rgba.buffer, y * size * 4, size * 4).copy(rows, y * (size * 4 + 1) + 1);
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header), chunk('IDAT', deflateSync(rows)), chunk('IEND', Buffer.alloc(0))]);
}
