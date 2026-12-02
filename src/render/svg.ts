/**
 * Renders a `Scene` to a standalone SVG string (previews, docs, agents).
 */
import type { Node, PointRef, Scene } from '../core/types.ts';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const n = (v: number) => Number(v.toFixed(2));

/**
 * Converts a scene into SVG markup.
 *
 * Args:
 *   scene: The computed chart drawing.
 *   background: Optional background fill, e.g. `#FFFFFF`.
 *
 * Returns:
 *   An `<svg>` element as a string, sized in points (1pt = 1 user unit).
 */
export function toSvg(scene: Scene, background?: string): string {
  const font = `${scene.font}, 'Segoe UI', Helvetica, Arial, sans-serif`;
  const body = scene.nodes.map(node).join('');
  const bg = background ? `<rect width="100%" height="100%" fill="${background}"/>` : '';
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${n(scene.w)} ${n(scene.h)}" width="${n(scene.w)}" height="${n(scene.h)}" ` +
    `font-family="${esc(font)}" overflow="visible">` +
    `<defs><marker id="arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">` +
    `<path d="M0,0L10,5L0,10z" fill="context-stroke"/></marker></defs>${bg}${body}</svg>`
  );
}

function node(d: Node): string {
  switch (d.kind) {
    case 'rect':
      return `<rect x="${n(d.x)}" y="${n(d.y)}" width="${n(d.w)}" height="${n(d.h)}"${d.radius ? ` rx="${d.radius}"` : ''} fill="${d.fill}"${stroke(d.stroke, 0.75)}${ref(d.ref)}/>`;
    case 'ellipse':
      return `<ellipse cx="${n(d.x + d.w / 2)}" cy="${n(d.y + d.h / 2)}" rx="${n(d.w / 2)}" ry="${n(d.h / 2)}" fill="${d.fill}"${stroke(d.stroke, 0.75)}${ref(d.ref)}/>`;
    case 'line':
      return (
        `<line x1="${n(d.x1)}" y1="${n(d.y1)}" x2="${n(d.x2)}" y2="${n(d.y2)}"${stroke(d.stroke, d.width)}` +
        `${d.dash ? ' stroke-dasharray="3 2"' : ''}${d.end === 'arrow' ? ' marker-end="url(#arrow)"' : ''}` +
        `${d.start === 'arrow' ? ' marker-start="url(#arrow)"' : ''}/>`
      );
    case 'path': {
      const pts = d.points.map(([x, y]) => `${n(x)},${n(y)}`).join(' ');
      const tag = d.closed ? 'polygon' : 'polyline';
      return `<${tag} points="${pts}" fill="${d.fill ?? 'none'}"${stroke(d.stroke, d.width ?? 1)} stroke-linejoin="round"${ref(d.ref)}/>`;
    }
    case 'text': {
      const x = d.align === 'l' ? d.x : d.align === 'r' ? d.x + d.w : d.x + d.w / 2;
      const anchor = d.align === 'l' ? 'start' : d.align === 'r' ? 'end' : 'middle';
      const pad = d.fill ? d.size * 0.5 : d.size * 0.2;
      const tx = d.align === 'l' ? x + pad : d.align === 'r' ? x - pad : x;
      const box = d.fill ? `<rect x="${n(d.x)}" y="${n(d.y)}" width="${n(d.w)}" height="${n(d.h)}" rx="${n(d.h / 2)}" fill="${d.fill}"${stroke(d.stroke, 0.75)}/>` : '';
      const lines = d.text.split('\n');
      // Lines are centred as a block around the label's middle.
      const body =
        lines.length === 1
          ? esc(d.text)
          : lines.map((l, i) => `<tspan x="${n(tx)}" dy="${i ? 1.3 : (-(lines.length - 1) * 1.3) / 2}em">${esc(l)}</tspan>`).join('');
      return (
        `${box}<text x="${n(tx)}" y="${n(d.y + d.h / 2)}" font-size="${d.size}" fill="${d.color}" text-anchor="${anchor}" ` +
        `dominant-baseline="central"${d.bold ? ' font-weight="bold"' : ''}>${body}</text>`
      );
    }
  }
}

/** Data attributes that let the add-in map a clicked shape to its data point. */
function ref(r?: PointRef): string {
  return r ? ` data-s="${r.s}" data-p="${r.p}"` : '';
}

function stroke(color: string | undefined, width: number): string {
  return color ? ` stroke="${color}" stroke-width="${width}"` : '';
}
