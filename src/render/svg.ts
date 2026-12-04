/**
 * Renders a `Scene` to a standalone SVG string (previews, docs, agents).
 */
import type { Node, NodeMeta, Scene } from '../core/types.ts';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const n = (v: number) => Number(v.toFixed(2));

/**
 * Converts a scene into SVG markup.
 *
 * Args:
 *   scene: The computed chart drawing.
 *   background: Optional background fill, e.g. `#FFFFFF`.
 *   grab: Give lines that can be clicked (they have element hints) an
 *     invisible margin a few screen pixels wide, so thin lines are easy to
 *     hit in a scaled-down preview.
 *
 * Returns:
 *   An `<svg>` element as a string, sized in points (1pt = 1 user unit).
 */
export function toSvg(scene: Scene, background?: string, grab = false): string {
  const font = `${scene.font}, 'Segoe UI', Helvetica, Arial, sans-serif`;
  const body = scene.nodes.map((d) => node(d) + (grab ? margin(d) : '')).join('');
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
      return `<rect x="${n(d.x)}" y="${n(d.y)}" width="${n(d.w)}" height="${n(d.h)}"${d.radius ? ` rx="${d.radius}"` : ''} fill="${d.fill}"${stroke(d.stroke, 0.75)}${hints(d)}/>`;
    case 'ellipse':
      return `<ellipse cx="${n(d.x + d.w / 2)}" cy="${n(d.y + d.h / 2)}" rx="${n(d.w / 2)}" ry="${n(d.h / 2)}" fill="${d.fill}"${stroke(d.stroke, 0.75)}${hints(d)}/>`;
    case 'line':
      return (
        `<line x1="${n(d.x1)}" y1="${n(d.y1)}" x2="${n(d.x2)}" y2="${n(d.y2)}"${stroke(d.stroke, d.width)}` +
        `${dashes(d.dash, 1)}${d.end === 'arrow' ? ' marker-end="url(#arrow)"' : ''}` +
        `${d.start === 'arrow' ? ' marker-start="url(#arrow)"' : ''}${hints(d)}/>`
      );
    case 'path': {
      const pts = d.points.map(([x, y]) => `${n(x)},${n(y)}`).join(' ');
      const tag = d.closed ? 'polygon' : 'polyline';
      return `<${tag} points="${pts}" fill="${d.fill ?? 'none'}"${stroke(d.stroke, d.width ?? 1)}${dashes(d.dash, d.width ?? 1)} stroke-linejoin="round"${hints(d)}/>`;
    }
    case 'text': {
      const x = d.align === 'l' ? d.x : d.align === 'r' ? d.x + d.w : d.x + d.w / 2;
      const anchor = d.align === 'l' ? 'start' : d.align === 'r' ? 'end' : 'middle';
      const pad = d.fill ? d.size * 0.5 : d.size * 0.2;
      const tx = d.align === 'l' ? x + pad : d.align === 'r' ? x - pad : x;
      const box = d.fill ? `<rect x="${n(d.x)}" y="${n(d.y)}" width="${n(d.w)}" height="${n(d.h)}" rx="${n(d.h / 2)}" fill="${d.fill}"${stroke(d.stroke, 0.75)}${hints(d)}/>` : '';
      const lines = d.text.split('\n');
      // Lines are centred as a block around the label's middle.
      const body =
        lines.length === 1
          ? esc(d.text)
          : lines.map((l, i) => `<tspan x="${n(tx)}" dy="${i ? 1.3 : (-(lines.length - 1) * 1.3) / 2}em">${esc(l)}</tspan>`).join('');
      return (
        `${box}<text x="${n(tx)}" y="${n(d.y + d.h / 2)}" font-size="${d.size}" fill="${d.color}" text-anchor="${anchor}" ` +
        `dominant-baseline="central"${d.bold ? ' font-weight="bold"' : ''}${hints(d)}>${body}</text>`
      );
    }
  }
}

/** An invisible, wider copy of a clickable line or open path, drawn right after it. */
function margin(d: Node): string {
  const meta = hints(d);
  if (!meta) return '';
  // A series drawn as a line is the series itself: easy to hit, like a bar.
  const width = !d.role && d.ref ? 18 : 10;
  const wide = ` fill="none" stroke="transparent" stroke-width="${width}" stroke-linecap="round" vector-effect="non-scaling-stroke" class="grab"`;
  if (d.kind === 'line') return `<line x1="${n(d.x1)}" y1="${n(d.y1)}" x2="${n(d.x2)}" y2="${n(d.y2)}"${wide}${meta}/>`;
  if (d.kind === 'path' && !d.closed) return `<polyline points="${d.points.map(([x, y]) => `${n(x)},${n(y)}`).join(' ')}"${wide}${meta}/>`;
  return '';
}

/** Data attributes that tell the add-in what a clicked element is: its role, data point and index. */
function hints(d: NodeMeta): string {
  let out = d.role ? ` data-role="${d.role}"` : '';
  if (d.ref) out += ` data-s="${d.ref.s}" data-p="${d.ref.p}"`;
  if (d.index !== undefined) out += ` data-i="${d.index}"`;
  return out;
}

/** A dashed or dotted stroke; thick lines get longer dashes, as in PowerPoint. */
function dashes(dash: boolean | 'dot' | undefined, width: number): string {
  const k = Math.max(1, width);
  if (dash === 'dot') return ` stroke-dasharray="0.01 ${n(2 * k)}" stroke-linecap="round"`;
  return dash ? ` stroke-dasharray="${n(3 * k)} ${n(2 * k)}"` : '';
}

function stroke(color: string | undefined, width: number): string {
  return color ? ` stroke="${color}" stroke-width="${width}"` : '';
}
