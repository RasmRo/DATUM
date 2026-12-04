/**
 * Renders a `Scene` as a PowerPoint group shape (`<p:grpSp>`) of native,
 * editable shapes.
 */
import type { Frame, Node, Scene } from '../core/types.ts';
import { escapeXml } from '../ooxml/xml.ts';
import { ANCHOR } from './native.ts';

const EMU = 12700;
const e = (pt: number) => Math.round(pt * EMU);
const hex = (c: string) => c.replace('#', '').toUpperCase();

/** Options for `groupXml`. */
export interface GroupOptions {
  /** Where the scene's origin sits on the slide. */
  frame: Frame;
  /** First free shape id on the slide; ids are allocated sequentially. */
  firstId: number;
  /** Group shape name shown in PowerPoint's selection pane. */
  name: string;
  /** Relationship id of the tags part carrying the chart spec. */
  tagRelId: string;
}

/**
 * Builds the group shape XML for a chart.
 *
 * Args:
 *   scene: Computed chart drawing (coordinates relative to the frame).
 *   opts: Placement, ids and metadata.
 *
 * Returns:
 *   The `<p:grpSp>` element as a string, using `p:`, `a:` and `r:` prefixes.
 */
export function groupXml(scene: Scene, opts: GroupOptions): string {
  const { x: ox, y: oy } = opts.frame;
  const moved = scene.nodes.map((n) => offset(n, ox, oy));
  const area = { x: ox, y: oy, w: scene.w, h: scene.h };
  // An invisible rectangle marks the frame, so the task pane can tell where
  // the chart is after the user moved or resized the group (see native.ts).
  const anchor = sp(opts.firstId + 1, ANCHOR, `${xfrm(area)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln>`);
  const shapes = anchor + moved.map((n, i) => shapeXml(n, opts.firstId + 2 + i, scene.font)).join('');
  const b = bounds(moved, area);
  const xfrmXml = `<a:off x="${e(b.x)}" y="${e(b.y)}"/><a:ext cx="${e(b.w)}" cy="${e(b.h)}"/>`;
  return (
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${opts.firstId}" name="${escapeXml(opts.name)}"/><p:cNvGrpSpPr/>` +
    `<p:nvPr><p:custDataLst><p:tags r:id="${opts.tagRelId}"/></p:custDataLst></p:nvPr></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm>${xfrmXml}${xfrmXml.replace('a:off', 'a:chOff').replace('a:ext', 'a:chExt')}</a:xfrm></p:grpSpPr>` +
    `${shapes}</p:grpSp>`
  );
}

/**
 * Bounding box of a chart group: the frame plus anything drawn outside it.
 *
 * Args:
 *   scene: The chart drawing, relative to the frame.
 *   frame: Where the frame sits on the slide.
 */
export function chartBounds(scene: Scene, frame: Frame): Frame {
  return bounds(
    scene.nodes.map((n) => offset(n, frame.x, frame.y)),
    { x: frame.x, y: frame.y, w: scene.w, h: scene.h },
  );
}

function offset(n: Node, dx: number, dy: number): Node {
  switch (n.kind) {
    case 'line':
      return { ...n, x1: n.x1 + dx, y1: n.y1 + dy, x2: n.x2 + dx, y2: n.y2 + dy };
    case 'path':
      return { ...n, points: n.points.map(([x, y]) => [x + dx, y + dy]) };
    default:
      return { ...n, x: n.x + dx, y: n.y + dy };
  }
}

function box(n: Node): Frame {
  if (n.kind === 'line') return { x: Math.min(n.x1, n.x2), y: Math.min(n.y1, n.y2), w: Math.abs(n.x2 - n.x1), h: Math.abs(n.y2 - n.y1) };
  if (n.kind === 'path') {
    const xs = n.points.map((p) => p[0]);
    const ys = n.points.map((p) => p[1]);
    return { x: Math.min(...xs), y: Math.min(...ys), w: Math.max(...xs) - Math.min(...xs), h: Math.max(...ys) - Math.min(...ys) };
  }
  return { x: n.x, y: n.y, w: n.w, h: n.h };
}

function bounds(nodes: Node[], frame: Frame): Frame {
  const all = [frame, ...nodes.map(box)];
  const x = Math.min(...all.map((b) => b.x));
  const y = Math.min(...all.map((b) => b.y));
  return { x, y, w: Math.max(...all.map((b) => b.x + b.w)) - x, h: Math.max(...all.map((b) => b.y + b.h)) - y };
}

function xfrm(b: Frame, flip = ''): string {
  return `<a:xfrm${flip}><a:off x="${e(b.x)}" y="${e(b.y)}"/><a:ext cx="${Math.max(e(b.w), 0)}" cy="${Math.max(e(b.h), 0)}"/></a:xfrm>`;
}

const fill = (c?: string) => (c ? `<a:solidFill><a:srgbClr val="${hex(c)}"/></a:solidFill>` : '<a:noFill/>');

function ln(color: string | undefined, width = 0.75, extra = ''): string {
  return color ? `<a:ln w="${e(width)}">${fill(color)}${extra}</a:ln>` : '<a:ln><a:noFill/></a:ln>';
}

function sp(id: number, name: string, spPr: string, txBody = '', txBox = false): string {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeXml(name)}"/><p:cNvSpPr${txBox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${spPr}</p:spPr>${txBody}</p:sp>`
  );
}

function shapeXml(n: Node, id: number, font: string): string {
  switch (n.kind) {
    case 'rect': {
      const r = n.radius ? Math.min(50000, Math.round((n.radius / Math.max(0.01, Math.min(n.w, n.h))) * 100000)) : 0;
      const geom = r ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${r}"/></a:avLst></a:prstGeom>` : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
      return sp(id, `${n.name ?? 'Rectangle'} ${id}`, `${xfrm(n)}${geom}${fill(n.fill)}${ln(n.stroke)}`);
    }
    case 'ellipse':
      return sp(id, `Oval ${id}`, `${xfrm(n)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${fill(n.fill)}${ln(n.stroke)}`);
    case 'line': {
      const flip = `${n.x2 < n.x1 ? ' flipH="1"' : ''}${n.y2 < n.y1 ? ' flipV="1"' : ''}`;
      const ends = `${n.dash === 'dot' ? '<a:prstDash val="sysDot"/>' : n.dash ? '<a:prstDash val="dash"/>' : ''}${n.start === 'arrow' ? '<a:headEnd type="triangle" w="med" len="med"/>' : ''}${n.end === 'arrow' ? '<a:tailEnd type="triangle" w="med" len="med"/>' : ''}`;
      return (
        `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Connector ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>` +
        `<p:spPr>${xfrm(box(n), flip)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${ln(n.stroke, n.width, ends)}</p:spPr></p:cxnSp>`
      );
    }
    case 'path': {
      const b = box(n);
      const [w, h] = [Math.max(1, e(b.w)), Math.max(1, e(b.h))];
      const pt = ([x, y]: [number, number]) => `<a:pt x="${e(x - b.x)}" y="${e(y - b.y)}"/>`;
      const [first, ...rest] = n.points;
      const d = `<a:moveTo>${pt(first)}</a:moveTo>${rest.map((p) => `<a:lnTo>${pt(p)}</a:lnTo>`).join('')}${n.closed ? '<a:close/>' : ''}`;
      const geom =
        `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>` +
        `<a:pathLst><a:path w="${w}" h="${h}"${n.closed ? '' : ' fill="none"'}>${d}</a:path></a:pathLst></a:custGeom>`;
      const dash = n.dash === 'dot' ? '<a:prstDash val="sysDot"/>' : n.dash ? '<a:prstDash val="dash"/>' : '';
      return sp(id, `Freeform ${id}`, `${xfrm(b)}${geom}${fill(n.closed ? n.fill : undefined)}${ln(n.stroke, n.width, `${dash}<a:round/>`)}`);
    }
    case 'text': {
      const pad = e(n.fill ? n.size * 0.5 : n.size * 0.2);
      const algn = { l: 'l', c: 'ctr', r: 'r' }[n.align];
      const anchor = { t: 't', m: 'ctr', b: 'b' }[n.valign];
      const geom = n.fill ? '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom>' : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
      const face = escapeXml(font);
      const body =
        `<p:txBody><a:bodyPr wrap="none" lIns="${pad}" tIns="0" rIns="${pad}" bIns="0" anchor="${anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr>` +
        `<a:lstStyle/>${n.text
          .split('\n')
          .map(
            (line) =>
              `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="en-US" sz="${Math.round(n.size * 100)}"${n.bold ? ' b="1"' : ''} dirty="0">` +
              `${fill(n.color)}<a:latin typeface="${face}"/><a:cs typeface="${face}"/></a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`,
          )
          .join('')}</p:txBody>`;
      return sp(id, `Label ${id}`, `${xfrm(n)}${geom}${fill(n.fill)}${ln(n.stroke)}`, body, true);
    }
  }
}
