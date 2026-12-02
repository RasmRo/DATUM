/**
 * Low-level access to an OOXML package (.pptx / .xlsx): zipped parts,
 * relationships and content types.
 */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { children, els, NS, parseXml, serializeXml } from './xml.ts';

/** A relationship from one part to another. */
export interface Rel {
  id: string;
  type: string;
  target: string;
}

/** Relationship type URIs. */
export const REL = {
  slide: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
  layout: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout',
  tags: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags',
} as const;

/** An in-memory OOXML package. */
export class Package {
  parts: Map<string, Uint8Array>;

  /**
   * Opens a package.
   *
   * Args:
   *   bytes: The zipped file contents.
   */
  constructor(bytes: Uint8Array) {
    this.parts = new Map(Object.entries(unzipSync(bytes)));
  }

  /** Returns true if the part exists. */
  has(path: string): boolean {
    return this.parts.has(path);
  }

  /** Reads a part as text; throws if it is missing. */
  text(path: string): string {
    const data = this.parts.get(path);
    if (!data) throw new Error(`Missing part: ${path}`);
    return strFromU8(data);
  }

  /** Reads a part as an XML document. */
  xml(path: string): Document {
    return parseXml(this.text(path));
  }

  /** Writes a text or XML part. */
  write(path: string, content: string | Document): void {
    this.parts.set(path, strToU8(typeof content === 'string' ? content : serializeXml(content)));
  }

  /** Removes a part. */
  remove(path: string): void {
    this.parts.delete(path);
  }

  /** Zips the package. */
  toBytes(): Uint8Array {
    return zipSync(Object.fromEntries(this.parts), { level: 6 });
  }

  /**
   * Lists the relationships of a part.
   *
   * Args:
   *   part: Source part path, e.g. `ppt/slides/slide1.xml`.
   *
   * Returns:
   *   Relationships with targets resolved to absolute part paths.
   */
  rels(part: string): Rel[] {
    const path = relsPath(part);
    if (!this.has(path)) return [];
    return els(this.xml(path), NS.rel, 'Relationship')
      .filter((r) => r.getAttribute('TargetMode') !== 'External')
      .map((r) => ({ id: r.getAttribute('Id')!, type: r.getAttribute('Type')!, target: resolve(part, r.getAttribute('Target')!) }));
  }

  /**
   * Adds a relationship from `part` to `target`.
   *
   * Args:
   *   part: Source part path.
   *   type: Relationship type URI.
   *   target: Absolute target part path.
   *
   * Returns:
   *   The new relationship id.
   */
  addRel(part: string, type: string, target: string): string {
    const path = relsPath(part);
    const doc = this.has(path) ? this.xml(path) : parseXml(`<Relationships xmlns="${NS.rel}"/>`);
    const ids = new Set(els(doc, NS.rel, 'Relationship').map((r) => r.getAttribute('Id')));
    let n = 1;
    while (ids.has(`rId${n}`)) n++;
    const el = doc.createElementNS(NS.rel, 'Relationship');
    el.setAttribute('Id', `rId${n}`);
    el.setAttribute('Type', type);
    el.setAttribute('Target', relative(part, target));
    doc.documentElement.appendChild(el);
    this.write(path, doc);
    return `rId${n}`;
  }

  /** Removes a relationship by id. */
  removeRel(part: string, id: string): void {
    const path = relsPath(part);
    if (!this.has(path)) return;
    const doc = this.xml(path);
    for (const r of els(doc, NS.rel, 'Relationship')) if (r.getAttribute('Id') === id) r.parentNode!.removeChild(r);
    this.write(path, doc);
  }

  /**
   * Registers a content type override for a part.
   *
   * Args:
   *   part: Absolute part path without leading slash.
   *   type: MIME content type.
   */
  setContentType(part: string, type: string): void {
    const doc = this.xml('[Content_Types].xml');
    const name = `/${part}`;
    if (els(doc, NS.ct, 'Override').some((o) => o.getAttribute('PartName') === name)) return;
    const el = doc.createElementNS(NS.ct, 'Override');
    el.setAttribute('PartName', name);
    el.setAttribute('ContentType', type);
    doc.documentElement.appendChild(el);
    this.write('[Content_Types].xml', doc);
  }

  /** Removes a content type override. */
  removeContentType(part: string): void {
    const doc = this.xml('[Content_Types].xml');
    for (const o of children(doc.documentElement, NS.ct, 'Override')) {
      if (o.getAttribute('PartName') === `/${part}`) doc.documentElement.removeChild(o);
    }
    this.write('[Content_Types].xml', doc);
  }

  /**
   * Finds an unused part name.
   *
   * Args:
   *   pattern: Path with `#` for the number, e.g. `ppt/tags/tag#.xml`.
   *
   * Returns:
   *   The first free path.
   */
  freeName(pattern: string): string {
    let n = 1;
    while (this.has(pattern.replace('#', String(n)))) n++;
    return pattern.replace('#', String(n));
  }
}

/** Path of the `.rels` part belonging to `part`. */
function relsPath(part: string): string {
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

/** Resolves a relationship target relative to its source part. */
function resolve(from: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const out = from.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') out.pop();
    else if (seg !== '.') out.push(seg);
  }
  return out.join('/');
}

/** Builds a relative target path from `from` to `to`. */
function relative(from: string, to: string): string {
  const a = from.split('/').slice(0, -1);
  const b = to.split('/');
  let i = 0;
  while (i < a.length && a[i] === b[i]) i++;
  return [...a.slice(i).map(() => '..'), ...b.slice(i)].join('/');
}
