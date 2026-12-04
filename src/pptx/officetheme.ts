/**
 * A presentation's own Office theme (what PowerPoint's Design tab sets: its
 * colours and fonts), read as a DATUM theme, so charts can take on a
 * company template's colours.
 */
import type { DeepPartial, Theme } from '../core/types.ts';
import { children, els, NS } from '../ooxml/xml.ts';

/**
 * Reads an Office theme part (`ppt/theme/theme1.xml`).
 *
 * Args:
 *   doc: The theme part.
 *
 * Returns:
 *   Accents 1 to 6 as the palette, the body font as the font and Dark 1 as
 *   the text colour; what the part doesn't set is left out.
 */
export function readOfficeTheme(doc: Document): DeepPartial<Theme> {
  const scheme = els(doc, NS.a, 'clrScheme')[0];
  const color = (name: string): string | undefined => {
    const slot = scheme && children(scheme, NS.a, name)[0];
    // The colour is the slot's only element (the XML library has no firstElementChild).
    const c = slot ? ([...slot.childNodes].find((n) => n.nodeType === 1) as Element | undefined) : undefined;
    if (!c) return undefined;
    // Fixed colours (srgbClr) or system ones (sysClr: windowText), which carry their last value.
    const hex = c.localName === 'srgbClr' ? c.getAttribute('val') : c.localName === 'sysClr' ? c.getAttribute('lastClr') : null;
    return hex && /^[0-9A-Fa-f]{6}$/.test(hex) ? `#${hex.toUpperCase()}` : undefined;
  };
  const out: DeepPartial<Theme> = {};
  const palette = [1, 2, 3, 4, 5, 6].map((i) => color(`accent${i}`));
  if (palette.every(Boolean)) out.palette = palette as string[];
  const minor = els(doc, NS.a, 'minorFont')[0];
  const family = minor && children(minor, NS.a, 'latin')[0]?.getAttribute('typeface');
  const text = color('dk1');
  // Theme fonts name real fonts; references (+mn-lt) only appear in slides.
  if ((family && !family.startsWith('+')) || text) out.font = { ...(family && !family.startsWith('+') && { family }), ...(text && { color: text }) };
  const name = scheme?.getAttribute('name');
  if (name && out.palette) out.name = name;
  return out;
}

/**
 * The fonts of an Office theme part, as PowerPoint's font list shows them
 * under "Theme Fonts".
 *
 * Args:
 *   doc: The theme part.
 *
 * Returns:
 *   The heading (major) and body (minor) Latin fonts; what the part doesn't set is left out.
 */
export function readOfficeFonts(doc: Document): { heading?: string; body?: string } {
  const latin = (name: string) => {
    const scheme = els(doc, NS.a, name)[0];
    const face = scheme && children(scheme, NS.a, 'latin')[0]?.getAttribute('typeface');
    return face && !face.startsWith('+') ? face : undefined;
  };
  const heading = latin('majorFont');
  const body = latin('minorFont');
  return { ...(heading && { heading }), ...(body && { body }) };
}
