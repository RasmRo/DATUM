/**
 * Generates a minimal, valid 16:9 presentation whose Office theme uses the
 * DATUM theme's font and palette, so native PowerPoint content matches too.
 */
import { strToU8, zipSync } from 'fflate';
import type { Theme } from '../core/types.ts';
import { escapeXml } from '../ooxml/xml.ts';

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NSP = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument';

/** Slide size of new decks, in points (13.333 x 7.5 in). */
export const SLIDE = { w: 960, h: 540 };

const rels = (items: Array<[string, string, string]>) =>
  `${DECL}<Relationships xmlns="${RELS}">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${RT}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

const emptyTree = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';

const titlePh = (id: number, frame = false) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Title ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>` +
  `<p:spPr>${frame ? '<a:xfrm><a:off x="762000" y="381000"/><a:ext cx="10668000" cy="838200"/></a:xfrm>' : ''}</p:spPr>` +
  `<p:txBody><a:bodyPr${frame ? ' anchor="b"' : ''}/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`;

function officeTheme(t: Theme): string {
  const c = (hex: string) => `<a:srgbClr val="${hex.replace('#', '').toUpperCase()}"/>`;
  const accents = Array.from({ length: 6 }, (_, i) => `<a:accent${i + 1}>${c(t.palette[i % t.palette.length])}</a:accent${i + 1}>`).join('');
  const font = escapeXml(t.font.family);
  const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const line = `<a:ln w="9525">${solid}</a:ln>`;
  return (
    `${DECL}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escapeXml(t.name)}"><a:themeElements>` +
    `<a:clrScheme name="${escapeXml(t.name)}"><a:dk1>${c(t.font.color)}</a:dk1><a:lt1>${c('#FFFFFF')}</a:lt1>` +
    `<a:dk2>${c(t.palette[0])}</a:dk2><a:lt2>${c(t.colors.grid)}</a:lt2>${accents}` +
    `<a:hlink>${c(t.palette[1 % t.palette.length])}</a:hlink><a:folHlink>${c(t.colors.muted)}</a:folHlink></a:clrScheme>` +
    `<a:fontScheme name="${escapeXml(t.name)}"><a:majorFont><a:latin typeface="${font}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
    `<a:minorFont><a:latin typeface="${font}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
    `<a:fmtScheme name="DATUM"><a:fillStyleLst>${solid.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${line.repeat(3)}</a:lnStyleLst>` +
    `<a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst>` +
    `<a:bgFillStyleLst>${solid.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`
  );
}

/**
 * Creates an empty presentation (no slides) styled with a DATUM theme.
 *
 * Args:
 *   theme: Theme whose font and palette become the Office theme.
 *
 * Returns:
 *   The .pptx file contents.
 */
export function blankDeck(theme: Theme): Uint8Array {
  const [cx, cy] = [SLIDE.w * 12700, SLIDE.h * 12700];
  const titleStyle = `<a:lvl1pPr><a:defRPr sz="2800" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr>`;
  const bodyStyle = `<a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>`;
  const files: Record<string, string> = {
    '[Content_Types].xml':
      `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/ppt/presentation.xml" ContentType="${CT}.presentationml.presentation.main+xml"/>` +
      `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${CT}.presentationml.slideMaster+xml"/>` +
      `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="${CT}.presentationml.slideLayout+xml"/>` +
      `<Override PartName="/ppt/theme/theme1.xml" ContentType="${CT}.theme+xml"/>` +
      `<Override PartName="/ppt/presProps.xml" ContentType="${CT}.presentationml.presProps+xml"/>` +
      `<Override PartName="/ppt/viewProps.xml" ContentType="${CT}.presentationml.viewProps+xml"/>` +
      `<Override PartName="/ppt/tableStyles.xml" ContentType="${CT}.presentationml.tableStyles+xml"/></Types>`,
    '_rels/.rels': rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]),
    'ppt/presentation.xml':
      `${DECL}<p:presentation ${NSP} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
      `<p:sldSz cx="${cx}" cy="${cy}"/><p:notesSz cx="6858000" cy="9144000"/>` +
      `<p:defaultTextStyle>${bodyStyle}</p:defaultTextStyle></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': rels([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
      ['rId2', 'theme', 'theme/theme1.xml'],
      ['rId3', 'presProps', 'presProps.xml'],
      ['rId4', 'viewProps', 'viewProps.xml'],
      ['rId5', 'tableStyles', 'tableStyles.xml'],
    ]),
    'ppt/presProps.xml': `${DECL}<p:presentationPr ${NSP}/>`,
    'ppt/viewProps.xml': `${DECL}<p:viewPr ${NSP}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`,
    'ppt/tableStyles.xml': `${DECL}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
    'ppt/slideMasters/slideMaster1.xml':
      `${DECL}<p:sldMaster ${NSP}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${emptyTree}${titlePh(2, true)}</p:spTree></p:cSld>` +
      `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
      `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
      `<p:txStyles><p:titleStyle>${titleStyle}</p:titleStyle><p:bodyStyle>${bodyStyle}</p:bodyStyle><p:otherStyle>${bodyStyle}</p:otherStyle></p:txStyles></p:sldMaster>`,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels([
      ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
      ['rId2', 'theme', '../theme/theme1.xml'],
    ]),
    'ppt/slideLayouts/slideLayout1.xml':
      `${DECL}<p:sldLayout ${NSP} type="titleOnly" preserve="1"><p:cSld name="Title Only"><p:spTree>${emptyTree}${titlePh(2)}</p:spTree></p:cSld>` +
      `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`,
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    'ppt/theme/theme1.xml': officeTheme(theme),
  };
  return zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])));
}

/**
 * Builds the XML for a new slide based on a layout.
 *
 * Args:
 *   title: Optional slide title; adds a title placeholder when the layout has one.
 *   hasTitle: Whether the layout offers a title placeholder.
 *
 * Returns:
 *   The slide part XML.
 */
export function slideXml(title: string | undefined, hasTitle: boolean): string {
  const t =
    title && hasTitle
      ? `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>` +
        `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escapeXml(title)}</a:t></a:r></a:p></p:txBody></p:sp>`
      : '';
  return `${DECL}<p:sld ${NSP}><p:cSld><p:spTree>${emptyTree}${t}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}
