// A new, empty deck for the Copilot to fill: a theme (colours and fonts), a master with title and text styles, six layouts, a notes master and a first
// title slide. Everything the edit functions need to add slides, notes and pictures is there. It is plain OOXML written by hand, so any presentation program
// opens it; the look is a clean one (a title, a text area, a thin accent bar), because the person is expected to choose their own template for anything fancier.
import { zip } from './office.js';
import { esc } from './pptx.js';

export const RATIOS = { '16:9': { w: 960, h: 540 }, '4:3': { w: 720, h: 540 } };
export const PALETTES = {
  blue: { dk2: '1F3864', lt2: 'E7EEF8', a: ['2F6FDE', 'ED7D31', '70AD47', 'FFC000', '5B9BD5', 'A5A5A5'] },
  green: { dk2: '1E4D2B', lt2: 'E6F2EA', a: ['2E8B57', 'E0A100', '3C78D8', 'D35230', '8E7CC3', '9AA5A0'] },
  orange: { dk2: '5A2A0C', lt2: 'FBEDE3', a: ['D35230', '2F6FDE', '2E8B57', 'FFC000', '8E7CC3', 'A5A5A5'] },
  slate: { dk2: '263238', lt2: 'ECEFF1', a: ['455A64', 'F57C00', '0288D1', '7CB342', '8E24AA', '90A4AE'] },
  dark: { dk1: '12182A', lt1: 'F5F7FA', dk2: '1B2436', lt2: 'C9D3E3', a: ['5AA2F5', 'FFB74D', '81C784', 'F06292', 'BA68C8', '90A4AE'], dark: true },
};
export const FONTS = ['Calibri', 'Arial', 'Georgia', 'Verdana', 'Trebuchet MS', 'Times New Roman', 'Garamond', 'Cambria', 'Tahoma', 'Segoe UI'];

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (items) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const E = 12700;

export function newDeck({ ratio = '16:9', palette = 'blue', font = 'Calibri', title = '', subtitle = '' } = {}) {
  const size = RATIOS[ratio]; if (!size) throw new Error(`The ratio is one of: ${Object.keys(RATIOS).join(', ')}.`);
  const pal = PALETTES[palette]; if (!pal) throw new Error(`The palette is one of: ${Object.keys(PALETTES).join(', ')}.`);
  if (!/^[\w][\w .'-]{0,39}$/.test(font)) throw new Error('The font is the name of a font, such as Calibri or Georgia.');
  const { w: W, h: H } = size, X = (x) => Math.round((x * W) / 960 * E), Y = (y) => Math.round(y * E);
  const xf = (x, y, w, h) => `<a:xfrm><a:off x="${X(x)}" y="${Y(y)}"/><a:ext cx="${X(w)}" cy="${Y(h)}"/></a:xfrm>`;
  const tree = (shapes) => `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree>`;
  const ph = (id, name, type, idx, body, { pos = '', bodyPr = '<a:bodyPr/>', lst = '<a:lstStyle/>' } = {}) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${type ? ` type="${type}"` : ''}${idx !== undefined ? ` idx="${idx}"` : ''}/></p:nvPr></p:nvSpPr><p:spPr>${pos}</p:spPr><p:txBody>${bodyPr}${lst}${body}</p:txBody></p:sp>`;
  const prompt = (t) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`;
  const clr = pal.a, dk1 = pal.dk1 || '1F1F1F', lt1 = pal.lt1 || 'FFFFFF';
  const clrMap = pal.dark ? 'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"' : 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"';
  const clrMapAttrs = `${clrMap} accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"`;

  const theme = (name) => `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${name}"><a:themeElements><a:clrScheme name="${name}"><a:dk1><a:srgbClr val="${dk1}"/></a:dk1><a:lt1><a:srgbClr val="${lt1}"/></a:lt1><a:dk2><a:srgbClr val="${pal.dk2}"/></a:dk2><a:lt2><a:srgbClr val="${pal.lt2}"/></a:lt2>${clr.map((c, i) => `<a:accent${i + 1}><a:srgbClr val="${c}"/></a:accent${i + 1}>`).join('')}<a:hlink><a:srgbClr val="${clr[0]}"/></a:hlink><a:folHlink><a:srgbClr val="${clr[4]}"/></a:folHlink></a:clrScheme><a:fontScheme name="${name}"><a:majorFont><a:latin typeface="${esc(font)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${esc(font)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="${name}"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

  const lvl = (n, sz) => `<a:lvl${n}pPr marL="${342900 + (n - 1) * 342900}" indent="-342900" algn="l"><a:spcBef><a:spcPts val="800"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr sz="${sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${n}pPr>`;
  const master = `${HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>${tree(
    ph(2, 'Title Placeholder 1', 'title', undefined, prompt('Click to edit Master title style'), { pos: xf(60, 36, 840, 84), bodyPr: '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"><a:normAutofit/></a:bodyPr>' })
    + ph(3, 'Text Placeholder 2', 'body', 1, prompt('Click to edit Master text styles'), { pos: xf(60, 140, 840, 350), bodyPr: '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"><a:normAutofit/></a:bodyPr>' })
    + `<p:sp><p:nvSpPr><p:cNvPr id="9" name="Accent bar"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xf(0, 528, 960, 12)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`)}</p:cSld><p:clrMap ${clrMapAttrs}/><p:sldLayoutIdLst>${[1, 2, 3, 4, 5, 6].map((n) => `<p:sldLayoutId id="${2147483648 + n}" r:id="rId${n}"/>`).join('')}</p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="4000" b="1" kern="1200"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle>${lvl(1, 2800)}${lvl(2, 2400)}${lvl(3, 2000)}${lvl(4, 1800)}${lvl(5, 1800)}</p:bodyStyle><p:otherStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`;

  const layout = (type, name, shapes) => `${HEAD}<p:sldLayout ${NS} type="${type}" preserve="1"><p:cSld name="${name}">${tree(shapes)}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  const noBullet = (sz, algn) => `<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="${algn}"><a:buNone/><a:defRPr sz="${sz}"/></a:lvl1pPr></a:lstStyle>`;
  const half = (id, name, idx, x) => ph(id, name, undefined, idx, prompt('Text'), { pos: xf(x, 140, 410, 350), lst: '<a:lstStyle><a:lvl1pPr><a:defRPr sz="2400"/></a:lvl1pPr></a:lstStyle>' }).replace('<p:ph idx=', '<p:ph sz="half" idx=');
  const layouts = [
    layout('title', 'Title Slide', ph(2, 'Title 1', 'ctrTitle', undefined, prompt('Click to edit title'), { pos: xf(80, 160, 800, 130), bodyPr: '<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>', lst: '<a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="5400"/></a:lvl1pPr></a:lstStyle>' })
      + ph(3, 'Subtitle 2', 'subTitle', 1, prompt('Click to edit subtitle'), { pos: xf(80, 310, 800, 80), lst: noBullet(2400, 'ctr') })),
    layout('obj', 'Title and Content', ph(2, 'Title 1', 'title', undefined, prompt('Click to edit title')) + ph(3, 'Content Placeholder 2', undefined, 1, prompt('Click to edit text'))),
    layout('secHead', 'Section Header', ph(2, 'Title 1', 'title', undefined, prompt('Click to edit section title'), { pos: xf(80, 180, 800, 110), bodyPr: '<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>', lst: '<a:lstStyle><a:lvl1pPr><a:defRPr sz="4800"/></a:lvl1pPr></a:lstStyle>' })
      + ph(3, 'Text Placeholder 2', 'body', 1, prompt('Click to edit text'), { pos: xf(80, 300, 800, 70), lst: noBullet(2400, 'l') })),
    layout('twoObj', 'Two Content', ph(2, 'Title 1', 'title', undefined, prompt('Click to edit title')) + half(3, 'Content Placeholder 2', 1, 60) + half(4, 'Content Placeholder 3', 2, 490)),
    layout('titleOnly', 'Title Only', ph(2, 'Title 1', 'title', undefined, prompt('Click to edit title'))),
    layout('blank', 'Blank', ''),
  ];
  const slide1 = `${HEAD}<p:sld ${NS}><p:cSld>${tree(
    ph(2, 'Title 1', 'ctrTitle', undefined, title ? `<a:p><a:r><a:rPr lang="en-US"/><a:t>${esc(title)}</a:t></a:r></a:p>` : '<a:p><a:endParaRPr lang="en-US"/></a:p>')
    + ph(3, 'Subtitle 2', 'subTitle', 1, subtitle ? `<a:p><a:r><a:rPr lang="en-US"/><a:t>${esc(subtitle)}</a:t></a:r></a:p>` : '<a:p><a:endParaRPr lang="en-US"/></a:p>'))}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  const notesMaster = `${HEAD}<p:notesMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${tree(
    ph(2, 'Slide Image Placeholder 1', 'sldImg', 2, '', { pos: `<a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm>` }).replace('<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody>', '')
    + ph(3, 'Notes Placeholder 2', 'body', 3, prompt('Click to edit notes'), { pos: '<a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm>' }))}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:notesMaster>`;
  const types = `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/>`
    + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
    + [1, 2, 3, 4, 5, 6].map((n) => `<Override PartName="/ppt/slideLayouts/slideLayout${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`).join('')
    + '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/></Types>';
  const pres = `${HEAD}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="${W * E}" cy="${H * E}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;
  const files = [
    ['[Content_Types].xml', types], ['_rels/.rels', rels([['rId1', 'officeDocument', 'ppt/presentation.xml']])],
    ['ppt/presentation.xml', pres], ['ppt/_rels/presentation.xml.rels', rels([['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'slide', 'slides/slide1.xml'], ['rId3', 'notesMaster', 'notesMasters/notesMaster1.xml']])],
    ['ppt/slideMasters/slideMaster1.xml', master], ['ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([...[1, 2, 3, 4, 5, 6].map((n) => [`rId${n}`, 'slideLayout', `../slideLayouts/slideLayout${n}.xml`]), ['rId7', 'theme', '../theme/theme1.xml']])],
    ...layouts.flatMap((l, i) => [[`ppt/slideLayouts/slideLayout${i + 1}.xml`, l], [`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`, rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']])]]),
    ['ppt/slides/slide1.xml', slide1], ['ppt/slides/_rels/slide1.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']])],
    ['ppt/theme/theme1.xml', theme('Sqiril')], ['ppt/theme/theme2.xml', theme('Sqiril notes')],
    ['ppt/notesMasters/notesMaster1.xml', notesMaster], ['ppt/notesMasters/_rels/notesMaster1.xml.rels', rels([['rId1', 'theme', '../theme/theme2.xml']])],
  ];
  return zip(files.map(([name, data]) => ({ name, data })));
}
