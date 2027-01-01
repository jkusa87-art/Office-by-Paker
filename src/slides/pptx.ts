import { parseOfficeXml, officeRelationships, internalPartPath } from '../io/office-xml';
// Import i eksport PPTX (PresentationML) – własna implementacja.
import PakerZip from '../io/paker-zip.mjs';
import { slideBackdrop, validMarkSize, tableSpans, tableShares, tableHeaderText, tableCellStyle, compactTableCellStyle, tableCellEdge, TABLE_SIDES, scaleTableCellStyles, TableCellStyle, isLine, isPolygon, animationElements, recordAnimationOrder, tl, safeSlideHref, validImageCrop, ImageCrop, TextInsets, DEFAULT_TEXT_INSETS, customTextInsets, validTextInsets, validLineSpacing, validFixedLineSpacing, validTracking, safeTextLanguage, validBulletLevel, safeBulletChar, safeFontFamily, validIndent, validNumberFormat, validNumberStart, paragraphNumbers, validParagraphSpace, validImageOpacity, validLineCap, validLineJoin, safeObjectName, validRotation, normalizeRotation, canRotate, validArrowStyle, ArrowStyle, validScriptBaseline, validTransitionSpeed, validTransitionDirection, validSplitOrientation, validSplitDirection, validPatternOrientation, validWheelSpokes, validCoverDirection, isPatternTransition, isMaskTransition, COVER_DIRECTIONS, validAnimationDirection, validAdvanceAfter, validAnimationDuration, LineCap, LineJoin, Deck, El, ElType, EMU, NUM_FIELD, Para, Run, Section, Slide, newId, sectionRuns } from './model';
import { bytesToDataUri, colorToHex, dataUriToBytes, escapeXml as esc, extFromMime, mimeFromName, imagePoints } from '../io/util';
import { customPath, pathToCustom, type Geom } from './shapes';
import { attachWhereItEnds, type LineEnd } from './links';
import { connectorOf, gradientOf, makeConnector, makeGradient, orientConnector, plainBullet, reverseConnector, shadowOf, type Connector, type Gradient, type Shadow } from './paint';
import { builtInTableStyle, tableStyler, type TablePaint } from './table-style';
import { slideChartXml } from '../sheets/xlsx-chart';
import { readChartPaint } from '../sheets/chart-paint';
import { exportXlsx } from '../sheets/xlsx';
import { newWorkbook, setCell } from '../sheets/model';

import { parseChartXml } from '../sheets/chart-read';
import { timingXml, animFromPreset, animationSteps } from './anim';
import { avType, avUri, MAX_AV, NO_POSTER, safeAvUrl } from './av';
import { elKey, masterKey, probeXml, readTemplate, writeTemplate, type TemplateOut } from './template';
import { captureAnchor, readRels, writeForeign, type ForeignCounter } from '../sheets/xlsx-foreign';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NSD = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`;
const emu = (v: number) => Math.round(v * EMU);
// XML normalizes literal line breaks and tabs inside attributes. Use
// character references so multi-line descriptions survive PPTX round trips.
const altAttr=(value?:string)=>esc(value??'').replace(/\r/g,'&#13;').replace(/\n/g,'&#10;').replace(/\t/g,'&#9;');

// ======================= eksport =======================
const THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="${A}" name="Office"><a:themeElements>` +
  `<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>` +
  `<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>` +
  `<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  `<a:fmtScheme name="Office"><a:fillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:fillStyleLst>` +
  `<a:lnStyleLst>${[6350, 12700, 19050].map((w) => `<a:ln w="${w}"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`).join('')}</a:lnStyleLst>` +
  `<a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:bgFillStyleLst></a:fmtScheme>` +
  `</a:themeElements></a:theme>`;

/** Domyślny tekst pól: czcionka z motywu pliku, a nie systemowa. */
const DEFAULT_TEXT = `<p:defaultTextStyle>${Array.from({ length: 9 }, (_, i) => `<a:lvl${i + 1}pPr marL="${i * 457200}" algn="l"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${i + 1}pPr>`).join('')}</p:defaultTextStyle>`;
const EMPTY_TREE = `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;

const MASTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster ${NSD}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${EMPTY_TREE}</p:spTree></p:cSld>` +
  `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
  `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
  `<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`;
const LAYOUT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout ${NSD} type="blank" preserve="1"><p:cSld name="Pusty">${EMPTY_TREE}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;

const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const SLDNUM = '{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}';

const hex = (c?: string) => colorToHex(c) ?? undefined;
const dashXml=(el:El)=>el.dash?`<a:prstDash val="${el.dash==='dot'?'sysDot':'dash'}"/>`:'';
const fillXml = (c?: string,opacity?:number) => {
  if(opacity!==undefined&&!validImageOpacity(opacity))throw new Error('Niepoprawna przezroczystość koloru PPTX.');
  return c?(opacity!==undefined&&opacity<1?`<a:solidFill><a:srgbClr val="${hex(c)??'000000'}"><a:alpha val="${Math.round(opacity*100000)}"/></a:srgbClr></a:solidFill>`:`<a:solidFill><a:srgbClr val="${hex(c)??'000000'}"/></a:solidFill>`):'<a:noFill/>';
};
/** Wypełnienie obiektu: gradient, dopóki nikt nie zmienił koloru. */
const paintXml=(el:El)=>{
  const g=gradientOf(el);if(!g)return fillXml(el.fill,el.fillOpacity);
  const stops=g.stops.map(s=>{const o=(s.opacity??1)*(el.fillOpacity??1);return `<a:gs pos="${Math.round(s.at*100000)}"><a:srgbClr val="${hex(s.color)}">${o<1?`<a:alpha val="${Math.round(o*100000)}"/>`:''}</a:srgbClr></a:gs>`;}).join('');
  return `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst>${g.kind==='radial'?'<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>':`<a:lin ang="${Math.round(g.angle*60000)%21600000}" scaled="0"/>`}</a:gradFill>`;
};
const shadowXml=(el:El)=>{
  const s=shadowOf(el);if(!s)return '';
  const dir=((Math.atan2(s.dy,s.dx)*180/Math.PI)+360)%360;
  return `<a:effectLst><a:outerShdw blurRad="${emu(s.blur)}" dist="${emu(Math.hypot(s.dx,s.dy))}" dir="${Math.round(dir*60000)%21600000}" algn="ctr" rotWithShape="0"><a:srgbClr val="${hex(s.color)}"><a:alpha val="${Math.round(s.opacity*100000)}"/></a:srgbClr></a:outerShdw></a:effectLst>`;
};
/** Łącznik łamany: obrót o 90° zapisuje pionowy pierwszy odcinek. */
const connectorXml=(el:El,c:Connector)=>{
  const fh=c.vert?!!el.fv:!!el.fh,fv=c.vert?!el.fh:!!el.fv,w=c.vert?el.h:el.w,h=c.vert?el.w:el.h;
  const x=el.x+(el.w-w)/2,y=el.y+(el.h-h)/2;
  return `<a:xfrm${c.vert?' rot="5400000"':''}${fh?' flipH="1"':''}${fv?' flipV="1"':''}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`+
    `<a:prstGeom prst="${c.curved?'curved':'bent'}Connector${c.n}"><a:avLst>${c.adj.map((v,i)=>`<a:gd name="adj${i+1}" fmla="val ${Math.round(v*100000)}"/>`).join('')}</a:avLst></a:prstGeom>`;
};
/** Miejsca, których numeru w PowerPoincie nie znamy, zapisujemy we własnym rozszerzeniu. */
const ENDS_URI='{6B3C7A52-1E0D-4C1B-9B7E-5D0F2A9C4E71}',NS_OWN='urn:paker:office';
const endsXml=(el:El,els:El[])=>{
  const number=(end:LineEnd|undefined)=>{const i=end?els.findIndex(x=>x.id===end.id):-1;return i<0||els[i]===el?0:i+2;};
  const {from,to}=el.ends??{},a=number(from),b=number(to);if(!a&&!b)return '<p:cNvCxnSpPr/>';
  const own=([['from',a,from],['to',b,to]] as const).filter(([,id,end])=>id&&end!.site===undefined).map(([tag,id])=>` ${tag}="${id}"`).join('');
  return `<p:cNvCxnSpPr>${a&&from!.site!==undefined?`<a:stCxn id="${a}" idx="${from!.site}"/>`:''}${b&&to!.site!==undefined?`<a:endCxn id="${b}" idx="${to!.site}"/>`:''}${own?`<a:extLst><a:ext uri="${ENDS_URI}"><obp:ends xmlns:obp="${NS_OWN}"${own}/></a:ext></a:extLst>`:''}</p:cNvCxnSpPr>`;
};
const capXml=(el:El)=>validLineCap(el.lineCap)?` cap="${el.lineCap==='round'?'rnd':el.lineCap==='square'?'sq':'flat'}"`:'';
const arrowNative=(style:ArrowStyle|undefined)=>validArrowStyle(style)?style==='open'?'arrow':style:'triangle';
const underlineInk=(run:Run)=>run.u&&run.underlineColor&&/^#[0-9a-f]{6}$/i.test(run.underlineColor)?`<a:uFill>${fillXml(run.underlineColor)}</a:uFill>`:'';
const scriptXml=(run:Run|undefined)=>run&&(validScriptBaseline(run.baseline)||run.script)?` baseline="${validScriptBaseline(run.baseline)?Math.round(run.baseline*1000):run.script==='super'?30000:-25000}"`:'';
const joinXml=(el:El)=>validLineJoin(el.lineJoin)?`<a:${el.lineJoin}/>`:'';

function parasXml(paras: Para[] | undefined, num: number, linkOf:(url:string)=>string): string {
  const ps = paras?.length ? paras : [{ runs: [] }];
  const numbers=paragraphNumbers(ps);
  return ps.map((p,index) => {
    const algn = p.align === 'center' ? 'ctr' : p.align === 'right' ? 'r' : p.align === 'justify' ? 'just' : 'l';
    const dirAttr=p.dir?` rtl="${p.dir==='rtl'?1:0}"`:'';
    const spacingXml=(key:'spaceBefore'|'spaceAfter',tag:string)=>{
      const value=p[key];if(value===undefined)return '';
      if(!validParagraphSpace(value))throw new Error('Niepoprawny odstęp akapitu PPTX.');
      return `<a:${tag}><a:spcPts val="${Math.round(value*100)}"/></a:${tag}>`;
    };
    if(p.lineSpacing!==undefined&&!validLineSpacing(p.lineSpacing))throw new Error('Niepoprawna interlinia PPTX.');
    if(p.lineSpacingPt!==undefined&&!validFixedLineSpacing(p.lineSpacingPt))throw new Error('Niepoprawna interlinia stała PPTX.');
    const spacing=(p.lineSpacingPt!==undefined?`<a:lnSpc><a:spcPts val="${Math.round(p.lineSpacingPt*100)}"/></a:lnSpc>`:p.lineSpacing!==undefined?`<a:lnSpc><a:spcPct val="${Math.round(p.lineSpacing*100000)}"/></a:lnSpc>`:'')+spacingXml('spaceBefore','spcBef')+spacingXml('spaceAfter','spcAft');
    const level=p.bullet&&validBulletLevel(p.bulletLevel)?p.bulletLevel:0;
    for(const key of ['indentLeft','indentRight','firstLineIndent'] as const)if(p[key]!==undefined&&(!validIndent(p[key])||(key!=='firstLineIndent'&&p[key]!<0)))throw new Error('Niepoprawne wcięcie akapitu PPTX.');
    const defaultLeft=p.bullet&&p.dir!=='rtl'?27*(level+1):0,defaultRight=p.bullet&&p.dir==='rtl'?27*(level+1):0;
    const marginLeft=p.bullet&&p.dir==='rtl'&&p.indentLeft===undefined?'':` marL="${emu(p.indentLeft??defaultLeft)}"`;
    const indent=`${marginLeft}${p.indentRight!==undefined||defaultRight?` marR="${emu(p.indentRight??defaultRight)}"`:''} indent="${emu(p.firstLineIndent??(p.bullet?-27:0))}"${level?` lvl="${level}"`:''}`;
    const bulletChar=safeBulletChar(p.bulletChar)??'•';
    const bulletXml=validNumberFormat(p.numberFormat)&&numbers[index]!==undefined?`<a:buAutoNum type="${p.numberFormat}" startAt="${numbers[index]}"/>`:`<a:buChar char="${esc(bulletChar)}"/>`;
    const ppr = p.bullet
      ? `<a:pPr${indent} algn="${algn}"${dirAttr}>${spacing}${p.markColor&&hex(p.markColor)?`<a:buClr><a:srgbClr val="${hex(p.markColor)}"/></a:buClr>`:''}${validMarkSize(p.markSize)?`<a:buSzPct val="${Math.round(p.markSize*100000)}"/>`:''}<a:buFont typeface="Arial"/>${bulletXml}</a:pPr>`
      : `<a:pPr${indent} algn="${algn}"${dirAttr}>${spacing}<a:buNone/></a:pPr>`;
    const runs = p.runs.map((r) => {
      if(r.tracking!==undefined&&!validTracking(r.tracking))throw new Error('Niepoprawny odstęp znaków PPTX.');
      const attrs = `lang="${safeTextLanguage(r.lang)??'pl-PL'}"${r.tracking!==undefined?` spc="${Math.round(r.tracking*100)}"`:''}${r.size ? ` sz="${Math.round(r.size * 100)}"` : ''}${r.b ? ' b="1"' : ''}${r.i ? ' i="1"' : ''}${r.u ? ` u="${r.underlineStyle==='double'?'dbl':r.underlineStyle==='wave'?'wavy':'sng'}"` : ''}${r.strike ? ` strike="${r.strikeStyle==='double'?'dblStrike':'sngStrike'}"` : ''}${r.caps?` cap="${r.caps==='all'?'all':'small'}"`:''}${scriptXml(r)} dirty="0"`;
      const href=safeSlideHref(r.href);
      const inner = (r.color ? fillXml(r.color) : '') + (r.highlight?`<a:highlight><a:srgbClr val="${hex(r.highlight)??'000000'}"/></a:highlight>`:'')+underlineInk(r) + (safeFontFamily(r.font) ? `<a:latin typeface="${esc(safeFontFamily(r.font)!)}"/>` : '')+(href?`<a:hlinkClick r:id="${linkOf(href)}"/>`:'');
      const rPr = `<a:rPr ${attrs}>${inner}</a:rPr>`;
      return r.t.split(NUM_FIELD).map(t => t.split(/\r\n?|\n/).map(line => line ? `<a:r>${rPr}<a:t>${esc(line)}</a:t></a:r>` : '').join(`<a:br>${rPr}</a:br>`)).join(`<a:fld id="${SLDNUM}" type="slidenum">${rPr}<a:t>${num}</a:t></a:fld>`);
    }).join('');
    const blank=p.runs.every(run=>!run.t);
    const endRun=p.runs[0];
    const endAttrs=`lang="${safeTextLanguage(endRun?.lang)??'pl-PL'}"${blank&&validTracking(endRun?.tracking)?` spc="${Math.round(endRun!.tracking!*100)}"`:''}${endRun?.size ? ` sz="${Math.round(endRun.size * 100)}"` : ''}${blank&&endRun?.b?' b="1"':''}${blank&&endRun?.i?' i="1"':''}${blank&&endRun?.u?` u="${endRun.underlineStyle==='double'?'dbl':endRun.underlineStyle==='wave'?'wavy':'sng'}"`:''}${blank&&endRun?.strike?` strike="${endRun.strikeStyle==='double'?'dblStrike':'sngStrike'}"`:''}${blank&&endRun?.caps?` cap="${endRun.caps==='all'?'all':'small'}"`:''}${blank?scriptXml(endRun):''} dirty="0"`;
    const endInner=blank&&endRun?((endRun.color?fillXml(endRun.color):'')+(endRun.highlight?`<a:highlight><a:srgbClr val="${hex(endRun.highlight)??'000000'}"/></a:highlight>`:'')+underlineInk(endRun)+(safeFontFamily(endRun.font)?`<a:latin typeface="${esc(safeFontFamily(endRun.font)!)}"/>`:'')):'';
    const end=endInner?`<a:endParaRPr ${endAttrs}>${endInner}</a:endParaRPr>`:`<a:endParaRPr ${endAttrs}/>`;
    return `<a:p>${ppr}${runs}${end}</a:p>`;
  }).join('');
}

export async function exportPptx(deck: Deck): Promise<Uint8Array> {
  if (![deck.w,deck.h].every(v => Number.isFinite(v) && v > 0 && Number.isSafeInteger(emu(v)) && emu(v)>0)) throw new RangeError('Niepoprawne wymiary slajdu PPTX.');
  const zip = new PakerZip();
  const slideCount = deck.slides.length;
  const mediaFiles = new Map<string, { name: string; bytes: Uint8Array; ext: string }>();
  const mediaOf = (id: string): { name: string; ext: string } | null => {
    const hit = mediaFiles.get(id);
    if (hit) return hit;
    const d = deck.media[id] ? dataUriToBytes(deck.media[id]) : null;
    const ext = d ? extFromMime(d.mime) : null;
    if (!d || !d.bytes.length || !ext || ext === 'svg' || ext === 'webp') return null;
    const f = { name: `image${mediaFiles.size + 1}.${ext}`, bytes: d.bytes, ext };
    mediaFiles.set(id, f);
    return f;
  };
  // Filmy i dźwięki: pliki osadzone w ppt/media.
  const avFiles = new Map<string, { name: string; bytes: Uint8Array; ext: string; mime: string }>();
  const avOf = (id: string) => {
    const hit = avFiles.get(id); if (hit) return hit;
    const d = deck.media[id] ? dataUriToBytes(deck.media[id]) : null, t = d && avType('', d.mime); if (!d || !t) return null;
    const f = { name: `media${avFiles.size + 1}.${t.ext}`, bytes: d.bytes, ext: t.ext, mime: t.mime }; avFiles.set(id, f); return f;
  };
  const keepCt: string[] = [], keepCount: ForeignCounter = { n: 0 };
  let rootNs: Record<string, string> = {}, groupIds = new Map<string, number>();
  let notesCount = 0; const notesIdx: number[] = [];
  // wykresy z danymi: osadzony skoroszyt + część wykresu (edytowalne w PowerPoincie)
  const chartBin = new Map<El, Uint8Array>();
  for (const sl of [...deck.slides,...(deck.master?[deck.master]:[])]) for (const e of sl.els) {
    if (e.type !== 'chart' || !e.ch?.series.length || !e.ch.cats.length) continue;
    const wb = newWorkbook(); const sh = wb.sheets[0]; sh.name = 'Sheet1';
    e.ch.series.forEach((sr, i) => { setCell(sh, 0, i + 1, { v: sr.name }); sr.vals.forEach((v, r) => {if(!sr.missing?.[r])setCell(sh, r + 1, i + 1, { v });}); });
    e.ch.cats.forEach((c, r) => setCell(sh, r + 1, 0, { v: c }));
    chartBin.set(e, await exportXlsx(wb));
  }
  let chartN = 0; const chartParts: number[] = [];

  /** Kształty slajdu lub wzorca; dopisuje do `rels` relacje do obrazów. */
  const shapesOf = (els: El[], rels: string[], num: number): string => {
    const relOfMedia = new Map<string, string>();
    let n = rels.length + 1;
    const linkIds=new Map<string,string>();
    const linkOf=(url:string)=>{
      let id=linkIds.get(url);if(id)return id;
      id=`rId${n++}`;linkIds.set(url,id);
      rels.push(`<Relationship Id="${id}" Type="${R}/hyperlink" Target="${esc(url)}" TargetMode="External"/>`);
      return id;
    };
    let shapes = '';
    let groupEnd = -1;
    groupIds = new Map();
    els.forEach((el, i) => {
      if (i === groupEnd) shapes += '</p:grpSp>';
      if (el.grp && i >= groupEnd && els[i+1]?.grp === el.grp) {
        groupEnd = i + 2;
        while (els[groupEnd]?.grp === el.grp) groupEnd++;
        const members = els.slice(i,groupEnd);
        const x = Math.min(...members.map(e=>e.x)), y = Math.min(...members.map(e=>e.y));
        const w = Math.max(1,Math.max(...members.map(e=>e.x+e.w))-x);
        const h = Math.max(1,Math.max(...members.map(e=>e.y+e.h))-y);
        const off = `x="${emu(x)}" y="${emu(y)}"`, ext = `cx="${emu(w)}" cy="${emu(h)}"`;
        groupIds.set(el.grp, els.length+i+2);
        shapes += `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${els.length+i+2}" name="Grupa ${i+1}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off ${off}/><a:ext ${ext}/><a:chOff ${off}/><a:chExt ${ext}/></a:xfrm></p:grpSpPr>`;
      }
      const id = i + 2;
      const href=safeSlideHref(el.href);
      const linkTail=href?`><a:hlinkClick r:id="${linkOf(href)}"/></p:cNvPr>`:'/>';
      const rot=canRotate(el.type)&&validRotation(el.rotation)?` rot="${Math.round(el.rotation*60000)}"`:'';
      const nvPr = (inner = '') => {
        const ph = deck.tpl && el.ph ? `<p:ph${(['type', 'orient', 'sz', 'idx'] as const).map((k) => (el.ph![k] ? ` ${k}="${esc(el.ph![k]!)}"` : '')).join('')}/>` : '';
        return ph || inner ? `<p:nvPr>${ph}${inner}</p:nvPr>` : '<p:nvPr/>';
      };
      const kept = el.raw && deck.keep?.[el.raw];
      if (kept && (el.type !== 'chart' || el.rawKey === JSON.stringify(el.ch))) {
        const w = writeForeign(zip, [kept], keepCount, keepCt, new Map());
        rels.push(...w.rels); Object.assign(rootNs, w.ns); n += w.rels.length;
        shapes += placeKept(w.anchors[0], el, id);
        return;
      }
      const xfrm = `<a:xfrm${rot}><a:off x="${emu(el.x)}" y="${emu(el.y)}"/><a:ext cx="${emu(el.w)}" cy="${emu(el.h)}"/></a:xfrm>`;
      if (el.type === 'chart' && chartBin.has(el)) {
        const k = ++chartN; chartParts.push(k);
        let seriesIndex=0;
        const chartXml=slideChartXml(el.ch!,el.chLook).replace(/<c:ser>[\s\S]*?<\/c:ser>/g,ser=>{
          const missing=el.ch!.series[seriesIndex++]?.missing;
          if(!missing?.some(Boolean))return ser;
          return ser.replace(/<c:(?:val|yVal)>[\s\S]*?<\/c:(?:val|yVal)>/g,values=>
            values.replace(/<c:pt idx="(\d+)">[\s\S]*?<\/c:pt>/g,(point,index:string)=>missing[Number(index)]?'':point));
        });
        zip.file(`ppt/charts/chart${k}.xml`, chartXml);
        zip.file(`ppt/embeddings/Microsoft_Excel_Sheet${k}.xlsx`, chartBin.get(el)!);
        zip.file(`ppt/charts/_rels/chart${k}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/package" Target="../embeddings/Microsoft_Excel_Sheet${k}.xlsx"/></Relationships>`);
        const rid = `rId${n++}`; rels.push(`<Relationship Id="${rid}" Type="${R}/chart" Target="../charts/chart${k}.xml"/>`);
        shapes += `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${esc(safeObjectName(el.name)??'Wykres '+id)}" descr="${altAttr(el.alt)}"${linkTail}<p:cNvGraphicFramePr/>${nvPr()}</p:nvGraphicFramePr><p:xfrm><a:off x="${emu(el.x)}" y="${emu(el.y)}"/><a:ext cx="${emu(el.w)}" cy="${emu(el.h)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;
        return;
      }
      if (el.type === 'chart' && !el.img) throw new Error('Nie można zapisać wykresu w PPTX: brak danych lub obrazu podglądu.');
      if (el.type === 'image' || (el.type === 'chart' && el.img)) {
        const poster = el.av && !(el.img && mediaOf(el.img));
        if (poster) deck = { ...deck, media: { ...deck.media, 'brak-podgladu': NO_POSTER } };
        const src = poster ? 'brak-podgladu' : el.img;
        const m = src ? mediaOf(src) : null;
        if (!m) throw new Error('Nie można zapisać obrazu w PPTX: brak obsługiwanych danych obrazu.');
        let rid = relOfMedia.get(src!);
        if (!rid) { rid = `rId${n++}`; relOfMedia.set(src!, rid); rels.push(`<Relationship Id="${rid}" Type="${R}/image" Target="../media/${m.name}"/>`); }
        let avXml = '';
        if (el.av) {
          const file = el.av.media ? avOf(el.av.media) : null, url = safeAvUrl(el.av.url);
          if (!file && !url) throw new Error('Nie można zapisać filmu lub dźwięku w PPTX: brak pliku.');
          const link = `rId${n++}`; rels.push(`<Relationship Id="${link}" Type="${R}/${el.av.kind}" Target="${file ? '../media/' + file.name : esc(url!)}"${file ? '' : ' TargetMode="External"'}/>`);
          avXml = `<a:${el.av.kind}File r:link="${link}"/>`;
          if (file) {
            const embed = `rId${n++}`; rels.push(`<Relationship Id="${embed}" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/${file.name}"/>`);
            avXml += `<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="${P14}" r:embed="${embed}"/></p:ext></p:extLst>`;
          }
        }
        const avLink = el.av && !href ? '><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>' : linkTail;
        const opacity=el.opacity;
        if(opacity!==undefined&&!validImageOpacity(opacity))throw new Error('Niepoprawna przezroczystość obrazu PPTX.');
        const blipXml=opacity!==undefined&&opacity<1?`<a:blip r:embed="${rid}"><a:alphaModFix amt="${Math.round(opacity*100000)}"/></a:blip>`:`<a:blip r:embed="${rid}"/>`;
        let cropXml='';
        if(el.crop){
          if(!validImageCrop(el.crop))throw new Error('Niepoprawne kadrowanie obrazu PPTX.');
          const {left,top,right,bottom}=el.crop;
          const units=[left,top,right,bottom].map(v=>Math.round(v*100000));
          if(units[0]+units[2]>=100000||units[1]+units[3]>=100000)throw new Error('Zbyt mały obszar obrazu PPTX po kadrowaniu.');
          if(units.some(Boolean))cropXml=`<a:srcRect l="${units[0]}" t="${units[1]}" r="${units[2]}" b="${units[3]}"/>`;
        }
        shapes += `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(safeObjectName(el.name)??'Obraz '+id)}" descr="${altAttr(el.alt)}"${avLink}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>${nvPr(avXml)}</p:nvPicPr>` +
          `<p:blipFill>${blipXml}${cropXml}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm.replace('<a:xfrm',`<a:xfrm${el.fh?' flipH="1"':''}${el.fv?' flipV="1"':''}`)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${el.line&&(el.lineW??1)>0?`<a:ln w="${emu(el.lineW??1)}">${fillXml(el.line,el.lineOpacity)}${dashXml(el)}</a:ln>`:'<a:ln><a:noFill/></a:ln>'}${shadowXml(el)}</p:spPr></p:pic>`;
        return;
      }
      if (el.type === 'table') {
        if (!el.cells?.length) throw new RangeError('Niepoprawny rozmiar tabeli prezentacji: brak wierszy.');
        const rows = el.cells.length, cols = el.cells.reduce((max,row)=>Math.max(max,row.length),0);
        if (!cols || rows > 4096 || cols > 4096 || rows * cols > 1000000) throw new RangeError('Niepoprawny rozmiar tabeli prezentacji.');
        const cw = tableShares(el.colW, cols), rh = tableShares(el.rowH, rows);
        const edges=['lnL','lnT','lnR','lnB'];
        const margins=['marL','marT','marR','marB'];
        const grid = cw.map((f) => `<a:gridCol w="${emu(el.w * f)}"/>`).join('');
        const spans=tableSpans(el);
        const trs = el.cells.map((row, ri) => {
          return `<a:tr h="${emu(el.h * rh[ri])}">` + Array.from({length:cols},(_,ci)=>{
            const st=tableCellStyle(el,ri,ci),head=!!el.hdr&&ri===0,fs=Math.round((st.size??18)*100);
            const pPr=st.align==='center'?'<a:pPr algn="ctr"/>':st.align==='right'?'<a:pPr algn="r"/>':st.align==='justify'?'<a:pPr algn="just"/>':'';
            const props=`lang="pl-PL" sz="${fs}"${st.b?' b="1"':head?' b="0"':''}${st.i?' i="1"':''}${st.u?' u="sng"':''}${st.strike?' strike="sngStrike"':''}`;
            const font=st.font?`<a:latin typeface="${esc(st.font)}"/>`:'';
            const paras=(row[ci]??'').split(/\r\n?|\n/).map(ln=>`<a:p>${pPr}<a:r><a:rPr ${props}>${fillXml(st.color)}${font}</a:rPr><a:t>${esc(ln)}</a:t></a:r></a:p>`).join('');
            const anchor=st.anchor==='top'?'t':st.anchor==='bottom'?'b':'ctr';
            // CT_TableCellProperties child order is L,R,T,B; independent widths
            // and colors are native DrawingML, including hidden edges.
            const border=[0,2,1,3].map(i=>{const edge=tableCellEdge(el,st,TABLE_SIDES[i]),tag=edges[i];return edge.width===0?`<a:${tag}><a:noFill/></a:${tag}>`:`<a:${tag} w="${emu(edge.width)}">${fillXml(edge.color)}</a:${tag}>`;}).join('');
            const padding=TABLE_SIDES.map((side,i)=>st.padding?.[side]!==undefined?` ${margins[i]}="${emu(st.padding[side]!)}"`:'').join('');
            const span=spans.of.get(`${ri}:${ci}`),owner=spans.hidden.get(`${ri}:${ci}`)?.split(':').map(Number);
            const merge=span?`${span[0]>1?` rowSpan="${span[0]}"`:''}${span[1]>1?` gridSpan="${span[1]}"`:''}`:owner?`${owner[1]!==ci?' hMerge="1"':''}${owner[0]!==ri?' vMerge="1"':''}`:'';
            return `<a:tc${merge}><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody><a:tcPr anchor="${anchor}"${padding}>${border}${st.fill==='transparent'?'<a:noFill/>':fillXml(st.fill)}</a:tcPr></a:tc>`;
          }).join('') + '</a:tr>';
        }).join('');
        shapes += `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${esc(safeObjectName(el.name)??'Tabela '+id)}" descr="${altAttr(el.alt)}"${linkTail}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>${nvPr()}</p:nvGraphicFramePr>` +
          `<p:xfrm><a:off x="${emu(el.x)}" y="${emu(el.y)}"/><a:ext cx="${emu(el.w)}" cy="${emu(el.h)}"/></p:xfrm>` +
          `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr${el.hdr ? ' firstRow="1"' : ''}/><a:tblGrid>${grid}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
        void rows;
        return;
      }
      if (isLine(el.type)) {
        const fl = `${el.fh ? ' flipH="1"' : ''}${el.fv ? ' flipV="1"' : ''}`;
        const conn = connectorOf(el);
        const xf2 = `<a:xfrm${fl}><a:off x="${emu(el.x)}" y="${emu(el.y)}"/><a:ext cx="${emu(el.w)}" cy="${emu(el.h)}"/></a:xfrm>`;
        shapes += `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${esc(safeObjectName(el.name)??(el.type==='arrow'?'Strzałka':'Linia')+' '+id)}" descr="${altAttr(el.alt)}"${linkTail}${endsXml(el,els)}<p:nvPr/></p:nvCxnSpPr>` +
          `<p:spPr>${conn?connectorXml(el,conn):`${xf2}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>`}<a:ln w="${emu(el.lineW ?? 3)}"${capXml(el)}>${el.lineW === 0 ? '<a:noFill/>' : fillXml(el.line ?? '#333333',el.lineOpacity)}${el.dash?`<a:prstDash val="${el.dash==='dot'?'sysDot':'dash'}"/>`:''}${el.type === 'arrow' && el.doubleArrow ? `<a:headEnd type="${arrowNative(el.arrowStartStyle??el.arrowStyle)}"/>` : ''}${el.type === 'arrow' ? `<a:tailEnd type="${arrowNative(el.arrowStyle)}"/>` : ''}</a:ln>${shadowXml(el)}</p:spPr></p:cxnSp>`;
        return;
      }
      const prst = el.geom?.prst ? esc(el.geom.prst) : el.type==='parallelogram'?'parallelogram':el.type === 'rightTriangle'?'rtTriangle':el.type==='hexagon'?'hexagon':el.type==='pentagon'?'pentagon':el.type==='trapezoid'?'trapezoid':el.type==='star5'?'star5':el.type==='octagon'?'octagon':el.type==='chevron'?'chevron':el.type === 'triangle' ? 'triangle' : el.type === 'diamond' ? 'diamond' : el.type === 'rightArrow' ? 'rightArrow' : el.type==='downArrow'?'downArrow': el.type === 'ellipse' ? 'ellipse' : el.type === 'roundRect' ? 'roundRect' : 'rect';
      const ln = el.line && (el.lineW ?? 1) > 0 ? `<a:ln w="${emu(el.lineW ?? 1)}">${fillXml(el.line,el.lineOpacity)}${dashXml(el)}${joinXml(el)}</a:ln>` : '<a:ln><a:noFill/></a:ln>';
      const anchor = el.anchor === 'middle' ? 'ctr' : el.anchor === 'bottom' ? 'b' : 't';
      const inset=el.insets??DEFAULT_TEXT_INSETS;
      if(!validTextInsets(inset))throw new Error('Niepoprawne marginesy pola tekstowego PPTX.');
      shapes += `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(safeObjectName(el.name)??(el.type==='text'?'Pole tekstowe':'Kształt')+' '+id)}" descr="${altAttr(el.alt)}"${linkTail}${deck.tpl && el.ph ? '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' : `<p:cNvSpPr${el.type === 'text' ? ' txBox="1"' : ''}/>`}${nvPr()}</p:nvSpPr>` +
        `<p:spPr>${isPolygon(el.type)||el.geom?xfrm.replace('<a:xfrm',`<a:xfrm${el.fh?' flipH="1"':''}${el.fv?' flipV="1"':''}`):xfrm}${el.geom?.cust ?? (el.geom?.path && !el.geom.prst ? pathToCustom(el.geom.path) : undefined) ?? `<a:prstGeom prst="${prst}">${el.geom?.av ?? '<a:avLst/>'}</a:prstGeom>`}${paintXml(el)}${ln}${shadowXml(el)}</p:spPr>` +
        `<p:txBody><a:bodyPr${el.verticalText?' vert="vert"':''} wrap="${el.noWrap?'none':'square'}" lIns="${emu(inset.left)}" tIns="${emu(inset.top)}" rIns="${emu(inset.right)}" bIns="${emu(inset.bottom)}" rtlCol="0" anchor="${anchor}">${el.fitH!==undefined&&Math.abs(el.fitH-el.h)<0.01?'<a:spAutoFit/>':'<a:noAutofit/>'}</a:bodyPr><a:lstStyle/>${parasXml(el.paras, num,linkOf)}</p:txBody></p:sp>`;
    });
    return groupEnd === els.length ? shapes + '</p:grpSp>' : shapes;
  };
  const bgXml = (c?: string) => (c ? `<p:bg><p:bgPr>${fillXml(c)}<a:effectLst/></p:bgPr></p:bg>` : '');

  /** Obraz w tle slajdu (np. z pliku ODP). */
  const backdropXml = (slide: Slide, rels: string[]) => {
    const m = slideBackdrop(deck, slide) ? mediaOf(slide.bgImg!) : null; if (!m) return '';
    rels.push(`<Relationship Id="rIdTlo" Type="${R}/image" Target="../media/${m.name}"/>`);
    const d = slide.bgTile && dataUriToBytes(deck.media[slide.bgImg!]), own = d ? imagePoints(d.bytes) : null;
    const fill = slide.bgTile && own ? `<a:tile tx="0" ty="0" sx="${Math.round(slide.bgTile[0] / own.w * 100000)}" sy="${Math.round(slide.bgTile[1] / own.h * 100000)}" flip="none" algn="tl"/>` : '<a:stretch><a:fillRect/></a:stretch>';
    return `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rIdTlo"/><a:srcRect/>${fill}</a:blipFill><a:effectLst/></p:bgPr></p:bg>`;
  };

  let tplOut: TemplateOut | undefined;
  if (deck.tpl) tplOut = writeTemplate(zip, deck, (rels) => {
    // Relacje wzorca mają własne numery, więc nowe dostają osobny przedrostek.
    const shapes = deck.master ? shapesOf(deck.master.els, rels, 1).replace(/r:(embed|id|link)="rId(\d+)"/g, 'r:$1="rIdW$2"') : '';
    rels.forEach((x, i) => { rels[i] = x.replace(/ Id="rId(\d+)"/, ' Id="rIdW$1"'); });
    return { shapes, bg: bgXml(deck.master?.bg) ?? '' };
  });
  /** Obiekt z deck.keep (tło) dopisany do relacji slajdu. */
  const keptXml = (key: string | undefined, rels: string[]) => { const o = key && deck.keep?.[key]; if (!o) return undefined; const w = writeForeign(zip, [o], keepCount, keepCt, new Map()); rels.push(...w.rels); Object.assign(rootNs, w.ns); return w.anchors[0]; };
  deck.slides.forEach((slide, si) => {
    const layout = tplOut?.layoutOf(slide);
    const rels: string[] = [`<Relationship Id="rId1" Type="${R}/slideLayout" Target="${layout ? '/' + layout : '../slideLayouts/slideLayout1.xml'}"/>`];
    rootNs = {};
    // Ozdoby układu są w samym układzie; gdy ktoś je zmienił na slajdzie, slajd dostaje własną kopię i chowa oryginał.
    const laid = slide.els.filter((e) => e.lay), from = slide.src;
    const onLayout = !!layout && layout === slide.layout && laid.length === (from?.laid ?? 0) && laid.every((e, i) => slide.els[i] === e && elKey(e) === e.lay);
    const detached = !!tplOut && !!slide.layout && !onLayout;
    const els = tplOut && onLayout ? slide.els.filter((e) => !e.lay) : detached && !slide.hideMaster ? [...(deck.master?.els ?? []), ...slide.els] : slide.els;
    const hideMaster = !tplOut ? !!slide.hideMaster : detached ? true : from && slide.hideMaster === from.hide ? !!from.hideXml : !!slide.hideMaster;
    const shapes = shapesOf(els, rels, si + 1);
    const bg = tplOut && from && slide.bg === from.bg ? keptXml(from.bgXml, rels) ?? '' : backdropXml(slide, rels) || bgXml(slide.bg) || (tplOut && from?.bg ? bgXml('#ffffff')! : '');
    const direction=validTransitionDirection(slide.transitionDirection)?({left:'l',right:'r',up:'u',down:'d'}[slide.transitionDirection]):'l';
    const speed=validTransitionSpeed(slide.transitionSpeed)?slide.transitionSpeed:'med';
    const advance=validAdvanceAfter(slide.advanceAfter)?` advTm="${Math.round(slide.advanceAfter*1000)}"`:'';
    const effect=slide.transition==='fade'?'<p:fade/>':slide.transition==='push'||slide.transition==='wipe'?`<p:${slide.transition} dir="${direction}"/>`:slide.transition==='zoom'?`<p:zoom dir="${slide.zoomDirection==='out'?'out':'in'}"/>`:slide.transition==='split'?`<p:split orient="${slide.splitOrientation==='horizontal'?'horz':'vert'}" dir="${slide.splitDirection==='in'?'in':'out'}"/>`:slide.transition==='cover'?`<p:cover dir="${COVER_DIRECTIONS[validCoverDirection(slide.coverDirection)?slide.coverDirection:'left']}"/>`:isPatternTransition(slide.transition)?`<p:${slide.transition} dir="${slide.patternOrientation==='vertical'?'vert':'horz'}"/>`:slide.transition==='wheel'?`<p:wheel spokes="${validWheelSpokes(slide.wheelSpokes)?slide.wheelSpokes:4}"/>`:isMaskTransition(slide.transition)?`<p:${slide.transition}/>`:'';
    const trans=effect||advance?`<p:transition spd="${speed}"${advance}>${effect}</p:transition>`:'';
    const idOf = (e: El) => els.indexOf(e) + 2;
    const timing = keptTiming(slide, idOf, els, groupIds) ?? timingXml(els, idOf);
    const extraNs = Object.entries(rootNs).filter(([k]) => !['xmlns:a', 'xmlns:r', 'xmlns:p'].includes(k)).map(([k, v]) => ` ${k}="${esc(v)}"`).join('');
    zip.file(`ppt/slides/slide${si + 1}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NSD}${extraNs}${slide.hidden ? ' show="0"' : ''}${hideMaster ? ' showMasterSp="0"' : ''}><p:cSld${slide.name ? ` name="${esc(slide.name)}"` : ''}>${bg}${EMPTY_TREE}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${trans}${timing}</p:sld>`);
    if (slide.notes?.length) {
      const nn = ++notesCount;
      rels.push(`<Relationship Id="rIdN1" Type="${R}/notesSlide" Target="../notesSlides/notesSlide${nn}.xml"/>`);
      zip.file(`ppt/notesSlides/notesSlide${nn}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes ${NSD}><p:cSld>${EMPTY_TREE}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${slide.notes.split(/\r\n?|\n/).map((l) => `<a:p><a:r><a:rPr lang="pl-PL" dirty="0"/><a:t${/^\s|\s$/.test(l)?' xml:space="preserve"':''}>${esc(l)}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`);
      zip.file(`ppt/notesSlides/_rels/notesSlide${nn}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/notesMaster" Target="../notesMasters/notesMaster1.xml"/><Relationship Id="rId2" Type="${R}/slide" Target="../slides/slide${si + 1}.xml"/></Relationships>`);
      notesIdx.push(nn);
    }
    zip.file(`ppt/slides/_rels/slide${si + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  });
  // wzorzec slajdów (przed zapisem obrazów, bo może dodać własne)
  const masterRels = [
    `<Relationship Id="rId1" Type="${R}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`,
    `<Relationship Id="rId2" Type="${R}/theme" Target="../theme/theme1.xml"/>`,
  ];
  let master = MASTER;
  if (deck.master && !tplOut) {
    const tree = shapesOf(deck.master.els, masterRels, 1);
    if (tree) master = master.replace(`${EMPTY_TREE}</p:spTree>`, () => `${EMPTY_TREE}${tree}</p:spTree>`);
    const bg = bgXml(deck.master.bg);
    if (bg) master = master.replace(/<p:bg>.*?<\/p:bg>/, () => bg);
  }
  for (const f of [...mediaFiles.values(), ...avFiles.values()]) zip.file(`ppt/media/${f.name}`, f.bytes);
  const notesTheme = tplOut ? 'motywNotatek' : 'theme2';

  const exts = new Set([...mediaFiles.values()].map((f) => f.ext));
  const mimeOf: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' };
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    [...exts].map((e) => `<Default Extension="${e}" ContentType="${mimeOf[e]}"/>`).join('') + [...new Map([...avFiles.values()].map((f) => [f.ext, f.mime]))].map(([e, m]) => `<Default Extension="${e}" ContentType="${m}"/>`).join('') + (chartParts.length ? '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>' + chartParts.map((k) => `<Override PartName="/ppt/charts/chart${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join('') : '') +
    `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>` +
    (tplOut ? tplOut.ct.join('') : `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>` +
    `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>` +
    `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`) + keepCt.join('') +
    deck.slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('') +
    (notesIdx.length ? `<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/><Override PartName="/ppt/theme/${notesTheme}.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` + notesIdx.map((n) => `<Override PartName="/ppt/notesSlides/notesSlide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`).join('') : '') + `</Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation ${NSD}><p:sldMasterIdLst>${tplOut ? tplOut.masterIds : '<p:sldMasterId id="2147483648" r:id="rId1"/>'}</p:sldMasterIdLst>${notesIdx.length ? `<p:notesMasterIdLst><p:notesMasterId r:id="rIdNM"/></p:notesMasterIdLst>` : ''}` +
    `<p:sldIdLst>${deck.slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${emu(deck.w)}" cy="${emu(deck.h)}"/><p:notesSz cx="6858000" cy="9144000"/>${deck.tpl?DEFAULT_TEXT:''}${sectionsXml(deck)}</p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${tplOut ? tplOut.masterRels.map((m) => `<Relationship Id="${m.id}" Type="${R}/slideMaster" Target="${m.target}"/>`).join('') : `<Relationship Id="rId1" Type="${R}/slideMaster" Target="slideMasters/slideMaster1.xml"/>`}` +
    deck.slides.map((_, i) => `<Relationship Id="rId${i + 2}" Type="${R}/slide" Target="slides/slide${i + 1}.xml"/>`).join('') + `<Relationship Id="rId${slideCount + 2}" Type="${R}/theme" Target="${tplOut ? '/' + (deck.tpl!.parts.find((p) => p.path === deck.tpl!.main)?.rels.find((r) => r.type.endsWith('/theme'))?.target ?? 'ppt/theme/theme1.xml') : 'theme/theme1.xml'}"/>${notesIdx.length ? `<Relationship Id="rIdNM" Type="${R}/notesMaster" Target="notesMasters/notesMaster1.xml"/>` : ''}</Relationships>`);
  if (!tplOut) {
  zip.file('ppt/slideMasters/slideMaster1.xml', master);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${masterRels.join('')}</Relationships>`);
  zip.file('ppt/slideLayouts/slideLayout1.xml', LAYOUT);
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`);
  zip.file('ppt/theme/theme1.xml', THEME);
  }
  if (notesIdx.length) {
    zip.file(`ppt/theme/${notesTheme}.xml`, THEME);
    zip.file('ppt/notesMasters/_rels/notesMaster1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/theme" Target="../theme/${notesTheme}.xml"/></Relationships>`);
    zip.file('ppt/notesMasters/notesMaster1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notesMaster ${NSD}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${EMPTY_TREE}` +
      `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>` +
      `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="pl-PL"/><a:t>Notatki</a:t></a:r></a:p></p:txBody></p:sp>` +
      `</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
      `<p:notesStyle><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>`);
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Zachowany obiekt na bieżącym miejscu slajdu i z numerem kształtu, do którego odwołują się animacje. */
function placeKept(xml: string, el: El, id: number): string {
  const doc = new DOMParser().parseFromString(xml, 'application/xml'), root = doc.documentElement;
  const tops = root.localName === 'AlternateContent' ? Array.from(root.children).flatMap((b) => Array.from(b.children)) : [root];
  for (const top of tops) {
    const pr = Array.from(top.children).find((e) => /^(spPr|grpSpPr)$/.test(e.localName)) ?? top, xf = Array.from(pr.children).find((e) => e.localName === 'xfrm');
    const part = (n: string) => xf && Array.from(xf.children).find((e) => e.localName === n), off = part('off'), ext = part('ext');
    if (off && ext) for (const [e, k, v] of [[off, 'x', el.x], [off, 'y', el.y], [ext, 'cx', el.w], [ext, 'cy', el.h]] as [Element, string, number][]) if (Math.abs(Number(e.getAttribute(k)) - emu(v)) > 1) e.setAttribute(k, String(emu(v)));
    const nv = Array.from(top.children).find((e) => /^nv/.test(e.localName)); nv && Array.from(nv.children).find((e) => e.localName === 'cNvPr')?.setAttribute('id', String(id));
  }
  return new XMLSerializer().serializeToString(root);
}
/** Stan animacji: dopóki się nie zmieni, zapisujemy oryginalną oś czasu z pliku (także efekty, których nie edytujemy). */
const timingKey = (els: El[]) => JSON.stringify([animationSteps(els).map((st) => st.items.map(({ el }) => [el.sp, el.anim, el.animStart, el.animDelay, el.animDuration, el.animDirection])), els.filter((e) => e.av).map((e) => [e.sp, e.av!.auto, e.av!.loop, e.av!.mute])]);
function keptTiming(slide: Slide, idOf: (e: El) => number, els: El[], groups: Map<string, number>): string | undefined {
  const t = slide.timing; if (!t || t.key !== timingKey(slide.els)) return undefined;
  let ok = true;
  const xml = t.xml.replace(/(<p:(?:spTgt|bldP|bldGraphic|bldOleChart|bldDgm)\b[^>]*?\sspid=")([^"]+)"/g, (_m, head: string, sp: string) => {
    const el = els.find((e) => e.sp === sp && !e.lay), id = el ? idOf(el) : groups.get(t.groups[sp] ?? '');
    if (!id) ok = false; return `${head}${id}"`;
  });
  return ok ? xml : undefined;
}

/** Sekcje w formacie PowerPointa 2010+; muszą obejmować wszystkie slajdy. */
function sectionsXml(deck: Deck): string {
  if (!deck.slides.some((s) => s.section)) return '';
  const guid = (i: number) => `{4F424B50-0000-4000-8000-${String(i + 1).padStart(12, '0')}}`;
  return `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="${P14}">` +
    sectionRuns(deck).map((r, i) => `<p14:section name="${esc(r.section?.name ?? 'Sekcja domyślna')}" id="${guid(i)}"><p14:sldIdLst>` +
      Array.from({ length: r.to - r.from }, (_, k) => `<p14:sldId id="${256 + r.from + k}"/>`).join('') + '</p14:sldIdLst></p14:section>').join('') +
    '</p14:sectionLst></p:ext></p:extLst>';
}

// ======================= import =======================
function kids(el: Element, name?: string): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (!name || c.localName === name) out.push(c);
  return out;
}
const kid = (el: Element | null | undefined, name: string): Element | null => (el ? kids(el, name)[0] ?? null : null);
const attrOf = (el: Element | null | undefined, n: string, ns: string | null = null) => (el ? (ns ? el.getAttributeNS(ns, n) : el.getAttribute(n)) : null);

interface Xf { rotation?:number; fh?: boolean; fv?: boolean; x: number; y: number; w: number; h: number }

/** Numery slajdów, na których coś pokazaliśmy tylko w przybliżeniu albo zastępczo. */
export const approximatedSlides = new WeakMap<Deck, number[]>();
export async function importPptx(data: ArrayBuffer | Uint8Array): Promise<Deck> {
  const zip = await PakerZip.loadAsync(data);
  const read = (p: string) => zip.file(p)?.async('string') ?? Promise.resolve(null);
  const parse = parseOfficeXml;
  const presXml = await read('ppt/presentation.xml');
  if (!presXml) throw new Error('To nie jest poprawny plik PPTX (brak ppt/presentation.xml).');
  const pres = parse(presXml);
  if (pres.documentElement.namespaceURI !== P || pres.documentElement.localName !== 'presentation')
    throw new Error('Uszkodzony plik PPTX (brak prezentacji).');
  const sizes = kids(pres.documentElement).filter(el => el.namespaceURI === P && el.localName === 'sldSz');
  if (sizes.length > 1) throw new Error('Uszkodzony plik PPTX (powielony rozmiar slajdu).');
  const sz = sizes[0];
  const dimension = (name: string, fallback: number) => {
    if (!sz) return fallback;
    const raw = sz.getAttribute(name) ?? '';
    const n = Number(raw), pt = Math.round(n / EMU);
    if (!/^\d+$/.test(raw) || !Number.isSafeInteger(n) || pt <= 0 || n > 2147483647)
      throw new Error('Niepoprawny rozmiar slajdu PPTX.');
    // Keep actual EMU precision. Imported custom slide sizes need not be
    // whole points and rounding changes both physical size and aspect ratio.
    return n / EMU;
  };
  const deck: Deck = { w: dimension('cx', 960), h: dimension('cy', 540), slides: [], media: {} };

  const relsOf = async (part: string): Promise<Map<string, { target: string; type: string; external?:boolean }>> => {
    const dir = part.slice(0, part.lastIndexOf('/'));
    const xml = await read(`${dir}/_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`);
    const m = new Map<string, { target: string; type: string; external?:boolean }>();
    const seenIds = new Set<string>();
    if (xml) for (const r of officeRelationships(parse(xml))) {
      const id = r.getAttribute('Id');
      if (!id || seenIds.has(id)) throw new Error('Uszkodzony plik PPTX (niejednoznaczny identyfikator relacji).');
      seenIds.add(id);
      // External inputs are never read from the network. Only safe hyperlink
      // targets are retained as inert text for the presentation model.
      if(r.getAttribute('TargetMode')==='External'){
        const type=r.getAttribute('Type')??'',href=safeSlideHref(r.getAttribute('Target'));
        if(type===R+'/hyperlink'&&href)m.set(id,{target:href,type,external:true});
        continue;
      }
      let t = internalPartPath(part, r.getAttribute('Target') ?? '');
      if (!t) continue;
      if (t.includes('%') && !zip.file(t)) {
        try { t = t.split('/').map(decodeURIComponent).join('/'); } catch { /* use original path */ }
      }
      m.set(id, { target: t, type: r.getAttribute('Type') ?? '' });
    }
    return m;
  };

  // motyw: kolory
  const presRels = await relsOf('ppt/presentation.xml');
  const themePath = [...presRels.values()].find((r) => r.type.endsWith('/theme'))?.target ?? 'ppt/theme/theme1.xml';
  // Every slide master can have its own theme. Cache parsed themes by part
  // rather than applying the presentation's first theme to all slides.
  type ThemePalette = {scheme:Map<string,string>;fonts:Map<string,string>;fmt?:Element};
  const themes = new Map<string,ThemePalette>();
  const themeOf = async (path:string):Promise<ThemePalette> => {
    const cached=themes.get(path);if(cached)return cached;
    const themeXml = await read(path);
    const scheme = new Map<string, string>();
    const fonts = new Map<string, string>();
    let fmt: Element | undefined;
    if (themeXml) {
      const theme = parse(themeXml);
      fmt = theme.getElementsByTagNameNS(A, 'fmtScheme')[0];
      for (const [family, alias] of [['majorFont','+mj-lt'], ['minorFont','+mn-lt']]) {
        const font = kid(theme.getElementsByTagNameNS(A, family)[0], 'latin')?.getAttribute('typeface');
        if (font) fonts.set(alias, font);
      }
      const cs = theme.getElementsByTagNameNS(A, 'clrScheme')[0];
      for (const c of cs ? kids(cs) : []) {
        const v = kid(c, 'srgbClr')?.getAttribute('val') ?? kid(c, 'sysClr')?.getAttribute('lastClr');
        if (v) scheme.set(c.localName, '#' + v.toLowerCase());
      }
    }
    const result={scheme,fonts,fmt};themes.set(path,result);return result;
  };
  const defaultTheme = await themeOf(themePath);
  let {scheme,fonts,fmt}=defaultTheme;
  const aliases: Record<string, string> = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
  const resolveColor = (holder: Element | null | undefined, mapping?: Element, own?: string): string | undefined => {
    if (!holder) return undefined;
    const node = kids(holder).find(c => ['srgbClr','schemeClr','sysClr'].includes(c.localName));
    if (!node) return undefined;
    const key = node.getAttribute('val') ?? '';
    const raw = node.localName === 'schemeClr' && key === 'phClr' ? own?.slice(1) : node.localName === 'schemeClr' ? scheme.get(mapping?.getAttribute(key) ?? aliases[key] ?? key)?.slice(1)
      : node.localName === 'sysClr' ? node.getAttribute('lastClr') : key;
    if (!raw || !/^[0-9a-f]{6}$/i.test(raw)) return undefined;
    let channels = [0,2,4].map(i => parseInt(raw.slice(i,i+2),16) / 255);
    const clamp = (x: number) => Math.min(1, Math.max(0, x));
    for (const op of kids(node)) {
      const v = op.getAttribute('val');
      if (!v) continue;
      const amount = v.endsWith('%') ? Number(v.slice(0,-1))/100 : Number(v)/100000;
      if (!Number.isFinite(amount)) continue;
      // PowerPoint rozjaśnia w liniowej skali światła (75% czerni to #898989, nie #404040).
      if (op.localName === 'tint') channels = channels.map(c => { const l = c <= 0.04045 ? c/12.92 : ((c+0.055)/1.055)**2.4, t = 1 - (1-l)*amount; return clamp(t <= 0.0031308 ? t*12.92 : 1.055*t**(1/2.4) - 0.055); });
      if (op.localName === 'shade') channels = channels.map(c => clamp(c*amount));
      if (op.localName === 'satMod') {
        const light = (Math.min(...channels) + Math.max(...channels))/2, room = Math.min(light,1-light), sat = room > 0 ? (Math.max(...channels)-light)/room : 0;
        const scale = sat > 0 ? clamp(sat*amount)/sat : 1;
        channels = channels.map(c => clamp(light + (c-light)*scale));
      }
      if (op.localName === 'lumMod' || op.localName === 'lumOff') {
        const light = (Math.min(...channels) + Math.max(...channels))/2;
        const target = clamp(op.localName === 'lumMod' ? light*amount : light+amount);
        const scale = light === 0 || light === 1 ? 0 : Math.min(target,1-target)/Math.min(light,1-light);
        channels = channels.map(c => clamp(target + (c-light)*scale));
      }
    }
    return '#' + channels.map(c => Math.round(c*255).toString(16).padStart(2,'0')).join('');
  };

  // OPC image parts may have no filename extension. Use their exact MIME
  // declaration from [Content_Types].xml, not a guessed extension.
  const typeOverrides=new Map<string,string>(), typeDefaults=new Map<string,string>();
  const contentTypesXml=await read('[Content_Types].xml');
  if(contentTypesXml){
    const doc=parse(contentTypesXml),ns='http://schemas.openxmlformats.org/package/2006/content-types';
    if(doc.documentElement.namespaceURI===ns&&doc.documentElement.localName==='Types')for(const el of kids(doc.documentElement)){
      if(el.namespaceURI!==ns)continue;
      const type=el.getAttribute('ContentType')?.toLowerCase();if(!type)continue;
      if(el.localName==='Override'){
        const path=el.getAttribute('PartName');
        if(path&&path.startsWith('/')){typeOverrides.set(path.slice(1),type);try{typeOverrides.set(decodeURIComponent(path.slice(1)),type);}catch{/* exact encoded name */}}
      }else if(el.localName==='Default'){
        const ext=el.getAttribute('Extension')?.toLowerCase();if(ext)typeDefaults.set(ext,type);
      }
    }
  }
  /** Styl tabeli z pliku albo wbudowany w PowerPointa. */
  let tableStyles: Map<string, Element> | undefined;
  const tableStyleOf = async (id: string): Promise<Element | undefined> => {
    if (!tableStyles) {
      tableStyles = new Map();
      const path = [...presRels.values()].find((r) => r.type.endsWith('/tableStyles'))?.target ?? 'ppt/tableStyles.xml', xml = await read(path);
      try { if (xml) for (const s of Array.from(parse(xml).getElementsByTagNameNS(A, 'tblStyle'))) tableStyles.set(s.getAttribute('styleId') ?? '', s); } catch { /* bez stylów tabela ma zwykłe formaty */ }
    }
    const own = tableStyles.get(id); if (own) return own;
    const xml = builtInTableStyle(id); if (!xml) return undefined;
    const el = parse(xml).documentElement; tableStyles.set(id, el); return el;
  };
  const mediaCache = new Map<string, string>();
  const addMedia = async (path: string): Promise<string | null> => {
    if (mediaCache.has(path)) return mediaCache.get(path)!;
    const knownMime=mimeFromName(path), leaf=path.split('/').pop()??'';
    const declared=typeOverrides.get(path)??(leaf.includes('.')?typeDefaults.get(leaf.split('.').pop()!.toLowerCase()):undefined);
    // Keep established extension-backed interoperability; the new fallback
    // is limited to declared raster image types, never HTML or executable XML.
    const mime=knownMime??(declared&&['image/png','image/jpeg','image/gif','image/bmp','image/webp'].includes(declared)?declared:null);
    const f = zip.file(path);
    if (!mime || !f) return null;
    const id = `m${Object.keys(deck.media).length + 1}`;
    const bytes=await f.async('uint8array');
    if(!knownMime){
      const sig=(a:number[],offset=0)=>a.every((v,i)=>bytes[i+offset]===v);
      const valid=mime==='image/png'?sig([137,80,78,71,13,10,26,10]):mime==='image/jpeg'?sig([255,216]):mime==='image/gif'?sig([71,73,70,56]):mime==='image/bmp'?sig([66,77]):sig([82,73,70,70])&&sig([87,69,66,80],8);
      if(!valid)return null;
    }
    deck.media[id] = bytesToDataUri(bytes, mime);
    mediaCache.set(path, id);
    return id;
  };

  const slideLists = kids(pres.documentElement).filter(el => el.namespaceURI === P && el.localName === 'sldIdLst');
  if (slideLists.length > 1) throw new Error('Uszkodzony plik PPTX (powielona lista slajdów).');
  const sldIds = slideLists.length ? kids(slideLists[0]).filter(el => el.namespaceURI === P && el.localName === 'sldId') : [];
  const seenSlides = new Set<number>();
  const seenSlideRels = new Set<string>();
  for (const sid of sldIds) {
    const raw = sid.getAttribute('id') ?? '';
    const n = Number(raw);
    const relId = sid.getAttributeNS(R, 'id') ?? sid.getAttribute('r:id') ?? '';
    if (!/^\d+$/.test(raw) || !Number.isSafeInteger(n) || n < 256 || n > 2147483647 ||
        seenSlides.has(n) || !relId || seenSlideRels.has(relId))
      throw new Error('Uszkodzony plik PPTX (niejednoznaczny identyfikator slajdu).');
    seenSlides.add(n);
    seenSlideRels.add(relId);
  }
  const sectionOf = new Map<string, Section>();
  for (const sec of Array.from(pres.getElementsByTagNameNS(P14, 'section'))) {
    const section = { id: newId(), name: sec.getAttribute('name') ?? 'Sekcja' };
    for (const x of Array.from(sec.getElementsByTagNameNS(P14, 'sldId'))) sectionOf.set(x.getAttribute('id') ?? '', section);
  }
  let deckMasterPath: string | undefined;
  const seenSlideParts = new Set<string>();
  let nativeEls = true;
  const approximated = new Set<number>();
  const readSlide = async (sid: Element) => {
    const rel = presRels.get(sid.getAttributeNS(R, 'id') ?? sid.getAttribute('r:id') ?? '');
    if (!rel || !rel.type.endsWith('/slide')) throw new Error('Uszkodzony plik PPTX (brak relacji slajdu).');
    if (seenSlideParts.has(rel.target)) throw new Error('Uszkodzony plik PPTX (powielony plik slajdu).');
    seenSlideParts.add(rel.target);
    const sxml = await read(rel.target);
    if (!sxml) throw new Error('Uszkodzony plik PPTX (brak pliku slajdu).');
    const sdoc = parse(sxml);
    const slideRoot = sdoc.documentElement;
    const commonSlides = kids(slideRoot).filter(el => el.namespaceURI === P && el.localName === 'cSld');
    const shapeTrees = commonSlides.length === 1 ? kids(commonSlides[0]).filter(el => el.namespaceURI === P && el.localName === 'spTree') : [];
    if (slideRoot.namespaceURI !== P || slideRoot.localName !== 'sld' || shapeTrees.length !== 1)
      throw new Error('Uszkodzony plik PPTX (niepoprawny slajd).');
    const srels = await relsOf(rel.target);
    const layoutPath = [...srels.values()].find((r) => r.type.endsWith('/slideLayout'))?.target;
    const layoutDoc = layoutPath && (await read(layoutPath)) ? parse((await read(layoutPath))!) : null;
    const lrels = layoutPath ? await relsOf(layoutPath) : new Map();
    const masterPath = [...lrels.values()].find((r: any) => r.type.endsWith('/slideMaster'))?.target as string | undefined;
    const masterDoc = masterPath && (await read(masterPath)) ? parse((await read(masterPath))!) : null;
    const masterRels=masterPath?await relsOf(masterPath):new Map();
    const masterTheme=[...masterRels.values()].find(r=>r.type===R+'/theme')?.target;
    ({scheme,fonts,fmt}=masterTheme&&zip.file(masterTheme)?await themeOf(masterTheme):defaultTheme);

    const mapping = sdoc.getElementsByTagNameNS(A,'overrideClrMapping')[0]
      ?? layoutDoc?.getElementsByTagNameNS(A,'overrideClrMapping')[0]
      ?? masterDoc?.getElementsByTagNameNS(P,'clrMap')[0];
    const colorOf = (holder: Element | null | undefined) => resolveColor(kid(holder, 'solidFill'), mapping);
    const colorOpacity=(holder:Element|null|undefined):number|undefined=>inkOpacity(kid(holder,'solidFill'));
    const inkOpacity=(solid:Element|null|undefined):number|undefined=>{
      if(!solid)return;
      const color=kids(solid).find(e=>e.namespaceURI===A&&['srgbClr','schemeClr','sysClr','prstClr','scrgbClr','hslClr'].includes(e.localName));
      let opacity=1;
      for(const effect of color?kids(color):[]){
        if(effect.namespaceURI!==A||!['alpha','alphaMod','alphaOff'].includes(effect.localName))continue;
        const raw=effect.getAttribute('val')??'';
        const value=/^[+-]?\d+$/.test(raw)?Number(raw)/100000:/^[+-]?\d+(?:\.\d+)?%$/.test(raw)?Number(raw.slice(0,-1))/100:NaN;
        if(!Number.isFinite(value))continue;
        opacity=Math.max(0,Math.min(1,effect.localName==='alpha'?value:effect.localName==='alphaMod'?opacity*value:opacity+value));
      }
      return opacity<1?opacity:undefined;
    };
    /** Wpis ze stylów motywu (wypełnienie, linia, efekt), do którego odwołuje się kształt. */
    const themed=(ref:Element|null|undefined,tag:'fillStyleLst'|'lnStyleLst'|'effectStyleLst'):{entry:Element|null;color?:string}|undefined=>{
      const idx=Number(ref?.getAttribute('idx'));if(!ref||!(idx>0))return;
      const list=idx>=1001&&tag==='fillStyleLst'?kids(kid(fmt,'bgFillStyleLst')??ref)[idx-1001]:kid(fmt,tag)&&kids(kid(fmt,tag)!)[idx-1];
      return {entry:list??null,color:resolveColor(ref,mapping)};
    };
    const gradient=(g:Element|null|undefined,own?:string,turn=0):Gradient|undefined=>{
      if(!g||g.localName!=='gradFill')return;
      const stops=kids(kid(g,'gsLst')??g,'gs').flatMap(s=>{
        const color=resolveColor(s,mapping,own),at=Number((s.getAttribute('pos')??'').replace('%','000'))/100000,opacity=inkOpacity(s);
        return color&&at>=0&&at<=1?[{at,color,...(opacity!==undefined?{opacity}:{})}]:[];
      });
      const path=kid(g,'path'),lin=kid(g,'lin')?.getAttribute('ang'),angle=lin?Number(lin)/60000:turn;
      return makeGradient(path?'radial':'linear',Number.isFinite(angle)?angle:0,stops);
    };
    /** Cień z obiektu albo z motywu; pusta lista efektów go wyłącza. */
    const shadowIn=(pr:Element|null|undefined,ref:Element|null|undefined,rotation=0):Shadow|undefined=>{
      const direct=kid(pr,'effectLst'),theme=direct||kid(pr,'effectDag')?undefined:themed(ref,'effectStyleLst');
      const s=kid(direct??kid(theme?.entry,'effectLst'),'outerShdw');if(!s)return;
      const n=(k:string)=>{const v=Number(s.getAttribute(k)??0);return Number.isFinite(v)?v:0;};
      const turn=/^(0|false)$/.test(s.getAttribute('rotWithShape')??'')?0:rotation,dir=(n('dir')/60000+turn)*Math.PI/180,dist=n('dist')/EMU;
      return shadowOf({shadow:{dx:dist*Math.cos(dir),dy:dist*Math.sin(dir),blur:Math.max(0,n('blurRad')/EMU),color:resolveColor(s,mapping,theme?.color)??'#000000',opacity:inkOpacity(s)??1}});
    };
    const lineWidth=(ln:Element|null|undefined,ref:Element|null|undefined):number=>{
      for(const w of [ln?.getAttribute('w'),themed(ref,'lnStyleLst')?.entry?.getAttribute('w')])if(w&&/^\d+$/.test(w))return Number(w)/EMU;
      return 1;
    };
    const lineColor=(ln:Element|null|undefined,ref:Element|null|undefined):string|undefined=>{
      const own=colorOf(ln)??gradient(kid(ln,'gradFill'))?.base;if(own)return own;
      const t=themed(ref,'lnStyleLst');return t&&(resolveColor(kid(t.entry,'solidFill'),mapping,t.color)??gradient(kid(t.entry,'gradFill'),t.color)?.base??t.color);
    };
    const strokeProps=(line:Element|null)=>{
      const lineOpacity=colorOpacity(line);
      const cap=line?.getAttribute('cap'),lineCap:LineCap|undefined=cap==='rnd'?'round':cap==='sq'?'square':cap==='flat'?'flat':undefined;
      const lineJoin:LineJoin|undefined=kid(line,'round')?'round':kid(line,'bevel')?'bevel':kid(line,'miter')?'miter':undefined;
      return {...(lineOpacity!==undefined?{lineOpacity}:{}),...(lineCap?{lineCap}:{}),...(lineJoin?{lineJoin}:{})};
    };

    // OOXML defines idx=0 and type=obj as placeholder defaults. Explicit
    // idx="0" and implicit idx must match the same layout placeholder.
    const matchesPlaceholder = (ph:Element,type:string|null,idx:string|null):boolean => {
      if(idx!==null)return (ph.getAttribute('idx')??'0')===idx;
      if(type!==null)return (ph.getAttribute('type')??'obj')===type;
      return (ph.getAttribute('idx')??'0')==='0';
    };
    // Wzorzec ma po jednym polu każdego rodzaju, a numery idx dotyczą tylko układów (2 to w nim data, nie druga kolumna).
    const inheritsFrom = (doc:Document|null,ph:Element,type:string|null,idx:string|null):boolean => doc!==masterDoc||!doc ? matchesPlaceholder(ph,type,idx)
      : (ph.getAttribute('type')??'body')===(type==='title'||type==='ctrTitle'?'title':type==='dt'||type==='ftr'||type==='sldNum'?type:'body');
    // pozycje placeholderów z layoutu / wzorca
    const phXf = (doc: Document | null, type: string | null, idx: string | null): Xf | null => {
      if (!doc) return null;
      for (const sp of Array.from(doc.getElementsByTagNameNS(P, 'sp'))) {
        const ph = sp.getElementsByTagNameNS(P, 'ph')[0];
        if (!ph) continue;
        if (matchesPlaceholder(ph,type,idx)) {
          const x = xfOf(kid(kid(sp, 'spPr'), 'xfrm'));
          if (x) return x;
        }
      }
      return null;
    };
    const coordinate = (el: Element, key: string, extent = false): number => {
      const raw = el.getAttribute(key) ?? '';
      const value = Number(raw);
      if (!/^[+-]?\d+$/.test(raw) || !Number.isSafeInteger(value) || (extent && value < 0))
        throw new Error('Niepoprawna geometria obiektu PPTX.');
      return value / EMU;
    };
    const xfOf = (xf: Element | null): Xf | null => {
      if (!xf) return null;
      const off = kid(xf, 'off'), ext = kid(xf, 'ext');
      if (!off || !ext) return null;
      const raw=xf.getAttribute('rot');
      const rotation=raw&&/^[+-]?\d+$/.test(raw)?normalizeRotation(Number(raw)/60000):undefined;
      return { rotation, fh: /^(1|true)$/.test(xf.getAttribute('flipH') ?? ''), fv: /^(1|true)$/.test(xf.getAttribute('flipV') ?? ''), x: coordinate(off,'x'), y: coordinate(off,'y'), w: coordinate(ext,'cx',true), h: coordinate(ext,'cy',true) };
    };
    const styleSize = (kind: 'title' | 'body' | 'other'): number | undefined => {
      const tag = kind === 'title' ? 'titleStyle' : kind === 'body' ? 'bodyStyle' : 'otherStyle';
      const el = masterDoc?.getElementsByTagNameNS(P, tag)[0];
      const sz = kid(kid(kid(el ?? null, 'lvl1pPr'), 'defRPr'), 'x') ?? kid(kid(el ?? null, 'lvl1pPr'), 'defRPr');
      const v = sz?.getAttribute('sz');
      return v ? parseInt(v, 10) / 100 : undefined;
    };

    const slide: Slide = { els: [] };
    const spOf = new Map<string, El>(), ties: { line: El; which: 'from' | 'to'; id: string; site?: number }[] = [], slideNo = deck.slides.length + 1;
    const approximate = () => { if (nativeEls) approximated.add(slideNo); };
    const partOf = (rels: unknown) => (rels === srels ? rel.target : rels === lrels ? layoutPath! : masterPath!);
    const keepObj = async (node: Element, rels: unknown, label: string) => {
      const key = 'k' + newId(); (deck.keep ??= {})[key] = await captureAnchor(zip, node, await readRels(zip, partOf(rels)), label, { x: 0, y: 0, w: 0, h: 0 }); return key;
    };
    /** Obiekt, którego nie edytujemy: na slajdzie tabliczka albo obraz zastępczy, w pliku oryginał. */
    const keptEl = async (node: Element, rels: Map<string, { target: string; type: string; external?: boolean }>, label: string, pos: { x: number; y: number; w: number; h: number }, preview?: Element): Promise<El> => {
      const raw = await keepObj(node, rels, label), rid = preview?.getElementsByTagNameNS(A, 'blip')[0]?.getAttributeNS(R, 'embed'), pic = rid ? rels.get(rid) : undefined;
      const img = pic && !pic.external && pic.type === R + '/image' ? await addMedia(pic.target) : null;
      return img ? { id: newId(), type: 'image', ...pos, img, raw, name: label }
        : { id: newId(), type: 'rect', ...pos, raw, fill: '#f1f1f1', line: '#bbbbbb', anchor: 'middle', paras: [{ runs: [{ t: `[${label}]`, size: 14, color: '#777777' }], align: 'center' }] };
    };
    const name = kid(slideRoot,'cSld')?.getAttribute('name');
    if(name?.trim()) slide.name=name;
    if (/^(0|false)$/.test(slideRoot.getAttribute('show')??''))slide.hidden=true;
    const section = sectionOf.get(sid.getAttribute('id') ?? '');
    if (section) slide.section = section;
    if ([sdoc, layoutDoc].some((d) => /^(0|false)$/.test(d?.documentElement.getAttribute('showMasterSp') ?? ''))) slide.hideMaster = true;
    // tło
    const bgOf = (doc: Document | null): string | undefined => {
      const bgPr = doc?.getElementsByTagNameNS(P, 'bgPr')[0];
      return bgPr ? colorOf(bgPr) : resolveColor(doc?.getElementsByTagNameNS(P, 'bgRef')[0], mapping);
    };
    const tr = sdoc.getElementsByTagNameNS(P, 'transition')[0];
    if (tr) {
      const speed=tr.getAttribute('spd');if(validTransitionSpeed(speed)&&speed!=='med')slide.transitionSpeed=speed;
      const raw=tr.getAttribute('advTm'),seconds=raw&&/^\d+$/.test(raw)?Number(raw)/1000:undefined;
      if(validAdvanceAfter(seconds))slide.advanceAfter=seconds;
      const effects=kids(tr).filter(e=>e.namespaceURI===P);
      const effect=effects.find(e=>isMaskTransition(e.localName)||['fade','zoom','push','wipe','split','cover','pull','cut'].includes(e.localName));
      if(effect){
        const type=effect.localName;
        if(type==='fade'||type==='zoom'||type==='push'||type==='wipe'||type==='split'||type==='cover'||isMaskTransition(type))slide.transition=type;
        else slide.transition='push';
        if(type==='push'||type==='wipe'){
          const dir=effect.getAttribute('dir'),direction=dir==='r'?'right':dir==='u'?'up':dir==='d'?'down':dir==='l'?'left':undefined;
          if(validTransitionDirection(direction)&&direction!=='left')slide.transitionDirection=direction;
        }
        if(type==='cover'){
          const dir=Object.entries(COVER_DIRECTIONS).find(([,v])=>v===effect.getAttribute('dir'))?.[0];
          if(validCoverDirection(dir)&&dir!=='left')slide.coverDirection=dir;
        }
        if(isPatternTransition(type)){
          const axis=effect.getAttribute('dir')==='vert'?'vertical':'horizontal';
          if(validPatternOrientation(axis)&&axis!=='horizontal')slide.patternOrientation=axis;
        }
        if(type==='wheel'){
          const raw=effect.getAttribute('spokes'),spokes=raw&&/^\d+$/.test(raw)?Number(raw):4;
          if(validWheelSpokes(spokes)&&spokes!==4)slide.wheelSpokes=spokes;
        }
        if(type==='zoom'&&effect.getAttribute('dir')==='out')slide.zoomDirection='out';
        if(type==='split'){
          const orient=effect.getAttribute('orient'),direction=effect.getAttribute('dir');
          const axis=orient===null||orient==='horz'?'horizontal':orient==='vert'?'vertical':undefined;
          if(validSplitOrientation(axis)&&axis!=='vertical')slide.splitOrientation=axis;
          if(validSplitDirection(direction)&&direction!=='out')slide.splitDirection=direction;
        }
      }
    }
    const noteRels=[...srels.values()].filter(r=>r.type.endsWith('/notesSlide'));
    if(noteRels.length>1)throw new Error('Uszkodzony plik PPTX (niejednoznaczne notatki slajdu).');
    const notesPath=noteRels[0]?.target;
    const nxml=notesPath?await read(notesPath):null;
    if(notesPath&&!nxml)throw new Error('Uszkodzony plik PPTX (brak pliku notatek slajdu).');
    if (nxml) {
      const nd = parse(nxml);
      // Resolve compatibility branches before walking shapes, so a fallback
      // never repeats the text of the selected representation.
      const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
      for (const group of Array.from(nd.getElementsByTagNameNS(mc,'AlternateContent')).reverse()) {
        const choices = kids(group,'Choice');
        const branch = choices.find(c => c.getElementsByTagNameNS(A,'t').length) ?? kid(group,'Fallback') ?? choices[0];
        if (branch) group.replaceWith(...kids(branch));
      }
      for (const sp of Array.from(nd.getElementsByTagNameNS(P, 'sp'))) {
        const ph = sp.getElementsByTagNameNS(P, 'ph')[0];
        if (!ph || ['body','obj'].includes(ph.getAttribute('type') ?? 'obj')) {
          const counters: number[] = [];
          const lines = kids(kid(sp,'txBody') ?? sp,'p').map(p => {
            const text = kids(p).map(node => {
              if (node.localName === 'br') return '\n';
              if (node.localName === 'fld' && node.getAttribute('type') === 'slidenum') return String(deck.slides.length + 1);
              return kid(node,'t')?.textContent ?? '';
            }).join('');
            const props = kid(p,'pPr');
            const level = Math.min(8,Math.max(0,parseInt(props?.getAttribute('lvl') ?? '0',10) || 0));
            counters.length = level + 1;
            const auto = kid(props,'buAutoNum');
            if (!auto) counters[level] = 0;
            if (!text.trim()) return text;
            let marker = kid(props,'buChar')?.getAttribute('char') ?? '';
            if (auto) {
              const rawStart = Number(auto.getAttribute('startAt'));
              const start = Number.isSafeInteger(rawStart) && rawStart >= 1 && rawStart <= 32767 ? rawStart : 1;
              const n = counters[level] = counters[level] ? counters[level] + 1 : start;
              const type = auto.getAttribute('type') ?? '';
              let label = String(n);
              // A speaker's Roman and alphabetic list labels are part of the
              // plain-text notes. Do not silently convert them to decimals.
              if (/^alpha(?:Lc|Uc)/.test(type)) {
                let v = n; label = '';
                while (v > 0) { v--; label = String.fromCharCode(65 + v % 26) + label; v = Math.floor(v / 26); }
                if (type.startsWith('alphaLc')) label = label.toLowerCase();
              } else if (/^roman(?:Lc|Uc)/.test(type) && n <= 3999) {
                let v = n; label = '';
                for (const [value, letter] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']] as const)
                  while (v >= value) { label += letter; v -= value; }
                if (type.startsWith('romanLc')) label = label.toLowerCase();
              }
              marker = type.endsWith('ParenBoth') ? '(' + label + ')' : label + (type.endsWith('ParenR') ? ')' : type.endsWith('Plain') ? '' : '.');
            }
            return marker ? '  '.repeat(level) + marker + ' ' + text : text;
          });
          const txt = lines.join('\n');
          if (txt.length) slide.notes = slide.notes!==undefined ? slide.notes + '\n' + txt : txt;
        }
      }
    }
    const white = (c?: string) => !!c && /^#f{6}$/i.test(c);
    const firstMaster = !deckMasterPath && !!masterDoc;
    if (firstMaster) deckMasterPath = masterPath;
    const ownMaster = !!deckMasterPath && masterPath === deckMasterPath;
    const differentMaster=!!deckMasterPath&&!!masterPath&&!!masterDoc&&!ownMaster;
    const masterBg = bgOf(masterDoc);
    // Własne tło slajdu zostaje w oryginale; obraz w tle pokazujemy także w edytorze.
    const bgEl = (doc: Document | null) => kid(kid(doc?.documentElement ?? null, 'cSld'), 'bg');
    const ownBg = bgEl(sdoc);
    slide.src = { hideXml: /^(0|false)$/.test(slideRoot.getAttribute('showMasterSp') ?? ''), ...(ownBg ? { bgXml: await keepObj(ownBg, srels, 'tło') } : {}) };
    for (const [doc, rels] of [[sdoc, srels], [layoutDoc, lrels], [masterDoc, masterRels]] as [Document | null, Map<string, { target: string; type: string; external?: boolean }>][]) {
      const b = bgEl(doc); if (!b) continue;
      const rid = kid(kid(kid(b, 'bgPr'), 'blipFill'), 'blip')?.getAttributeNS(R, 'embed'), pic = rid ? rels.get(rid) : undefined;
      const img = pic && !pic.external ? await addMedia(pic.target).catch(() => null) : null; if (img) slide.bgImg = img;
      break;
    }
    slide.bg = bgOf(sdoc) ?? bgOf(layoutDoc) ?? (ownMaster ? undefined : masterBg);
    // The local model has one shared master. A different master's white
    // background must stay explicit rather than inherit the first master's.
    if(differentMaster)slide.bg??='#ffffff';
    else if (white(slide.bg) && (!masterBg || white(masterBg))) slide.bg = undefined;

    /** Domyślne wyrównanie symbolu zastępczego: układ -> wzorzec (lstStyle) -> style tekstu wzorca. */
    const phAlgn = (type: string | null, idx: string | null, kind: 'title' | 'body' | 'other'): string | null => {
      for (const doc of [layoutDoc, masterDoc]) {
        if (!doc) continue;
        for (const sp of Array.from(doc.getElementsByTagNameNS(P, 'sp'))) {
          const ph = sp.getElementsByTagNameNS(P, 'ph')[0]; if (!ph) continue;
          if (inheritsFrom(doc,ph,type,idx)) {
            const al = kid(kid(kid(kid(sp, 'txBody'), 'lstStyle'), 'lvl1pPr'), 'x')?.getAttribute('algn') ?? kid(kid(kid(sp, 'txBody'), 'lstStyle'), 'lvl1pPr')?.getAttribute('algn');
            if (al) return al;
          }
        }
      }
      const tag = kind === 'title' ? 'titleStyle' : kind === 'body' ? 'bodyStyle' : 'otherStyle';
      const st = masterDoc?.getElementsByTagNameNS(P, tag)[0];
      return kid(st ?? null, 'lvl1pPr')?.getAttribute('algn') ?? null;
    };
    const phAnchor=(type:string|null,idx:string|null):string|null=>{
      for(const doc of [layoutDoc,masterDoc]){
        if(!doc)continue;
        for(const sp of Array.from(doc.getElementsByTagNameNS(P,'sp'))){
          const ph=sp.getElementsByTagNameNS(P,'ph')[0];if(!ph||!inheritsFrom(doc,ph,type,idx))continue;
          const anchor=kid(kid(sp,'txBody'),'bodyPr')?.getAttribute('anchor');
          if(anchor&&['t','ctr','b'].includes(anchor))return anchor;
        }
      }
      return null;
    };
    const fontRefName=(node:Element):string|undefined=>{
      const ref=kid(kid(node,'style'),'fontRef')?.getAttribute('idx');
      return ref==='major'?fonts.get('+mj-lt'):ref==='minor'?fonts.get('+mn-lt'):undefined;
    };
    /** Kolor tekstu z <p:style><a:fontRef> (np. biały w kształtach z PowerPointa). */
    const fontRefColor = (node: Element): string | undefined => {
      return resolveColor(kid(kid(node, 'style'), 'fontRef'), mapping);
    };
    /** Czcionka pola z układu, wzorca i stylów tekstu wzorca – dla każdego poziomu osobno. */
    const inherited = (type: string | null, idx: string | null, kind: 'title' | 'body' | 'other') => {
      const lists: Element[] = [];
      for (const [doc, i] of [[layoutDoc, idx], [masterDoc, null]] as [Document | null, string | null][]) for (const sp of Array.from(doc?.getElementsByTagNameNS(P, 'sp') ?? [])) {
        const ph = sp.getElementsByTagNameNS(P, 'ph')[0]; if (!ph) continue;
        const same = doc === layoutDoc ? matchesPlaceholder(ph, type, i) : (ph.getAttribute('type') ?? 'body') === (kind === 'title' ? 'title' : kind === 'body' || type === 'subTitle' || type === 'obj' || type === null ? 'body' : type);
        if (same) { const l = kid(kid(sp, 'txBody'), 'lstStyle'); if (l) lists.push(l); break; }
      }
      const st = masterDoc?.getElementsByTagNameNS(P, kind === 'title' ? 'titleStyle' : kind === 'body' || type === 'subTitle' ? 'bodyStyle' : 'otherStyle')[0]; if (st) lists.push(st);
      return Object.assign((level: number): { size?: number; color?: string; font?: string; b?: boolean } => {
        const defs = lists.flatMap((l) => kid(kid(l, `lvl${level}pPr`), 'defRPr') ?? []), of = (n: string) => defs.map((d) => d.getAttribute(n)).find((v) => v !== null);
        const sz = Number(of('sz')), color = defs.map((d) => colorOf(d)).find(Boolean), f = defs.map((d) => kid(d, 'latin')?.getAttribute('typeface')).find(Boolean), b = of('b');
        return { ...(sz > 0 ? { size: sz / 100 } : {}), ...(color && !/^#0{6}$/.test(color) ? { color } : {}), ...(f ? { font: f.startsWith('+') ? fonts.get(f) : f } : {}), ...(b === '1' || b === 'true' ? { b: true } : {}) };
      }, { lists });
    };
    const defaultText = kid(pres.documentElement, 'defaultTextStyle');
    const defaultLatin = kid(kid(kid(defaultText,'lvl1pPr'),'defRPr'),'latin')?.getAttribute('typeface'), defaultFont = defaultLatin?.startsWith('+') ? fonts.get(defaultLatin) : defaultLatin;
    const parasOf = (tx: Element | null, defSize: number | undefined, bulletDefault: boolean, bold: boolean, dAl: string | null = null, dfc?: string, rels?:Map<string,{target:string;type:string;external?:boolean}>, defFont?:string, inh?:ReturnType<typeof inherited>, fit?:{scale:number;less:number}): Para[] => {
      const out: Para[] = [], above = inh?.lists ?? (defaultText ? [defaultText] : []);
      const drawingKid = (el: Element | null | undefined, name: string) =>
        el ? kids(el, name).find(e => e.namespaceURI === A) ?? null : null;
      for (const p of kids(tx ?? document.createElement('x'), 'p').filter(e => e.namespaceURI === A)) {
        const pPr = drawingKid(p, 'pPr');
        const level = Number(pPr?.getAttribute('lvl') ?? 0) + 1;
        const list = kid(tx,'lstStyle');
        const inherited = kid(list, 'lvl' + level + 'pPr');
        const general = kid(list, 'defPPr');
        const generalRun = kid(general, 'defRPr');
        // Od akapitu przez pole i układ do wzorca: pierwszy, który coś ustawia, decyduje.
        const chain = [pPr, inherited, general, ...above.map((l) => kid(l, 'lvl' + level + 'pPr'))];
        const al = chain.map((q) => q?.getAttribute('algn')).find(Boolean) ?? dAl;
        const rtl=pPr?.getAttribute('rtl')??inherited?.getAttribute('rtl')??general?.getAttribute('rtl');
        const dir=rtl==='1'||rtl==='true'?'rtl':rtl==='0'||rtl==='false'?'ltr':undefined;
        const bullets = (el:Element|null) => kid(el,'buNone') ? false :
          kid(el,'buChar') || kid(el,'buAutoNum') || kid(el,'buBlip') ? true : undefined;
        const bullet = chain.map(bullets).find((b) => b !== undefined) ?? bulletDefault;
        const bulletLevel=bullet&&validBulletLevel(level-1)&&level>1?level-1:undefined;
        const bulletProperty=chain.find(q=>bullets(q)!==undefined);
        const bulletFont=chain.find(q=>kid(q,'buFont')||kid(q,'buFontTx'));
        const bulletChar=bullet?safeBulletChar(plainBullet(kid(bulletProperty,'buChar')?.getAttribute('char'),kid(bulletFont,'buFont')?.getAttribute('typeface'))):undefined;
        const markRule=(names:string[])=>bullet?chain.map(q=>names.map(n=>drawingKid(q,n)).find(Boolean)).find(Boolean):undefined;
        const markColor=(e=>e?.localName==='buClr'?resolveColor(e,mapping):undefined)(markRule(['buClr','buClrTx']));
        const sizeRule=markRule(['buSzPct','buSzPts','buSzTx']),sizeRaw=sizeRule?.getAttribute('val')??'';
        const auto=bullet?kid(bulletProperty,'buAutoNum'):null,numberFormat=auto?.getAttribute('type')?.replace(/ParenBoth$/,'ParenR').replace(/Plain$/,'Period');
        const startRaw=auto?.getAttribute('startAt');
        const numberStart=startRaw!==undefined&&startRaw!==null&&/^\d+$/.test(startRaw)?Number(startRaw):undefined;
        const indentOf=(attr:string,defaultValue:number)=>{
          const raw=chain.map(q=>q?.getAttribute(attr)).find(v=>v!==null&&v!==undefined);
          const val=raw!==null&&raw!==undefined&&/^[+-]?\d+$/.test(raw)?Number(raw)/EMU:undefined;
          return validIndent(val)&&val!==defaultValue?val:undefined;
        };
        const indentLeft=indentOf('marL',bullet&&dir!=='rtl'?27*level:0);
        const indentRight=indentOf('marR',bullet&&dir==='rtl'?27*level:0);
        const firstLineIndent=indentOf('indent',bullet?-27:0);
        const spacingOf=(tag:string,kind:string,divisor:number)=>{
          const property=chain.map(q=>drawingKid(q,tag)).find(q=>q!==null);
          const raw=drawingKid(property,kind)?.getAttribute('val');
          if(raw===undefined||raw===null)return undefined;
          return /^\d+$/.test(raw)?Number(raw)/divisor:kind==='spcPct'&&/^\d+(?:\.\d+)?%$/.test(raw)?Number(raw.slice(0,-1))/100:undefined;
        };
        const lineSpacing=spacingOf('lnSpc','spcPct',100000),lineSpacingPt=spacingOf('lnSpc','spcPts',100);
        
        const dflt = kid(inherited,'defRPr'), para = kid(pPr,'defRPr');
        const runs: Run[] = [];
        const addRun = (rPr: Element | null, t: string) => {
          const r: Run = { t };
          const prop = (k:string) => rPr?.getAttribute(k) ?? para?.getAttribute(k) ?? dflt?.getAttribute(k) ?? generalRun?.getAttribute(k);
          const language=safeTextLanguage(prop('lang'));if(language&&language!=='pl-PL')r.lang=language;
          const sp=prop('spc'),tracking=sp!==null&&sp!==undefined&&/^[+-]?\d+$/.test(sp)?Number(sp)/100:undefined;
          if(validTracking(tracking))r.tracking=tracking;
          const szv = prop('sz');
          const from=inh?.(level);
          const size = szv ? parseInt(szv, 10) / 100 : from?.size ?? defSize;
          if (size) r.size = fit ? Math.round(size*fit.scale*100)/100 : size;
          else if (fit) r.size = 18*fit.scale;
          const b = prop('b'); if (b === '1' || b === 'true' || (b == null && (bold || from?.b))) r.b = true;
          const i = prop('i'); if (i === '1' || i === 'true') r.i = true;
          const u = prop('u'); if (u && u !== 'none'){r.u=true;if(u==='dbl')r.underlineStyle='double';else if(u==='wavy'||u==='wavyDbl'||u==='wavyHeavy')r.underlineStyle='wave';
            const ink=[rPr,para,dflt,generalRun].find(prop=>drawingKid(prop,'uFill')||drawingKid(prop,'uFillTx'));
            const underlineColor=colorOf(drawingKid(ink,'uFill'));if(underlineColor)r.underlineColor=underlineColor;
          }
          const strike=prop('strike'); if(strike==='sngStrike'||strike==='dblStrike'){r.strike=true;if(strike==='dblStrike')r.strikeStyle='double';}
          const caps=prop('cap');if(caps==='all'||caps==='small')r.caps=caps;
          const highlight=resolveColor(drawingKid(rPr,'highlight')??drawingKid(para,'highlight')??drawingKid(dflt,'highlight')??drawingKid(generalRun,'highlight'),mapping);
          if(highlight)r.highlight=highlight;
          const baseline=Number(prop('baseline')??0);
          if(Number.isFinite(baseline)&&baseline!==0){
            r.script=baseline>0?'super':'sub';
            if(validScriptBaseline(baseline/1000)&&baseline!==(baseline>0?30000:-25000))r.baseline=baseline/1000;
          }
          const c = colorOf(rPr) ?? colorOf(para) ?? colorOf(dflt) ?? colorOf(generalRun) ?? dfc ?? from?.color; if (c) r.color = c;
          const f = (kid(rPr,'latin') ?? kid(para,'latin') ?? kid(dflt,'latin') ?? kid(generalRun,'latin'))?.getAttribute('typeface');
          const resolved=f?(f.startsWith('+')?fonts.get(f):f):undefined;
          const family=safeFontFamily(resolved)??safeFontFamily(defFont)??safeFontFamily(from?.font)??(inh?undefined:safeFontFamily(defaultFont));if(family)r.font=family;
          const link=drawingKid(rPr,'hlinkClick')?.getAttributeNS(R,'id');
          const rel=link?rels?.get(link):undefined;
          if(rel?.external&&rel.type===R+'/hyperlink')r.href=safeSlideHref(rel.target);
          runs.push(r);
        };
        for (const c of kids(p)) {
          if (c.namespaceURI !== A) continue;
          if (c.localName === 'fld' && c.getAttribute('type') === 'slidenum') addRun(drawingKid(c, 'rPr'), NUM_FIELD);
          else if (c.localName === 'r' || c.localName === 'fld') addRun(drawingKid(c, 'rPr'), drawingKid(c, 't')?.textContent ?? '');
          else if (c.localName === 'br') addRun(drawingKid(c, 'rPr'), '\n');
        }
        // PowerPoint stores the insertion formatting of an empty paragraph
        // in endParaRPr rather than in a text run.
        const endProps=drawingKid(p,'endParaRPr');
        if(!runs.length&&endProps&&(['sz','b','i','u','strike','baseline','spc','cap'].some(k=>endProps.hasAttribute(k))||kid(endProps,'solidFill')||kid(endProps,'highlight')||kid(endProps,'uFill')||kid(endProps,'latin')||(safeTextLanguage(endProps.getAttribute('lang'))??'pl-PL')!=='pl-PL'))addRun(endProps,'');
        // Odstęp w procentach liczy się od rozmiaru tekstu.
        const spaceOf=(tag:string)=>{const share=spacingOf(tag,'spcPct',100000);return spacingOf(tag,'spcPts',100)??(share!==undefined?Math.round(share*(runs[0]?.size??inh?.(level).size??defSize??18)*100)/100:undefined);};
        const before=spaceOf('spcBef'),after=spaceOf('spcAft'),single=fit?.less?Math.max(0.1,(lineSpacing??1)-fit.less):lineSpacing;
        const lead=runs.find(r=>r.t)??runs[0];
        const markSize=sizeRule?.localName==='buSzPct'?(sizeRaw.endsWith('%')?parseFloat(sizeRaw)/100:Number(sizeRaw)/100000):sizeRule?.localName==='buSzPts'?Math.round(Number(sizeRaw)/100*(fit?.scale??1)/(lead?.size??18)*1000)/1000:undefined;
        out.push({ runs, ...(dir?{dir}:{}), ...(bulletLevel?{bulletLevel}:{}),...(bulletChar&&bulletChar!=='•'?{bulletChar}:{}),...(markColor&&markColor!==(lead?.color??'#000000')?{markColor}:{}),...(validMarkSize(markSize)&&markSize!==1?{markSize}:{}),...(validNumberFormat(numberFormat)?{numberFormat,...(validNumberStart(numberStart)?{numberStart}:{})}:{}),...(indentLeft!==undefined?{indentLeft}:{}),...(indentRight!==undefined?{indentRight}:{}),...(firstLineIndent!==undefined?{firstLineIndent}:{}), ...(validFixedLineSpacing(lineSpacingPt)?{lineSpacingPt}:validLineSpacing(single)?{lineSpacing:single}:{}),...(validParagraphSpace(before)?{spaceBefore:before}:{}),...(validParagraphSpace(after)?{spaceAfter:after}:{}), align: al === 'ctr' ? 'center' : al === 'r' ? 'right' : al === 'just' || al === 'justLow' || al === 'dist' ? 'justify' : undefined, bullet: bullet || undefined });
      }
      return out;
    };

    type Tf = { ox: number; oy: number; sx: number; sy: number };
    /** `master` – czytamy wzorzec: bez symboli zastępczych. */
    let curSpid = '';
    const groupOf: Record<string, string> = {};
    const readNode = async (node: Element, tf: Tf, els: El[], rels: Map<string, { target: string; type: string; external?:boolean }>, master = false) => {
      const objectLink=(nv:Element|null)=>{
        const id=kid(kid(nv,'cNvPr'),'hlinkClick')?.getAttributeNS(R,'id');
        const rel=id?rels.get(id):undefined;
        const href=rel?.external&&rel.type===R+'/hyperlink'?safeSlideHref(rel.target):undefined;
        const name=safeObjectName(kid(nv,'cNvPr')?.getAttribute('name'));
        return {...(href?{href}:{}),...(name?{name}:{})};
      };
      // Flatten uniform group transforms completely: geometry and the
      // visual sizes inside each shape must scale together. Non-uniform
      // groups cannot be reproduced exactly by a single font/line size.
      const visualScale = Number.isFinite(tf.sx)&&tf.sx>0&&Math.abs(tf.sx-tf.sy)<=1e-8*Math.max(tf.sx,tf.sy)?tf.sx:1;
      const scaleNew = (el:El):El => {
        if(visualScale===1)return el;
        const scaled=(value:number)=>{
          const result=value*visualScale;
          if(!Number.isFinite(result)||result<0||(value>0&&result===0))throw new Error('Niepoprawna skala grupy PPTX.');
          return result;
        };
        if(el.lineW!==undefined)el.lineW=scaled(el.lineW);
        if(el.shadow)el.shadow={...el.shadow,dx:el.shadow.dx*visualScale,dy:el.shadow.dy*visualScale,blur:el.shadow.blur*visualScale};
        if(el.fs!==undefined)el.fs=scaled(el.fs);
        if(el.cellStyles){const styles=scaleTableCellStyles(el,visualScale);if(styles===null)throw new Error('Niepoprawna skala formatu komórki PPTX.');el.cellStyles=styles;}
        if(el.insets)el.insets={left:scaled(el.insets.left),top:scaled(el.insets.top),right:scaled(el.insets.right),bottom:scaled(el.insets.bottom)};
        for(const p of el.paras??[]){for(const key of ['indentLeft','indentRight','firstLineIndent'] as const)if(p[key]!==undefined){const val=p[key]!*visualScale;if(!validIndent(val))throw new Error('Niepoprawne wcięcie grupy PPTX.');p[key]=val;}if(p.lineSpacingPt!==undefined)p.lineSpacingPt=scaled(p.lineSpacingPt);if(p.spaceBefore!==undefined)p.spaceBefore=scaled(p.spaceBefore);if(p.spaceAfter!==undefined)p.spaceAfter=scaled(p.spaceAfter);for(const r of p.runs){r.size=scaled(r.size??18);if(r.tracking!==undefined){const n=r.tracking*visualScale;if(!validTracking(n))throw new Error('Niepoprawny odstęp znaków grupy PPTX.');r.tracking=n;}}}
        return el;
      };
      for (const _once of [0]) {
        if (node.namespaceURI === 'http://schemas.openxmlformats.org/markup-compatibility/2006' && node.localName === 'AlternateContent') {
          const pick = (n: string) => kids(kid(node, n) ?? node).find((e) => e.namespaceURI === P), shown = pick('Fallback') ?? pick('Choice'); if (!shown) continue;
          const box = xfOf(kid(kid(shown, 'spPr') ?? kid(shown, 'grpSpPr') ?? shown, 'xfrm')) ?? xfOf(kid(kid(pick('Choice') ?? shown, 'spPr') ?? pick('Choice') ?? shown, 'xfrm')); if (!box) continue;
          curSpid = shown.getElementsByTagNameNS(P, 'cNvPr')[0]?.getAttribute('id') ?? '';
          els.push(await keptEl(node, rels, 'Obiekt z PowerPointa', { x: tf.ox + box.x * tf.sx, y: tf.oy + box.y * tf.sy, w: box.w * tf.sx, h: box.h * tf.sy }, shown));
          continue;
        }
        if (node.namespaceURI !== P) continue;
        const name = node.localName;
        if (name === 'grpSp') {
          const first = els.length;
          const groupPr = kids(node, 'grpSpPr').find(e => e.namespaceURI === P);
          const drawingChild = (el: Element | null | undefined, name: string) =>
            el ? kids(el, name).find(e => e.namespaceURI === A) ?? null : null;
          const gx = drawingChild(groupPr, 'xfrm');
          const off = drawingChild(gx, 'off'), ext = drawingChild(gx, 'ext'), co = drawingChild(gx, 'chOff'), ce = drawingChild(gx, 'chExt');
          if (off && ext && co && ce) {
            const g = (e: Element, a: string) => coordinate(e, a, a === 'cx' || a === 'cy');
            const groupW = g(ext,'cx'), groupH = g(ext,'cy'), childW = g(ce,'cx'), childH = g(ce,'cy');
            const sx = groupW > 0 && childW > 0 ? groupW / childW : 1;
            const sy = groupH > 0 && childH > 0 ? groupH / childH : 1;
            await walk(node, { ox: tf.ox + (g(off, 'x') - g(co, 'x') * sx) * tf.sx, oy: tf.oy + (g(off, 'y') - g(co, 'y') * sy) * tf.sy, sx: tf.sx * sx, sy: tf.sy * sy }, els, rels, master);
            const flipX = /^(1|true)$/.test(gx?.getAttribute('flipH') ?? '');
            const flipY = /^(1|true)$/.test(gx?.getAttribute('flipV') ?? '');
            if (flipX || flipY) {
              const twiceX = 2 * tf.ox + (2 * g(off,'x') + (g(ext,'cx') || g(ce,'cx'))) * tf.sx;
              const twiceY = 2 * tf.oy + (2 * g(off,'y') + (g(ext,'cy') || g(ce,'cy'))) * tf.sy;
              for (const child of els.slice(first)) {
                if (flipX) child.x = twiceX - child.x - child.w;
                if (flipY) child.y = twiceY - child.y - child.h;
                if(flipX!==flipY&&validRotation(child.rotation))child.rotation=normalizeRotation(-child.rotation);
                if (isLine(child.type)||child.type==='image'||isPolygon(child.type)) {
                  if (flipX) child.fh = !child.fh;
                  if (flipY) child.fv = !child.fv;
                }
              }
            }
          } else await walk(node, tf, els, rels, master);
          if (els.length > first + 1) {
            const group = newId();
            for (const child of els.slice(first)) child.grp = group;
            const gid = kid(kid(node, 'nvGrpSpPr'), 'cNvPr')?.getAttribute('id'); if (gid) groupOf[gid] = group;
          }
          continue;
        }
        // Some producers use an ordinary shape with DrawingML line
        // geometry instead of a connector; both have the same endpoints.
        const plainLine = name === 'sp' && kid(kid(node,'spPr'),'prstGeom')?.getAttribute('prst') === 'line';
        if (name === 'cxnSp' || plainLine) {
          const nvLine = kid(node, plainLine ? 'nvSpPr' : 'nvCxnSpPr');
          if (master && kid(kid(nvLine,'nvPr'),'ph')) continue;
          const cnv = kid(nvLine, 'cNvPr');
          curSpid = cnv?.getAttribute('id') ?? '';
          const alt = attrOf(cnv,'descr')?.trim() || attrOf(cnv,'title') || '';
          const spc = kid(node, 'spPr'); const xc = xfOf(kid(spc, 'xfrm')); if (!xc) continue;
          const lnc = kid(spc, 'ln'), styleC = kid(node, 'style'), lnRefC = kid(styleC, 'lnRef');
          // Obrót linii: koniec i początek trafiają w nowe rogi, a łącznik łamany może zaczynać się pionowo.
          const geomC = kid(spc, 'prstGeom'), quarter = Math.round((xc.rotation ?? 0) / 90) % 4, turned = orientConnector(quarter, !!xc.fh, !!xc.fv);
          let conn = makeConnector(geomC?.getAttribute('prst') ?? '', kids(kid(geomC, 'avLst') ?? spc!, 'gd').map((g) => { const v = /^val (-?\d+)$/.exec(g.getAttribute('fmla') ?? ''); return v ? Number(v[1]) / 100000 : undefined; }));
          if (conn && turned.vert) conn.vert = true;
          if (xc.rotation !== undefined) {
            const cx = xc.x + xc.w / 2, cy = xc.y + xc.h / 2;
            if (conn || Math.abs(xc.rotation - quarter * 90) < 1e-6) { if (quarter % 2) [xc.w, xc.h] = [xc.h, xc.w]; xc.fh = turned.fh; xc.fv = turned.fv; }
            else {
              const a = xc.rotation * Math.PI / 180, ex = (xc.fh ? -xc.w : xc.w) / 2, ey = (xc.fv ? -xc.h : xc.h) / 2, dx = ex * Math.cos(a) - ey * Math.sin(a), dy = ex * Math.sin(a) + ey * Math.cos(a);
              xc.w = 2 * Math.abs(dx); xc.h = 2 * Math.abs(dy); xc.fh = dx < 0; xc.fv = dy < 0;
            }
            xc.x = cx - xc.w / 2; xc.y = cy - xc.h / 2;
          }
          const dashVal=kid(lnc,'prstDash')?.getAttribute('val');
          const dash=dashVal==='dot'||dashVal==='sysDot'?'dot':dashVal==='dash'||dashVal==='sysDash'||dashVal==='lgDash'?'dash':undefined;
          const marker = (end: string) => {
            const type = kid(lnc,end)?.getAttribute('type');
            return !!type && type !== 'none';
          };
          const markerStyle=(end:string):ArrowStyle|undefined=>{
            const t=kid(lnc,end)?.getAttribute('type');if(t==='arrow')return 'open';return validArrowStyle(t)?t:undefined;
          };
          const reverse = marker('headEnd') && !marker('tailEnd');
          const arrowStyle=markerStyle(reverse?'headEnd':'tailEnd'),arrowStartStyle=markerStyle('headEnd');
          const arrow = reverse || marker('tailEnd');
          if (conn && reverse) conn = reverseConnector(conn);
          const shadow = shadowIn(spc, kid(styleC, 'effectRef'));
          els.push(scaleNew({ id: newId(), type: arrow ? 'arrow' : 'line', ...objectLink(nvLine), ...strokeProps(lnc), ...(dash?{dash}:{}), doubleArrow:marker('headEnd')&&marker('tailEnd')||undefined, ...(arrowStyle&&arrowStyle!=='triangle'?{arrowStyle}:{}), ...(marker('headEnd')&&marker('tailEnd')&&arrowStartStyle&&arrowStartStyle!==(arrowStyle??'triangle')?{arrowStartStyle}:{}), alt, x: tf.ox + xc.x * tf.sx, y: tf.oy + xc.y * tf.sy, w: xc.w * tf.sx, h: xc.h * tf.sy, ...(conn ? { conn } : {}), ...(shadow ? { shadow } : {}), line: lineColor(lnc, lnRefC) ?? '#333333', lineW: kid(lnc, 'noFill') ? 0 : lineWidth(lnc, lnRefC), fh: (xc.fh !== reverse) || undefined, fv: (xc.fv !== reverse) || undefined }));
          const line = els[els.length - 1], cx = kid(nvLine, 'cNvCxnSpPr');
          for (const [tag, far] of [['stCxn', reverse], ['endCxn', !reverse]] as const) {
            const tie = kid(cx, tag), id = tie?.getAttribute('id'), site = Number(tie?.getAttribute('idx') ?? 0);
            if (id && Number.isInteger(site) && site >= 0) ties.push({ line, which: far ? 'to' : 'from', id, site });
          }
          const own = cx?.getElementsByTagNameNS(NS_OWN, 'ends')[0];
          for (const which of ['from', 'to'] as const) { const id = own?.getAttribute(which); if (id) ties.push({ line, which, id }); }
          continue;
        }
        if (name !== 'sp' && name !== 'pic' && name !== 'graphicFrame') continue;
        const nv = kid(node, name === 'sp' ? 'nvSpPr' : name === 'pic' ? 'nvPicPr' : 'nvGraphicFramePr');
        curSpid = kid(nv, 'cNvPr')?.getAttribute('id') ?? '';
        const alt = attrOf(kid(nv,'cNvPr'),'descr')?.trim() || attrOf(kid(nv,'cNvPr'),'title') || '';
        const ph = kid(kid(nv, 'nvPr'), 'ph');
        const phInfo = ph && !master ? { ph: Object.fromEntries(['type', 'idx', 'sz', 'orient'].filter((k) => ph.hasAttribute(k)).map((k) => [k, ph.getAttribute(k)!])) } : {};
        const phType = ph?.getAttribute('type') ?? null, phIdx = ph?.getAttribute('idx') ?? null;
        const spPr = name === 'graphicFrame' ? null : kid(node, 'spPr');
        if (master && ph) continue;
        let xf = xfOf(name === 'graphicFrame' ? kid(node, 'xfrm') : kid(spPr, 'xfrm'));
        if (!xf && ph) xf = phXf(layoutDoc, phType, phIdx) ?? phXf(masterDoc, phType ?? (phIdx === '1' ? 'body' : null), null);
        if (!xf) continue;
        const rotation=validRotation(xf.rotation)?xf.rotation:undefined;
        const pos = { x: tf.ox + xf.x * tf.sx, y: tf.oy + xf.y * tf.sy, w: xf.w * tf.sx, h: xf.h * tf.sy };
        // Grupa rozciągnięta nierówno: PowerPoint skaluje obrócony obiekt względem jego środka,
        // a przy obrocie bliższym pionu zamienia skale szerokości i wysokości.
        if(rotation!==undefined&&name!=='graphicFrame'&&Math.abs(tf.sx-tf.sy)>1e-8*Math.max(tf.sx,tf.sy)){
          const upright=Math.abs(Math.sin(rotation*Math.PI/180))>Math.SQRT1_2;
          const cx=pos.x+pos.w/2,cy=pos.y+pos.h/2;
          pos.w=xf.w*(upright?tf.sy:tf.sx);pos.h=xf.h*(upright?tf.sx:tf.sy);
          pos.x=cx-pos.w/2;pos.y=cy-pos.h/2;
          approximate();
        }
        if (name === 'pic') {
          const rid = kid(kid(node, 'blipFill'), 'blip')?.getAttributeNS(R, 'embed');
          const relation=rid?rels.get(rid):undefined;
          let id = relation&&!relation.external&&relation.type===R+'/image' ? await addMedia(relation.target) : null;
          const native = kid(nv, 'nvPr'), avEl = native && kids(native).find((e) => e.namespaceURI === A && /^(video|audio|quickTime|wavAudio)File$/.test(e.localName));
          let av: El['av'];
          if (avEl) {
            const all = await readRels(zip, partOf(rels)), of = (v: string | null | undefined) => (v ? all.find((x) => x.id === v) : undefined);
            const link = of(avEl.getAttributeNS(R, 'link') ?? avEl.getAttributeNS(R, 'embed')), embed = of(native!.getElementsByTagNameNS(P14, 'media')[0]?.getAttributeNS(R, 'embed'));
            const file = [embed, link].find((x) => x && !x.external && zip.file(x.target)), kind = avType(file?.target ?? '')?.kind ?? (/^(video|quickTime)/.test(avEl.localName) ? 'video' : 'audio');
            const data = file && await zip.file(file.target)!.async('uint8array'), t = file && avType(file.target);
            if (data && t && data.length <= MAX_AV) { let m = mediaCache.get(file.target); if (!m) { m = 'm' + newId(); deck.media[m] = avUri(data, t.mime); mediaCache.set(file.target, m); } av = { kind, media: m }; }
            else if (link?.external && safeAvUrl(link.target)) av = { kind, url: safeAvUrl(link.target) };
            else { els.push(await keptEl(node, rels, kind === 'video' ? 'Film' : 'Dźwięk', pos, node)); continue; }
            if (!id) { id = 'm' + newId(); deck.media[id] = NO_POSTER; }
          }
          if (!id) throw new Error('Nie można odczytać obrazu PPTX: brak obsługiwanego osadzonego pliku.');
          const alpha=kid(kid(kid(node,'blipFill'),'blip'),'alphaModFix');
          const rawAlpha=alpha?.getAttribute('amt');
          let opacity=rawAlpha!==undefined&&rawAlpha!==null?(/^\d+$/.test(rawAlpha)?Number(rawAlpha)/100000:/^\d+(?:\.\d+)?%$/.test(rawAlpha)?Number(rawAlpha.slice(0,-1))/100:NaN):alpha?1:undefined;
          if(opacity!==undefined&&!validImageOpacity(opacity)){approximate();opacity=undefined;}
          const src=kid(kid(node,'blipFill'),'srcRect');
          let crop:ImageCrop|undefined;
          if(src){
            const percentage=(name:string)=>{
              const raw=src.getAttribute(name)??'0';
              const value=/^[+-]?\d+$/.test(raw)?Number(raw)/100000:/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(raw)?Number(raw.slice(0,-1))/100:NaN;
              return value;
            };
            const candidate={left:percentage('l'),top:percentage('t'),right:percentage('r'),bottom:percentage('b')};
            if(!validImageCrop(candidate))throw new Error('Nieobsługiwane lub niepoprawne kadrowanie obrazu PPTX.');
            if(Object.values(candidate).some(Boolean))crop=candidate;
          }
          const ln=kid(spPr,'ln'),line=kid(ln,'noFill')?undefined:colorOf(ln);
          const pictureDash=kid(ln,'prstDash')?.getAttribute('val');
          const dash=pictureDash==='dot'||pictureDash==='sysDot'?'dot':pictureDash==='dash'||pictureDash==='sysDash'||pictureDash==='lgDash'?'dash':undefined;
          const width=ln?.hasAttribute('w')?Number(ln.getAttribute('w'))/EMU:1;
          const shadow = shadowIn(spPr, kid(kid(node, 'style'), 'effectRef'), rotation);
          els.push(scaleNew({ id: newId(), type: 'image', ...(shadow ? { shadow } : {}), ...pos, ...phInfo, ...(av?{av}:{}), ...(rotation!==undefined?{rotation}:{}), ...objectLink(nv), img: id, ...(crop?{crop}:{}), ...(opacity!==undefined&&opacity<1?{opacity}:{}), alt, fh:xf.fh||undefined, fv:xf.fv||undefined,
            line, ...strokeProps(ln), ...(dash?{dash}:{}), lineW:line&&Number.isFinite(width)&&width>=0?width:undefined }));
          continue;
        }
        if (name === 'graphicFrame') { // tabela -> siatka prostokątów
          const tbl = node.getElementsByTagNameNS(A, 'tbl')[0];
          if (!tbl) {
            const chart = node.getElementsByTagNameNS(C, 'chart')[0];
            const crid = chart?.getAttributeNS(R, 'id');
            const relation=crid?rels.get(crid):undefined;
            const ct=relation&&!relation.external&&relation.type===R+'/chart'?relation.target:null;
            const cx = ct ? await read(ct) : null;
            if (chart && !cx) throw new Error('Uszkodzony wykres PPTX: brak osadzonego pliku wykresu.');
            let ch: ReturnType<typeof parseChartXml> = null;
            try { ch = cx ? parseChartXml(parse(cx)) : null; } catch (e) { if (!(e instanceof Error) || !e.message.startsWith('Nieobsługiwan')) throw e; }
            // Wykres z pliku zachowuje pełny wygląd, dopóki nie zmienią się jego dane.
            const chLook = ch && cx ? readChartPaint(parse(cx), ch.type, (fill) => resolveColor(fill, mapping), (i) => scheme.get('accent' + (i % 6 + 1))) : undefined;
            if (ch) { els.push({ id: newId(), type: 'chart', ...pos, ...phInfo, ...objectLink(nv), ch, ...(chLook ? { chLook } : {}), alt, raw: await keepObj(node, rels, 'Wykres'), rawKey: JSON.stringify(ch) }); continue; }
            els.push(await keptEl(node, rels, chart ? 'Wykres' : /diagram$/.test(node.getElementsByTagNameNS(A, 'graphicData')[0]?.getAttribute('uri') ?? '') ? 'Schemat SmartArt' : 'Obiekt z PowerPointa', pos, node.getElementsByTagNameNS(P, 'pic')[0])); continue;
          }
          const tableExtent = (el: Element, attr: string, scale: number) => {
            const raw = el.getAttribute(attr) ?? '';
            const n = Number(raw);
            const size = n / EMU * scale;
            return /^\d+$/.test(raw) && Number.isSafeInteger(n) && Number.isFinite(size) && size > 0 ? size : 0;
          };
          const tableKid = (el: Element, name: string) => kids(el,name).find(e=>e.namespaceURI===A) ?? null;
          const cols = kids(tableKid(tbl,'tblGrid') ?? tbl, 'gridCol').filter(e=>e.namespaceURI===A).map((c) => tableExtent(c, 'w', tf.sx));
          const rowsT = kids(tbl, 'tr').filter(e=>e.namespaceURI===A);
          const maxColumns = Math.min(4096, Math.floor(1000000 / Math.max(1, rowsT.length)));
          if (rowsT.length > 4096 || cols.length > maxColumns) throw new Error('Zbyt duża tabela na slajdzie.');
          const styleId = (kid(tableKid(tbl, 'tblPr'), 'tableStyleId') ?? kid(tableKid(tbl, 'tblPr'), 'tableStyle'))?.textContent?.trim() ?? '', styleEl = styleId ? await tableStyleOf(styleId) : undefined;
          const paint: TablePaint = { color: (h) => resolveColor(h, mapping), line: (ref) => ({ width: lineWidth(null, ref), color: lineColor(null, ref) }) };
          const styleAt = styleEl ? tableStyler(styleEl, tableKid(tbl, 'tblPr'), rowsT.length, Math.max(cols.length, 1), paint) : undefined;
          let borderWidth: number | undefined, hiddenBorder = false;
          let styledHeader = true, contrastingBody = false;
          const cells: string[][] = [], rawStyles:Record<string,TableCellStyle>={}, sharedStyles=new Map<string,TableCellStyle>();
          const heights: number[] = [];
          let hgt = 0, firstFill: string | undefined, fs0 = 0, lineC: string | undefined;
          rowsT.forEach((tr, ri) => {
            heights.push(tableExtent(tr, 'h', tf.sy));
            hgt += heights[ri];
            const row: string[] = [];
            const rowCells = kids(tr, 'tc').filter(e=>e.namespaceURI===A);
            if (rowCells.length > maxColumns) throw new Error('Zbyt duża tabela na slajdzie.');
            for (const [ci,tc] of rowCells.entries()) {
              const paras = parasOf(tableKid(tc, 'txBody'), 18, false, false);
              row.push(paras.map((p) => p.runs.map((r) => r.t).join('')).join('\n'));
              const r0 = paras[0]?.runs[0]; if (r0?.size && !fs0) fs0 = r0.size;
              const tcPr = kid(tc, 'tcPr');
              const themeCell = styleAt?.(ri, ci), noFill = !!tableKid(tcPr ?? tc, 'noFill');
              const fill = noFill ? undefined : colorOf(tcPr) ?? gradient(kid(tcPr, 'gradFill'))?.base ?? (themeCell?.fill !== 'transparent' ? themeCell?.fill : undefined);
              const body=tableKid(tc,'txBody'),firstP=body&&tableKid(body,'p');
              const firstR=firstP&&(tableKid(firstP,'r')??tableKid(firstP,'fld')??tableKid(firstP,'br'));
              const rawBold=(firstR&&tableKid(firstR,'rPr'))?.getAttribute('b')??(firstP&&tableKid(tableKid(firstP,'pPr')??firstP,'defRPr'))?.getAttribute('b');
              const anchor=tcPr?.getAttribute('anchor');
              const gridSpan=Number(tc.getAttribute('gridSpan')??1),rowSpan=Number(tc.getAttribute('rowSpan')??1);
              const rawStyle:TableCellStyle={...(gridSpan>1||rowSpan>1?{span:[rowSpan||1,gridSpan||1] as [number,number]}:{}),...(themeCell?.borders?{borders:{...themeCell.borders}}:{}),fill:noFill?'transparent':fill??themeCell?.fill,color:r0?.color??themeCell?.color,size:r0?.size,font:r0?.font,
                b:r0?.b===true?true:rawBold==='0'||rawBold==='false'?false:themeCell?.b,i:r0?.i??themeCell?.i,u:r0?.u,strike:r0?.strike,align:paras[0]?.align,
                anchor:anchor==='t'?'top':anchor==='b'?'bottom':anchor==='ctr'?'middle':'top'};
              for(const [side,lineTag,margin] of [['left','lnL','marL'],['top','lnT','marT'],['right','lnR','marR'],['bottom','lnB','marB']] as const){
                const line=tableKid(tcPr??tc,lineTag),raw=line?.getAttribute('w'),width=raw&&/^\d+$/.test(raw)?Number(raw)/EMU:undefined;
                if(line&&tableKid(line,'noFill'))(rawStyle.borders??={})[side]={width:0};
                else if(line&&(width!==undefined&&Number.isFinite(width)&&width>=0&&width<=1584||colorOf(line)))(rawStyle.borders??={})[side]={width:width!==undefined&&width>=0&&width<=1584?width:1,color:colorOf(line)};
                const pad=tcPr?.getAttribute(margin),n=pad!==null&&pad!==undefined&&/^\d+$/.test(pad)?Number(pad)/EMU:undefined;
                if(n!==undefined&&Number.isFinite(n)&&n>=0&&n<=2147483647/EMU)(rawStyle.padding??={})[side]=n;
              }
              const styleKey=JSON.stringify(rawStyle);let shared=sharedStyles.get(styleKey);
              if(!shared){if(sharedStyles.size>=100000)throw new Error('Zbyt wiele różnych formatów komórek tabeli PPTX.');shared=rawStyle;sharedStyles.set(styleKey,shared);}
              rawStyles[`${ri}:${ci}`]=shared;
              // Impress may omit firstRow but explicitly format every header cell.
              if (ri === 0) {
                firstFill ??= fill;
                const ink=r0?.color?.toLowerCase();
                // Impress can use black text on a light header fill and omit
                // the firstRow flag. Preserve those headers as well as legacy white ones.
                if (!fill || fill !== firstFill || !r0?.b || (ink !== '#ffffff' && ink !== tableHeaderText(fill))) styledHeader = false;
              } else if (fill && fill !== firstFill) contrastingBody = true;
              for (const side of ['lnL','lnT','lnR','lnB']) {
                const ln = kid(tcPr,side);
                if (!ln) continue;
                if (kid(ln,'noFill') || ln.getAttribute('w') === '0') { hiddenBorder = true; continue; }
                lineC ??= colorOf(ln);
                const width = Number(ln.getAttribute('w')) / EMU;
                if (Number.isFinite(width) && width > 0) borderWidth ??= width;
              }
            }
            while (row.length < cols.length) row.push('');
            cells.push(row);
          });
          if (hiddenBorder && !lineC && borderWidth === undefined) borderWidth = 0;
          if (!cells.length) throw new Error('Uszkodzona tabela PPTX: brak wierszy.');
          const flag = kid(tbl,'tblPr')?.getAttribute('firstRow');
          const hdr = flag == null ? styledHeader && contrastingBody : /^(1|true)$/.test(flag);
          const count = cells.reduce((n,row)=>Math.max(n,row.length),cols.length);
          if (!count) throw new Error('Uszkodzona tabela PPTX: brak kolumn.');
          for (const row of cells) while (row.length < count) row.push('');
          while (cols.length < count) cols.push(0);
          const complete = (values:number[], extent:number) => {
            const known = values.filter(v=>v>0);
            const sum = known.reduce((a,b)=>a+b,0);
            const missing = values.length-known.length;
            const size = missing && extent>sum ? (extent-sum)/missing : known.length ? sum/known.length : 1;
            return values.map(v=>(v>0?v:size)/(sum+missing*size));
          };
          const rowH = complete(heights,pos.h);
          if (!heights.every(h=>h>0)) hgt = pos.h;
          const table:El={ id: newId(), type: 'table', ...pos, ...phInfo, ...objectLink(nv), h: hgt || pos.h, cells, alt, rowH, colW: complete(cols,pos.w), fs: fs0 || 18, hdr, fill: firstFill ?? '#2b6cb0', line: lineC ?? '#999999', lineW: borderWidth ?? 1 };
          for(const [key,value] of Object.entries(rawStyles)){
            const ri=Number(key.split(':')[0]);const style=compactTableCellStyle(table,ri,value);
            if(style)(table.cellStyles??={})[key]=style;
          }
          els.push(scaleNew(table));
          continue;
        }
        // sp
        const style = kid(node,'style');
        const refColor = (tag: string) => {
          const ref = kid(style,tag);
          return Number(ref?.getAttribute('idx')) > 0 ? resolveColor(ref, mapping) : undefined;
        };
        const fillRef = themed(kid(style, 'fillRef'), 'fillStyleLst'), plainFill = colorOf(spPr);
        const grad = plainFill || kid(spPr, 'noFill') || kid(spPr, 'pattFill') || kid(spPr, 'blipFill') ? undefined : gradient(kid(spPr, 'gradFill'), undefined, gradient(fillRef?.entry, '#000000')?.angle) ?? gradient(fillRef?.entry, fillRef?.color);
        const fillEl = kid(spPr, 'noFill') ? undefined : plainFill ?? grad?.base ?? (fillRef?.entry?.localName === 'solidFill' ? resolveColor(fillRef.entry, mapping, fillRef.color) : undefined) ?? refColor('fillRef');
        const shadow = shadowIn(spPr, kid(style, 'effectRef'), rotation);
        const geom = kid(spPr, 'prstGeom')?.getAttribute('prst');
        const isTxBox = /^(1|true)$/.test(kid(nv, 'cNvSpPr')?.getAttribute('txBox') ?? '');
        const type: ElType = geom==='parallelogram'?'parallelogram':geom==='rtTriangle'?'rightTriangle':geom==='hexagon'?'hexagon':geom==='pentagon'?'pentagon':geom==='trapezoid'?'trapezoid':geom==='star5'?'star5':geom==='octagon'?'octagon':geom==='chevron'?'chevron':geom === 'triangle' ? 'triangle' : geom === 'diamond' ? 'diamond' : (geom === 'rightArrow'||geom==='leftArrow') ? 'rightArrow' : (geom==='downArrow'||geom==='upArrow')?'downArrow': geom === 'ellipse' ? 'ellipse' : geom === 'roundRect' ? 'roundRect' : isTxBox || ph || (!geom && !kid(spPr,'custGeom')) ? 'text' : 'rect';
        const cust = kid(spPr, 'custGeom'), av = kid(kid(spPr, 'prstGeom'), 'avLst'), geomExtra: Geom = {};
        if (type === 'rect' && cust) { geomExtra.cust = new XMLSerializer().serializeToString(cust); const path = customPath(cust); if (path) geomExtra.path = path; }
        else if (type === 'rect' && geom && geom !== 'rect') { geomExtra.prst = geom; if (av?.children.length) geomExtra.av = new XMLSerializer().serializeToString(av); }
        else if (type !== 'rect' && type !== 'text' && av?.children.length) geomExtra.av = new XMLSerializer().serializeToString(av);
        const body = kid(node, 'txBody');
        const kind: 'title' | 'body' | 'other' = phType === 'title' || phType === 'ctrTitle' ? 'title' : phType === 'body' || (ph && !phType && phIdx !== null && phIdx !== '0') ? 'body' : 'other';
        const defSize = ph ? styleSize(kind) : styleSize('other') ?? 18;
        const bodyPr = kid(body, 'bodyPr');
        const anc = bodyPr?.getAttribute('anchor')??(ph?phAnchor(phType,phIdx):null);
        let insets:TextInsets|undefined,noWrap=false,verticalText=false;
        {
          const inherited:Element[]=[];
          if(ph)for(const doc of [layoutDoc,masterDoc]){
            if(!doc)continue;
            for(const sp of Array.from(doc.getElementsByTagNameNS(P,'sp'))){
              const p=sp.getElementsByTagNameNS(P,'ph')[0];
              if(p&&inheritsFrom(doc,p,phType,phIdx)){const props=kid(kid(sp,'txBody'),'bodyPr');if(props)inherited.push(props);break;}
            }
          }
          verticalText=(bodyPr?.getAttribute('vert')??inherited.find(props=>props.hasAttribute('vert'))?.getAttribute('vert'))==='vert';
          noWrap=(bodyPr?.getAttribute('wrap')??inherited.find(props=>props.hasAttribute('wrap'))?.getAttribute('wrap'))==='none';
          const partial:Partial<TextInsets>={};
          for(const [side,key] of [['left','lIns'],['top','tIns'],['right','rIns'],['bottom','bIns']] as const){
            const raw=bodyPr?.getAttribute(key)??inherited.find(props=>props.hasAttribute(key))?.getAttribute(key)??null;if(raw===null)continue;
            const value=Number(raw);
            if(/^-\d+$/.test(raw)){partial[side]=0;approximate();continue;} // ujemny margines: tekst zostaje edytowalny
            if(!/^\d+$/.test(raw)||!Number.isSafeInteger(value)||value>2147483647){approximate();continue;}
            partial[side]=value/EMU;
          }
          insets=customTextInsets(partial);
        }
        const shrink = kid(bodyPr, 'normAutofit'), percent = (k: string) => { const raw = shrink?.getAttribute(k) ?? ''; return /^\d+$/.test(raw) ? Number(raw) / 100000 : /^\d+(?:\.\d+)?%$/.test(raw) ? parseFloat(raw) / 100 : undefined; };
        const scaleText = percent('fontScale'), less = percent('lnSpcReduction') ?? 0, fit = (scaleText && scaleText >= 0.01 && scaleText < 1) || less > 0 && less < 1 ? { scale: scaleText && scaleText >= 0.01 ? scaleText : 1, less } : undefined;
        const paras = parasOf(body, defSize, kind === 'body' && phType !== 'subTitle', false, ph ? phAlgn(phType, phIdx, kind) : null, fontRefColor(node),rels,fontRefName(node),ph?inherited(phType,phIdx,kind):undefined,fit);
        const lnEl = kid(spPr, 'ln');
        const outlineDash=kid(lnEl,'prstDash')?.getAttribute('val');
        const dash=outlineDash==='dot'||outlineDash==='sysDot'?'dot':outlineDash==='dash'||outlineDash==='sysDash'||outlineDash==='lgDash'?'dash':undefined;
        const line = kid(lnEl, 'noFill') ? undefined : lineColor(lnEl, kid(style, 'lnRef'));
        const hasText = paras.some((p) => p.runs.some((r) => r.t.trim()));
        if (type === 'text' && !hasText && !fillEl && !line && !alt && !objectLink(nv).href && (ph || !isTxBox)) continue;
        els.push(scaleNew({
          id: newId(), type, ...pos, ...phInfo, ...(rotation!==undefined?{rotation}:{}), ...(verticalText?{verticalText:true}:{}), ...objectLink(nv), paras, ...(insets?{insets}:{}), ...(noWrap?{noWrap}:{}), alt, ...(type==='rect'&&(geomExtra.prst||geomExtra.cust)?{geom:geomExtra,...(xf.fh?{fh:true}:{}),...(xf.fv?{fv:true}:{})}:{}), ...(isPolygon(type)?{fh:(xf.fh!==(geom==='leftArrow'))||undefined,fv:(xf.fv!==(geom==='upArrow'))||undefined}:{}), fill: fillEl, ...(fillEl?{fillOpacity:colorOpacity(spPr)}:{}), line, ...strokeProps(lnEl), ...(dash?{dash}:{}), lineW: lineWidth(lnEl, kid(style, 'lnRef')), ...(grad && fillEl === grad.base ? { grad } : {}), ...(shadow ? { shadow } : {}), ...(kid(bodyPr, 'spAutoFit') ? { fitH: pos.h } : {}), ...(type !== 'rect' && geomExtra.av ? { geom: geomExtra } : {}),
          anchor: anc === 'ctr' ? 'middle' : anc === 'b' ? 'bottom' : anc === 't' ? 'top' : kind === 'title' ? 'middle' : type === 'text' ? 'top' : 'middle',
        }));
      }
    };
    /** Jeden nietypowy obiekt nie może zablokować całej prezentacji: zostaje w pliku w oryginale, a na slajdzie widać jego miejsce. */
    const walk = async (tree: Element, tf: Tf, els: El[], rels: Map<string, { target: string; type: string; external?:boolean }>, master = false) => {
      for (const node of kids(tree)) {
        const before = els.length;
        try { await readNode(node, tf, els, rels, master); } catch (e) {
          if (!(e instanceof Error)) throw e;
          console.warn('PPTX:', e.message);
          for (const lost of els.slice(before)) for (const [id, el] of spOf) if (el === lost) spOf.delete(id);
          els.length = before;
          const nv = kids(node).find((c) => /^nv/.test(c.localName)), ph = kid(kid(nv ?? null, 'nvPr'), 'ph');
          const type = ph?.getAttribute('type') ?? null, idx = ph?.getAttribute('idx') ?? null;
          let box: Xf | null = null;
          try { box = xfOf(kid(kid(node, 'spPr') ?? kid(node, 'grpSpPr') ?? node, 'xfrm')) ?? (ph ? phXf(layoutDoc, type, idx) ?? phXf(masterDoc, type, null) : null); } catch { /* uszkodzone położenie */ }
          const pos = box ? { x: tf.ox + box.x * tf.sx, y: tf.oy + box.y * tf.sy, w: box.w * tf.sx, h: box.h * tf.sy } : { x: 0, y: 0, w: deck.w / 4, h: deck.h / 4 };
          const label = node.localName === 'pic' ? 'Obraz' : node.getElementsByTagNameNS(C, 'chart').length ? 'Wykres' : 'Obiekt z PowerPointa';
          els.push(await keptEl(node, rels, label, pos, node));
          approximate();
        }
      }
    };
    const tree = shapeTrees[0];
    // Powielone identyfikatory nie przeszkadzają w otwarciu; nie wiążemy z nimi tylko animacji, bo nie wiadomo, którego obiektu dotyczy.
    const ids=new Set<string>(),repeatedIds=new Set<string>();
    // Only native nonvisual properties in the actual native shape tree
    // participate in OOXML shape-ID uniqueness. A foreign wrapper may
    // contain native-looking nodes; it is ignored by walk() as well.
    const registerNativeId=(nv:Element)=>{
      for(const pr of kids(nv,'cNvPr').filter(e=>e.namespaceURI===P)){
        const id=pr.getAttribute('id');
        if(!id)continue;
        if(ids.has(id))repeatedIds.add(id);
        ids.add(id);
      }
    };
    const registerShapeIds=(container:Element)=>{
      for(const node of kids(container)){
        if(node.namespaceURI!==P)continue;
        if(node.localName==='nvGrpSpPr'&&container===tree){registerNativeId(node);continue;}
        const nvTag:Record<string,string>={sp:'nvSpPr',pic:'nvPicPr',cxnSp:'nvCxnSpPr',graphicFrame:'nvGraphicFramePr',grpSp:'nvGrpSpPr'};
        const nv=nvTag[node.localName];
        if(!nv)continue;
        for(const entry of kids(node,nv).filter(e=>e.namespaceURI===P))registerNativeId(entry);
        if(node.localName==='grpSp')registerShapeIds(node);
      }
    };
    if(tree)registerShapeIds(tree);
    const timingEl = kid(slideRoot, 'timing');
    const spRefs = new Set(timingEl ? Array.from(timingEl.getElementsByTagName('*')).flatMap((e) => e.getAttribute('spid') ?? []) : []);
    const push0 = slide.els.push.bind(slide.els);
    if ([...repeatedIds].some((id) => spRefs.has(id))) approximate();
    slide.els.push = (...x: El[]) => { for (const e of x) if (curSpid && !repeatedIds.has(curSpid) && !spOf.has(curSpid)) { spOf.set(curSpid, e); if (nativeEls && spRefs.has(curSpid)) e.sp = curSpid; } return push0(...x); };
    if (tree) await walk(tree, { ox: 0, oy: 0, sx: 1, sy: 1 }, slide.els, srels);
    slide.els.push = push0;
    for (const { line, which, id, site } of ties) if (slide.els.includes(line) && !repeatedIds.has(id)) { const target = spOf.get(id); if (target && slide.els.includes(target)) attachWhereItEnds(line, which, target, site); }
    const animationOrder:El[]=[];
    for (const ctn of Array.from(sdoc.getElementsByTagNameNS(P, 'cTn'))) {
      const cls = ctn.getAttribute('presetClass'); if (!cls) continue;
      const spid = ctn.getElementsByTagNameNS(P, 'spTgt')[0]?.getAttribute('spid');
      const el = spid ? spOf.get(spid) : undefined; if (!el) continue;
      if (cls === 'mediacall' && el.av && /^playFrom/.test(ctn.getElementsByTagNameNS(P, 'cmd')[0]?.getAttribute('cmd') ?? '')) { if (ctn.getAttribute('nodeType') !== 'clickEffect') el.av.auto = true; continue; }
      if (el.anim) continue;
      const found = animFromPreset(cls, Number(ctn.getAttribute('presetID') ?? 0), Number(ctn.getAttribute('presetSubtype') ?? 0)); if (!found) continue;
      el.anim = found.anim;
      const node = ctn.getAttribute('nodeType');
      if (node === 'withEffect') el.animStart = 'with'; else if (node === 'afterEffect') el.animStart = 'after';
      const wait = kid(kid(ctn, 'stCondLst'), 'cond')?.getAttribute('delay'); if (wait && /^\d+$/.test(wait) && Number(wait) > 0) el.animDelay = Math.min(60000, Number(wait));
      if (el.anim !== 'appear' && el.anim !== 'xAppear') {
        const inner = Array.from(ctn.getElementsByTagNameNS(P, 'cTn')).map((c) => (Number(kid(kid(c, 'stCondLst'), 'cond')?.getAttribute('delay')) || 0) + (/^\d+$/.test(c.getAttribute('dur') ?? '') ? Number(c.getAttribute('dur')) * (c.getAttribute('autoRev') === '1' ? 2 : 1) : 0));
        const effect = ctn.getElementsByTagNameNS(P, 'animEffect')[0]?.getElementsByTagNameNS(P, 'cTn')[0]?.getAttribute('dur');
        const duration = effect && /^\d+$/.test(effect) ? Number(effect) : Math.max(0, ...inner);
        if (validAnimationDuration(duration) && duration !== 500) el.animDuration = duration;
        const dir = /^wipe\((left|right|up|down)\)$/.exec(ctn.getElementsByTagNameNS(P, 'animEffect')[0]?.getAttribute('filter') ?? '')?.[1];
        const mapped = dir === 'up' ? 'top' : dir === 'down' ? 'bottom' : dir ?? found.dir;
        if ((el.anim === 'wipe' || el.anim === 'xWipe' || found.dir) && validAnimationDirection(mapped) && mapped !== 'left') el.animDirection = mapped;
      }
      animationOrder.push(el);
    }
    for (const node of Array.from(sdoc.getElementsByTagNameNS(P, 'cMediaNode'))) {
      const el = spOf.get(node.getElementsByTagNameNS(P, 'spTgt')[0]?.getAttribute('spid') ?? ''); if (!el?.av) continue;
      if (kid(node, 'cTn')?.getAttribute('repeatCount') === 'indefinite') el.av.loop = true;
      if (/^(1|true)$/.test(node.getAttribute('mute') ?? '')) el.av.mute = true;
    }
    recordAnimationOrder(slide.els,animationOrder);
    if (timingEl && nativeEls && timingEl.getElementsByTagNameNS(P, 'cTn').length > 1 && !Array.from(timingEl.getElementsByTagName('*')).some((e) => Array.from(e.attributes).some((a) => a.namespaceURI === R)))
      slide.timing = { xml: new XMLSerializer().serializeToString(timingEl), key: '', groups: groupOf };
    // Layouts may themselves contain decorations (e.g. a logo). The
    // slide editor has no editable layout layer; preserve those shapes as
    // local content beneath regular slide objects, above master decorations.
    if (layoutDoc && !/^(0|false)$/.test(sdoc.documentElement.getAttribute('showMasterSp') ?? '')) {
      const layoutTree = layoutDoc.getElementsByTagNameNS(P,'spTree')[0];
      if (layoutTree) {
        const under:El[] = [];
        await walk(layoutTree, {ox:0,oy:0,sx:1,sy:1}, under, lrels, true);
        for (const e of under) e.lay = elKey(e);
        slide.els = [...under, ...slide.els];
      }
    }
    if (firstMaster) {
      const master: Slide = { els: [] };
      if (masterBg && !white(masterBg)) master.bg = masterBg;
      const mtree = masterDoc!.getElementsByTagNameNS(P, 'spTree')[0];
      if (mtree) await walk(mtree, { ox: 0, oy: 0, sx: 1, sy: 1 }, master.els, await relsOf(masterPath!), true);
      if (master.els.length || master.bg) deck.master = master;
    } else if(differentMaster) {
      // Preserve the decorations of other masters as editable slide objects
      // beneath the local content; never show the first master's objects here.
      if(!slide.hideMaster) {
        const under:El[]=[];
        const mtree=masterDoc!.getElementsByTagNameNS(P,'spTree')[0];
        if(mtree)await walk(mtree,{ox:0,oy:0,sx:1,sy:1},under,await relsOf(masterPath!),true);
        for(const e of under)e.lay=elKey(e);
        slide.els=[...under,...slide.els];
      }
      slide.hideMaster=true;
    }
    if (slide.timing) slide.timing.key = timingKey(slide.els);
    if (slide.src) slide.src = { ...slide.src, hide: slide.hideMaster, bg: slide.bg, laid: slide.els.filter((e) => e.lay).length };
    if (layoutPath) slide.layout = layoutPath;
    deck.slides.push(slide);
  };
  for (const sid of sldIds) await readSlide(sid);
  // Wszystkie wzorce i układy z pliku, także te, których żaden slajd nie używa.
  const masterList = Array.from(pres.getElementsByTagNameNS(P, 'sldMasterId')).flatMap((m) => { const t = presRels.get(m.getAttributeNS(R, 'id') ?? ''); return t ? [{ path: t.target, id: m.getAttribute('id') ?? '' }] : []; });
  const first = masterList.findIndex((m) => m.path === deckMasterPath);
  if (first > 0) masterList.unshift(...masterList.splice(first, 1));
  masterList.forEach((m, i) => { if (!/^\d+$/.test(m.id)) m.id = String(2147483000 + i); });
  let tpl; try { tpl = await readTemplate(zip, masterList); } catch { /* bez wzorców slajdy i tak są kompletne */ }
  if (tpl) {
    deck.tpl = tpl; tpl.masterKey = masterKey(deck);
    const real = deck.slides.length, label = (k: string) => (/title/i.test(k) && k !== 'subTitle' ? tl('Tytuł slajdu') : k === 'subTitle' ? tl('Podtytuł') : tl('Pierwszy punkt'));
    nativeEls = false;
    for (const [i, l] of tpl.layouts.slice(0, 80).entries()) {
      try {
        const path = `ppt/slides/uklad-probny${i}.xml`, sid = pres.createElementNS(P, 'p:sldId');
        zip.file(path, probeXml(tpl, l, label));
        zip.file(`ppt/slides/_rels/uklad-probny${i}.xml.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/slideLayout" Target="/${l.path}"/></Relationships>`);
        presRels.set('rIdProba' + i, { target: path, type: R + '/slide' }); sid.setAttributeNS(R, 'r:id', 'rIdProba' + i);
        await readSlide(sid);
        if (deck.slides.length > real) { l.slide = deck.slides[real]; delete l.slide.layout; for (const e of l.slide.els) delete e.sp; }
      } catch { /* układ zostaje w pliku, tylko bez podglądu */ }
      deck.slides.length = real;
    }
  }
  if (!deck.slides.length) deck.slides.push({ els: [] });
  if (approximated.size) approximatedSlides.set(deck, [...approximated]);
  return deck;
}




