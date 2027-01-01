import { evaluateOdfPath, ODF_NATIVE, fromOdf, fromSvgPath, odfPreset, shapePath, toOdf } from './shapes';
import { attachWhereItEnds, connectorFromPath, type LineEnd } from './links';
import { connectorOf, reverseConnector, connectorPath, cornerShare, gradientOf, makeGradient, ratiosToAdjust, shapeRatios, plainBullet, shadowOf, type Gradient, type Shadow } from './paint';
import { CHART_MIME, odfChartXml, readOdfObject } from './odp-chart';
import { parseOfficeXml } from '../io/office-xml';
// Import i eksport ODP (OpenDocument Presentation, ISO/IEC 26300).
import PakerZip from '../io/paker-zip.mjs';
import { animationSteps, animDef, animMs, isInstant, odpAnim, odpEffect } from './anim';
import { avType, avUri, MAX_AV, NO_POSTER, safeAvUrl } from './av';
import { slideBackdrop, validMarkSize, tableSpans, validImageCrop, tableShares, tableCellStyle, compactTableCellStyle, tableCellEdge, TABLE_SIDES, TableCellStyle, TableCellEdge, TableSide, isLine, isPolygon, animationElements, recordAnimationOrder, safeSlideHref, TextInsets, customTextInsets, validTextInsets, validLineSpacing, validFixedLineSpacing, validTracking, safeTextLanguage, validBulletLevel, safeBulletChar, validIndent, validNumberFormat, validNumberStart, paragraphNumbers, numberingLabel, NumberFormat, validParagraphSpace, validImageOpacity, validLineCap, validLineJoin, safeObjectName, validRotation, normalizeRotation, canRotate, validArrowStyle, ArrowStyle, validScriptBaseline, safeFontFamily, validTransitionSpeed, validTransitionDirection, validSplitOrientation, validSplitDirection, validPatternOrientation, validWheelSpokes, validCoverDirection, isPatternTransition, COVER_ODP, WHEEL_ODP, validAdvanceAfter, validAnimationDuration, validAnimationDirection, TransitionSpeed, TransitionDirection, LineCap, LineJoin, Deck, El, ElType, NUM_FIELD, Para, Run, Section, Slide, newId } from './model';
import { bytesToDataUri, colorToHex, dataUriToBytes, escapeXml as esc, extFromMime, mimeFromName, imagePoints, imageSize } from '../io/util';

const NS = {
  office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
  text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
  draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
  fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
  xlink: 'http://www.w3.org/1999/xlink',
  presentation: 'urn:oasis:names:tc:opendocument:xmlns:presentation:1.0',
  table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
};
const NS_OBP = 'urn:paker:office';
const LOEXT = 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0';
const DECL = [
  `xmlns:loext="${LOEXT}"`,
  `xmlns:obp="${NS_OBP}"`,
  `xmlns:office="${NS.office}"`, `xmlns:style="${NS.style}"`, `xmlns:text="${NS.text}"`, `xmlns:draw="${NS.draw}"`, `xmlns:fo="${NS.fo}"`, `xmlns:table="${NS.table}"`,
  'xmlns:anim="urn:oasis:names:tc:opendocument:xmlns:animation:1.0"', 'xmlns:smil="urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0"', `xmlns:svg="${NS.svg}"`, `xmlns:xlink="${NS.xlink}"`, `xmlns:presentation="${NS.presentation}"`, 'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"',
].join(' ');

const pageDimension=(pt:number)=>Number.isInteger(pt)?cm(pt):`${pt}pt`;
const cm = (pt: number) => `${((pt * 2.54) / 72).toFixed(3)}cm`;

// ======================= eksport =======================
export async function exportOdp(deck: Deck): Promise<Uint8Array> {
  if (![deck.w,deck.h].every(v => Number.isFinite(v) && Number.isSafeInteger(Math.round(v)) && Math.round(v)>0)) throw new RangeError('Niepoprawne wymiary slajdu ODP.');
  const targets = new Map<El,string>();
  function animId(el: El) {
    if (!targets.has(el)) targets.set(el, 'anim' + (targets.size + 1));
    return targets.get(el)!;
  }
  const scale = Math.min(14.8 / deck.w, 8.3 / deck.h);
  const thumbW = deck.w * scale, thumbH = deck.h * scale;
  const pics: { name: string; bytes: Uint8Array; mime: string }[] = [];
  const picOf = new Map<string, string>();
  const hexc = (c?: string) => (c ? `#${colorToHex(c) ?? '000000'}`.toLowerCase() : undefined);

  const opacityAttr=(value:number|undefined,attribute:string)=>{
    if(value===undefined)return '';
    if(!validImageOpacity(value))throw new Error('Niepoprawna przezroczystość koloru ODP.');
    return value<1?` ${attribute}="${value*100}%"`:'';
  };
  const markerName=(style:ArrowStyle|undefined)=>validArrowStyle(style)&&style!=='triangle'?'OBP'+style:'Arrow';
  const strokeAttrs=(el:El)=>opacityAttr(el.lineOpacity,'svg:stroke-opacity')+(validLineCap(el.lineCap)?` svg:stroke-linecap="${el.lineCap==='flat'?'butt':el.lineCap}"`:'')+(validLineJoin(el.lineJoin)?` draw:stroke-linejoin="${el.lineJoin}"`:'');
  const gradients = new Map<string, string>();
  const fillAttrs = (el: El): string => {
    if (!el.fill) return ' draw:fill="none"';
    const g = gradientOf(el), plain = ` draw:fill-color="${hexc(el.fill)}"`;
    if (!g) return ` draw:fill="solid"${plain}${opacityAttr(el.fillOpacity,'draw:opacity')}`;
    // W ODF gradient promienisty biegnie od brzegu do środka, a liniowy przy kącie 0 z góry na dół.
    const stops = g.kind === 'radial' ? g.stops.map((s) => ({ ...s, at: 1 - s.at })).reverse() : g.stops, key = JSON.stringify([g.kind, g.angle, stops.map((s) => [s.at, s.color])]);
    let name = gradients.get(key); if (!name) { name = 'OBPGradient' + (gradients.size + 1); gradients.set(key, name); }
    const opacity = g.stops.reduce((sum, s) => sum + (s.opacity ?? 1), 0) / g.stops.length * (el.fillOpacity ?? 1);
    return ` draw:fill="gradient" draw:fill-gradient-name="${name}"${plain}${opacityAttr(Math.round(opacity * 1000) / 1000, 'draw:opacity')}`;
  };
  const gradientDefs = () => Array.from(gradients, ([key, name]) => {
    const [kind, angle, stops] = JSON.parse(key) as [string, number, [number, string][]];
    return `<draw:gradient draw:name="${name}" draw:style="${kind === 'radial' ? 'ellipsoid' : 'linear'}"${kind === 'radial' ? ' draw:cx="50%" draw:cy="50%"' : ''} draw:start-color="${stops[0][1]}" draw:end-color="${stops[stops.length - 1][1]}" draw:start-intensity="100%" draw:end-intensity="100%" draw:angle="${Math.round((((90 - angle) % 360 + 360) % 360) * 10) / 10}deg" draw:border="0%">${stops.map(([at, c]) => `<loext:gradient-stop svg:offset="${Math.round(at * 1e5) / 1e5}" loext:color-type="rgb" loext:color-value="${c}"/>`).join('')}</draw:gradient>`;
  }).join('');
  const shadowAttrs = (el: El): string => { const s = shadowOf(el); return s ? ` draw:shadow="visible" draw:shadow-offset-x="${cm(s.dx)}" draw:shadow-offset-y="${cm(s.dy)}" draw:shadow-color="${hexc(s.color)}" draw:shadow-opacity="${Math.round(s.opacity * 100)}%" loext:shadow-blur="${cm(s.blur)}"` : ''; };
  const fitted = (el: El) => el.fitH !== undefined && Math.abs(el.fitH - el.h) < 0.01;
  const objects: { name: string; files: { name: string; data: string | Uint8Array; base64?: boolean }[] }[] = [];
  const objectOf = new Map<El, string>();
  /** Osobny zestaw stylów: slajdy trafiają do content.xml, wzorzec do styles.xml. */
  const renderer = (prefix: string) => {
  const paraStyles = new Map<string, string>(), textStyles = new Map<string, string>(), gStyles = new Map<string, string>(), pageStyles = new Map<string, string>();
  const auto: string[] = [];
  // Styl listy na każde wcięcie, znak i wygląd znaku. Odległości jak w LibreOffice: miejsce przed znakiem i szerokość na znak.
  const lists=new Map<string,string>();
  const listStyle=(mark:string,format:NumberFormat|undefined,left:number,hang:number,run:Run|undefined,ink?:string,size?:number)=>{
    const color=ink??run?.color,key=JSON.stringify([mark,format??'',left,hang,color??'',size??1]);let name=lists.get(key);if(name)return name;
    name=prefix+'L'+(lists.size+1);lists.set(key,name);
    const level=`<style:list-level-properties text:space-before="${Math.max(0,left-hang)}pt" text:min-label-width="${hang}pt"/><style:text-properties${format?'':' fo:font-family="Arial"'}${color?` fo:color="${hexc(color)}"`:' style:use-window-font-color="true"'} fo:font-size="${Math.round((size??1)*100)}%"/></text:list-level-style-${format?'number':'bullet'}>`;
    const glyph=format?(format.startsWith('alphaLc')?'a':format.startsWith('alphaUc')?'A':format.startsWith('romanLc')?'i':format.startsWith('romanUc')?'I':'1'):'';
    auto.push(`<text:list-style style:name="${name}">${Array.from({length:10},(_,i)=>(format?`<text:list-level-style-number text:level="${i+1}" style:num-format="${glyph}" style:num-suffix="${format.endsWith('ParenR')?')':'.'}" text:start-value="1">`:`<text:list-level-style-bullet text:level="${i+1}" text:bullet-char="${esc(mark)}">`)+level).join('')}</text:list-style>`);
    return name;
  };
  const reg = (map: Map<string, string>, kind: string, k: string, xml: (n: string) => string): string => {
    let n = map.get(k);
    if (!n) { n = `${prefix}${kind}${map.size + 1}`; map.set(k, n); auto.push(xml(n)); }
    return n;
  };
  const spaces = (t: string) => esc(t.replace(/\r\n?/g, '\n'))
    .replace(/^ +| +$| {2,}/gm, run => `<text:s text:c="${run.length}"/>`)
    .replace(/\n/g, '<text:line-break/>').replace(/\t/g, '<text:tab/>');
  const paragraphs = (text: string) => text.split(/\r\n?|\n/).map(line => `<text:p>${spaces(line)}</text:p>`).join('');
  const parasXml = (paras?: Para[]): string => {const ps=paras??[],numbers=paragraphNumbers(ps);return ps.map((p,index) => {
    const al=p.align==='center'?'center':p.align==='justify'?'justify':p.align==='right'?(p.dir==='rtl'?'start':'end'):(p.dir==='rtl'?'end':'start');
    const direction=p.dir?` style:writing-mode="${p.dir==='rtl'?'rl-tb':'lr-tb'}"`:'';
    if(p.lineSpacing!==undefined&&!validLineSpacing(p.lineSpacing)||p.spaceBefore!==undefined&&!validParagraphSpace(p.spaceBefore)||p.spaceAfter!==undefined&&!validParagraphSpace(p.spaceAfter))throw new Error('Niepoprawne odstępy akapitu ODP.');
    if(p.lineSpacingPt!==undefined&&!validFixedLineSpacing(p.lineSpacingPt))throw new Error('Niepoprawna interlinia stała ODP.');
    for(const key of ['indentLeft','indentRight','firstLineIndent'] as const)if(p[key]!==undefined&&!validIndent(p[key]))throw new Error('Niepoprawne wcięcie akapitu ODP.');
    const bulletLevel=validBulletLevel(p.bulletLevel)?p.bulletLevel:0,rtl=p.dir==='rtl',side=rtl?p.indentRight:p.indentLeft;
    const markLeft=side??27*(bulletLevel+1),hang=Math.max(0,-(p.firstLineIndent??-27));
    const indentation=p.bullet?' fo:margin-left="0pt" fo:margin-right="'+((rtl?p.indentLeft:p.indentRight)??0)+'pt" fo:text-indent="0pt"':(p.indentLeft!==undefined?` fo:margin-left="${p.indentLeft}pt"`:'')+(p.indentRight!==undefined?` fo:margin-right="${p.indentRight}pt"`:'')+(p.firstLineIndent!==undefined?` fo:text-indent="${p.firstLineIndent}pt"`:'');
    const spacing=indentation+(p.lineSpacingPt!==undefined?` fo:line-height="${p.lineSpacingPt}pt"`:p.lineSpacing!==undefined?` fo:line-height="${p.lineSpacing*100}%"`:'')+(p.spaceBefore!==undefined?` fo:margin-top="${p.spaceBefore}pt"`:'')+(p.spaceAfter!==undefined?` fo:margin-bottom="${p.spaceAfter}pt"`:'');
    // Znak punktora bierze rozmiar z akapitu, nie z tekstu.
    const lead=p.runs.find(r=>r.t)??p.runs[0],mark=p.bullet&&lead?.size&&p.runs.every(r=>r.size)?`<style:text-properties fo:font-size="${lead.size}pt"/>`:'';
    const ps = reg(paraStyles, 'P', al+'|'+(p.dir??'')+'|'+spacing+mark, (n) => `<style:style style:name="${n}" style:family="paragraph"><style:paragraph-properties fo:text-align="${al}"${direction}${spacing}/>${mark}</style:style>`);
    const spans = p.runs.map((r) => {
      if(r.tracking!==undefined&&!validTracking(r.tracking))throw new Error('Niepoprawny odstęp znaków ODP.');
      const lang=safeTextLanguage(r.lang);
      const region=lang?.split('-').find((v,i)=>i>0&&/^[A-Z]{2}$/.test(v));
      const language=lang?`fo:language="${lang.split('-')[0]}"${region?` fo:country="${region}"`:''} style:rfc-language-tag="${lang}"`:'';
      const props = [language,r.tracking!==undefined?`fo:letter-spacing="${r.tracking}pt"`:'', r.size ? `fo:font-size="${r.size}pt"` : '', r.b ? 'fo:font-weight="bold"' : '', r.i ? 'fo:font-style="italic"' : '',
        r.u ? `style:text-underline-style="${r.underlineStyle==='wave'?'wave':'solid'}"${r.underlineStyle==='double'?' style:text-underline-type="double"':''} style:text-underline-width="auto" style:text-underline-color="${r.underlineColor&&/^#[0-9a-f]{6}$/i.test(r.underlineColor)?r.underlineColor:'font-color'}"` : '',
        r.strike ? `style:text-line-through-style="solid" style:text-line-through-type="${r.strikeStyle==='double'?'double':'single'}"` : '',
        r.caps==='all'?'fo:text-transform="uppercase"':r.caps==='small'?'fo:font-variant="small-caps"':'',r.highlight?`fo:background-color="${hexc(r.highlight)}"`:'',
        validScriptBaseline(r.baseline)?`style:text-position="${r.baseline}% 100%"`:r.script ? `style:text-position="${r.script} 58%"` : '',
        r.color ? `fo:color="${hexc(r.color)}"` : '', safeFontFamily(r.font) ? `fo:font-family="${esc(safeFontFamily(r.font)!)}"` : ''].filter(Boolean).join(' ');
      const value=r.t.split(NUM_FIELD).map(spaces).join('<text:page-number>1</text:page-number>');
      const href=safeSlideHref(r.href);
      const body=href?`<text:a xlink:type="simple" xlink:href="${esc(href)}">${value}</text:a>`:value;
      if (!props) return body;
      const tn = reg(textStyles, 'T', props, (n) => `<style:style style:name="${n}" style:family="text"><style:text-properties ${props}/></style:style>`);
      return `<text:span text:style-name="${tn}">${body}</text:span>`;
    }).join('');
    const para = `<text:p text:style-name="${ps}">${spans}</text:p>`;
    if(!p.bullet)return para;
    const level=bulletLevel;
    const numbered=validNumberFormat(p.numberFormat)&&numbers[index]!==undefined;
    const name=listStyle(numbered?'':safeBulletChar(p.bulletChar)??'•',numbered?p.numberFormat:undefined,markLeft,hang,lead,p.markColor,validMarkSize(p.markSize)?p.markSize:undefined);
    const start=`<text:list text:style-name="${name}"><text:list-item>`;
    const itemStart=numbered?`<text:list text:style-name="${name}"><text:list-item text:start-value="${numbers[index]}">`:start;
    return start.repeat(level)+itemStart+para+'</text:list-item></text:list>'.repeat(level+1);
  }).join('');};

  const elsXml = (els: El[]) => {
    let z = 0;
    const held = (line: El, end?: LineEnd) => { const target = end && els.find((x) => x.id === end.id); return target && target !== line && !isLine(target.type) ? target : undefined; };
    const anchors = new Set(els.flatMap((l) => (isLine(l.type) && l.ends ? [held(l, l.ends.from), held(l, l.ends.to)] : [])));
    /** Zaczepienie na środku boku rozumie też LibreOffice; inne miejsca zapisujemy tylko dla siebie. */
    const ties = (line: El) => {
      let own = '', native = '', plain = true;
      for (const [which, tag] of [['from', 'start'], ['to', 'end']] as const) {
        const end = line.ends?.[which], target = held(line, end); if (!target || !end) continue;
        const near = (a: number, b: number) => Math.abs(a - b) < 0.003, glue = near(end.x, 0.5) && near(end.y, 0) ? 0 : near(end.x, 1) && near(end.y, 0.5) ? 1 : near(end.x, 0.5) && near(end.y, 1) ? 2 : near(end.x, 0) && near(end.y, 0.5) ? 3 : -1;
        own += ` obp:${which}="${animId(target)}"`;
        if (glue < 0 || target.fh || target.fv) plain = false; else native += ` draw:${tag}-shape="${animId(target)}" draw:${tag}-glue-point="${glue}"`;
      }
      return { own, native: plain ? native : '' };
    };
    return els.map((el, i) => {
      const s = one(el);
      const nativeBody = (el.anim || anchors.has(el)) && s ? s.replace(/^<(draw:[a-z-]+)/, `<$1 xml:id="${animId(el)}" draw:id="${animId(el)}"`) : s;
      const href=safeSlideHref(el.href);
      const body=href&&nativeBody?`<draw:a xlink:type="simple" xlink:href="${esc(href)}" xlink:show="new">${nativeBody}</draw:a>`:nativeBody;
      if (!el.grp) return body;
      const start = els[i-1]?.grp !== el.grp, end = els[i+1]?.grp !== el.grp;
      if (start && end) return body;
      return (start ? '<draw:g>' : '') + body + (end ? '</draw:g>' : '');
    }).join('');
    function one(el: El): string {
      const description = el.alt ? `<svg:desc>${esc(el.alt)}</svg:desc>` : '';
      const nameAttr=safeObjectName(el.name)?` draw:name="${esc(safeObjectName(el.name)!)}"`:'';
      let position=`svg:x="${cm(el.x)}" svg:y="${cm(el.y)}"`;
      if(canRotate(el.type)&&validRotation(el.rotation)&&el.rotation){
        const angle=el.rotation*Math.PI/180,cos=Math.cos(angle),sin=Math.sin(angle),cx=el.w/2,cy=el.h/2;
        const tx=el.x+cx-cx*cos+cy*sin,ty=el.y+cy-cx*sin-cy*cos;
        // A 180° absolute rotation has the same affine matrix as the legacy
        // mirror-half-turn representation. Use an equivalent angle differing
        // by a full turn to retain explicit text/object rotation on re-import.
        const rad=Math.abs(angle-Math.PI)<1e-8?-3*Math.PI:-angle;
        position=`draw:transform="rotate(${rad}) translate(${cm(tx)} ${cm(ty)})"`;
      }
      const pos=`${position} svg:width="${cm(el.w)}" svg:height="${cm(el.h)}" draw:z-index="${z++}"${nameAttr}`;
      if (el.type === 'image' || el.type === 'chart') {
        const d = el.img && deck.media[el.img] ? dataUriToBytes(deck.media[el.img]) : null;
        const ext = d ? extFromMime(d.mime) : null;
        // ODP currently supports raster previews, not native editable charts.
        // Never silently replace a chart with an empty rectangle or omit it.
        // Wykres z danymi zapisujemy jako obiekt wykresu; obrazek jest tylko podglądem.
        let chartName = '';
        if (el.type === 'chart' && (el.ch?.series.length || el.odf)) {
          const kept = el.odf ? deck.odf?.[el.odf] : undefined;
          chartName = objectOf.get(el) ?? `Object ${objects.length + 1}`;
          if (!objectOf.has(el)) { objectOf.set(el, chartName); objects.push({ name: chartName, files: kept && kept.key === JSON.stringify(el.ch) ? kept.files.map((f) => ({ ...f, base64: true })) : [{ name: 'content.xml', data: odfChartXml(el.ch!, cm(el.w), cm(el.h), el.chLook) }] }); }
        }
        if ((!d || !ext || !d.bytes.length) && !chartName) {
          if (el.type === 'chart') throw new Error('Nie można zapisać wykresu w ODP: brak danych i obrazu podglądu.');
          throw new Error('Nie można zapisać obrazu w ODP: brak obsługiwanych danych obrazu.');
        }
        let name = d && ext && d.bytes.length ? picOf.get(el.img!) : '';
        if (name === undefined && d) { name = `Pictures/img${pics.length + 1}.${ext}`; picOf.set(el.img!, name); pics.push({ name, bytes: d.bytes, mime: d.mime }); }
        const outline=el.line&&(el.lineW??1)>0;
        const mirror=[el.fh?'horizontal':'',el.fv?'vertical':''].filter(Boolean).join(' ')||'none';
        if(el.opacity!==undefined&&!validImageOpacity(el.opacity))throw new Error('Niepoprawna przezroczystość obrazu ODP.');
        const opacity=el.opacity!==undefined&&el.opacity<1?` draw:image-opacity="${el.opacity*100}%"`:'';
        let clip = '';
        if (el.crop && el.type === 'image' && Object.values(el.crop).some(Boolean)) {
          const full = d && imagePoints(d.bytes); if (!full || !validImageCrop(el.crop)) throw new Error('Nie można zachować kadrowania obrazu w ODP. Zapisz prezentację jako PPTX.');
          const at = (v: number) => `${Number(v.toFixed(5))}pt`;
          clip = ` fo:clip="rect(${at(el.crop.top * full.h)}, ${at(el.crop.right * full.w)}, ${at(el.crop.bottom * full.h)}, ${at(el.crop.left * full.w)})"`;
        }
        const gs = reg(gStyles, 'gr', JSON.stringify(['img',clip,el.shadow,outline?el.line:null,outline?el.lineW??1:null,mirror,opacity,el.dash,el.lineOpacity,el.lineCap,el.lineJoin]), (n) => `<style:style style:name="${n}" style:family="graphic"><style:graphic-properties draw:stroke="${outline?(el.dash?'dash':'solid'):'none'}"${outline&&el.dash?` draw:stroke-dash="${el.dash==='dot'?'OBPDot':'OBPDash'}"`:''}${outline?` svg:stroke-color="${hexc(el.line)}" svg:stroke-width="${cm(el.lineW??1)}"`:''} draw:fill="none" style:mirror="${mirror}"${opacity}${clip}${shadowAttrs(el)}${outline?strokeAttrs(el):''}/></style:style>`);
        // Film i dźwięk: wtyczka multimediów LibreOffice, a pod nią klatka podglądu.
        let plugin = '';
        if (el.av) {
          const file = el.av.media ? dataUriToBytes(deck.media[el.av.media] ?? '') : null, t = file && avType('', file.mime), url = safeAvUrl(el.av.url);
          if (!(file && t) && !url) throw new Error('Nie można zapisać filmu lub dźwięku w ODP: brak pliku.');
          let path = url ?? '';
          if (file && t) { path = picOf.get(el.av.media!) ?? ''; if (!path) { path = `Media/media${pics.length + 1}.${t.ext}`; picOf.set(el.av.media!, path); pics.push({ name: path, bytes: file.bytes, mime: t.mime }); } }
          plugin = `<draw:plugin xlink:href="${esc(path)}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad" draw:mime-type="application/vnd.sun.star.media"><draw:param draw:name="Loop" draw:value="${!!el.av.loop}"/><draw:param draw:name="Mute" draw:value="${!!el.av.mute}"/><draw:param draw:name="VolumeDB" draw:value="0"/><draw:param draw:name="Zoom" draw:value="fit"/></draw:plugin>`;
        }
        return `<draw:frame draw:style-name="${gs}" ${pos}>${plugin}${chartName?`<draw:object xlink:href="./${chartName}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`:''}${name?`<draw:image xlink:href="${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`:''}${el.alt&&/[\r\n\t]/.test(el.alt)?description:`<svg:title>${esc(el.alt??'')}</svg:title>`}</draw:frame>`;
      }
      if (el.type === 'table') {
        if (!el.cells?.length) throw new RangeError('Niepoprawny rozmiar tabeli prezentacji: brak wierszy.');
        const rows = el.cells.length, cols = el.cells.reduce((max,row)=>Math.max(max,row.length),0);
        if (!cols || rows > 4096 || cols > 4096 || rows * cols > 1000000) throw new RangeError('Niepoprawny rozmiar tabeli prezentacji.');
        const cw = tableShares(el.colW, cols), rh = tableShares(el.rowH, rows);
        const tk = (st:TableCellStyle,head:boolean) => reg(gStyles,'tc', JSON.stringify([st,head,el.line,el.lineW]), (n) => {
          const border=el.lineW===0?'none':(el.lineW??1)+'pt solid '+hexc(el.line??'#999999');
          const edges=TABLE_SIDES.map(side=>{if(!st.borders?.[side])return '';const edge=tableCellEdge(el,st,side);return ` fo:border-${side}="${edge.width===0?'none':edge.width+'pt solid '+edge.color}"`;}).join('');
          const padding=TABLE_SIDES.map(side=>st.padding?.[side]!==undefined?` fo:padding-${side}="${st.padding[side]}pt"`:'').join('');
          const text=`fo:font-size="${st.size??18}pt" fo:color="${st.color??'#222222'}"${st.b?' fo:font-weight="bold"':head?' fo:font-weight="normal"':''}${st.i?' fo:font-style="italic"':''}${st.u?' style:text-underline-style="solid" style:text-underline-width="auto"':''}${st.strike?' style:text-line-through-style="solid"':''}${st.font?` fo:font-family="${esc(st.font)}"`:''}`;
          return `<style:style style:name="${n}" style:family="table-cell"><style:table-cell-properties fo:background-color="${st.fill??'#ffffff'}" fo:border="${border}"${edges} style:vertical-align="${st.anchor??'middle'}" fo:padding="0.15cm"${padding}/><style:text-properties ${text}/></style:style>`;
        });
        const colSt = cw.map((f, i) => reg(gStyles, 'tcol', `${i}:${f}:${el.w}`, (n) => `<style:style style:name="${n}" style:family="table-column"><style:table-column-properties style:column-width="${cm(el.w * f)}"/></style:style>`));
        const spans = tableSpans(el);
        const body = el.cells.map((row, ri) => {
          const height = el.h * rh[ri];
          const rowSt = reg(gStyles, 'trow', String(height), (n) => `<style:style style:name="${n}" style:family="table-row"><style:table-row-properties style:row-height="${cm(height)}"/></style:style>`);
          const head = !!el.hdr && ri === 0;
          return `<table:table-row table:style-name="${rowSt}">` + Array.from({length:cols},(_,ci)=>{
            if(spans.hidden.has(`${ri}:${ci}`))return '<table:covered-table-cell/>';
            const span=spans.of.get(`${ri}:${ci}`),merge=span?` table:number-columns-spanned="${span[1]}" table:number-rows-spanned="${span[0]}"`:'';
            const {span:_span,...st}=tableCellStyle(el,ri,ci),style=tk(st,head);void _span;
            let text=paragraphs(row[ci]??'');
            if(st.align&&st.align!=='left'){
              const al=st.align==='right'?'end':st.align;
              const ps=reg(paraStyles,'P','table|'+al,n=>`<style:style style:name="${n}" style:family="paragraph"><style:paragraph-properties fo:text-align="${al}"/></style:style>`);
              text=(row[ci]??'').split(/\r\n?|\n/).map(line=>`<text:p text:style-name="${ps}">${spaces(line)}</text:p>`).join('');
            }
            return `<table:table-cell table:style-name="${style}"${merge} office:value-type="string">${text}</table:table-cell>`;
          }).join('') + '</table:table-row>';
        }).join('');
        return `<draw:frame ${pos}><table:table table:name="Tabela${z}" table:use-first-row-styles="${!!el.hdr}">${colSt.map((c) => `<table:table-column table:style-name="${c}"/>`).join('')}${body}</table:table>${el.alt ? `<svg:desc>${esc(el.alt)}</svg:desc>` : ''}</draw:frame>`;
      }
      if (isLine(el.type)) {
        const conn = connectorOf(el);
        const ls = reg(gStyles, 'gr', (conn ? 'conn' : '') + JSON.stringify(el.shadow ?? 0) + 'ln' + el.type + el.line + el.lineW + !!el.doubleArrow +(el.dash??'')+strokeAttrs(el)+markerName(el.arrowStyle)+markerName(el.arrowStartStyle??el.arrowStyle), (n) => `<style:style style:name="${n}" style:family="graphic"><style:graphic-properties draw:stroke="${el.lineW === 0 ? 'none' : el.dash?'dash':'solid'}"${el.dash?` draw:stroke-dash="${el.dash==='dot'?'OBPDot':'OBPDash'}"`:''} svg:stroke-color="${hexc(el.line ?? '#333333')}" svg:stroke-width="${cm(el.lineW ?? 3)}"${strokeAttrs(el)}${el.type === 'arrow' ? ` draw:marker-end="${markerName(el.arrowStyle)}" draw:marker-end-width="0.35cm" draw:marker-end-center="false"` : ''}${el.type==='arrow'&&el.doubleArrow?` draw:marker-start="${markerName(el.arrowStartStyle??el.arrowStyle)}" draw:marker-start-width="0.35cm" draw:marker-start-center="false"`:''}${conn?' draw:fill="none"':''}${shadowAttrs(el)}/></style:style>`);
        if (conn) {
          // Kształt łącznika zapisujemy jako gotową linię, a opis w osobnym atrybucie pozwala nam znów go edytować.
          const k = 2540 / 72, w = Math.max(1, Math.round(el.w * k)), h = Math.max(1, Math.round(el.h * k));
          return `<draw:path draw:style-name="${ls}" svg:x="${cm(el.x)}" svg:y="${cm(el.y)}" svg:width="${cm(el.w)}" svg:height="${cm(el.h)}" svg:viewBox="0 0 ${w} ${h}" svg:d="${connectorPath(conn, el.w, el.h, el.fh, el.fv, k)}" obp:connector="${[conn.curved ? 'curved' : 'bent', conn.n, conn.vert ? 1 : 0, el.fh ? 1 : 0, el.fv ? 1 : 0, ...conn.adj].join(' ')}"${ties(el).own} draw:z-index="${z - 1}"${nameAttr}>${description}</draw:path>`;
        }
        const xa = el.fh ? el.x + el.w : el.x, xb = el.fh ? el.x : el.x + el.w, ya = el.fv ? el.y + el.h : el.y, yb = el.fv ? el.y : el.y + el.h;
        const tie = ties(el), tag = tie.native ? 'draw:connector' : 'draw:line';
        return `<${tag} draw:style-name="${ls}"${tie.native ? ' draw:type="line"' + tie.native : tie.own} svg:x1="${cm(xa)}" svg:y1="${cm(ya)}" svg:x2="${cm(xb)}" svg:y2="${cm(yb)}" draw:z-index="${z - 1}"${nameAttr}>${description}</${tag}>`;
      }
      const outline=el.line&&(el.lineW??1)>0;
      const inset=el.insets;
      if(inset&&!validTextInsets(inset))throw new Error('Niepoprawne marginesy pola tekstowego ODP.');
      const padding=inset?`fo:padding-top="${inset.top}pt" fo:padding-bottom="${inset.bottom}pt" fo:padding-left="${inset.left}pt" fo:padding-right="${inset.right}pt"`:'fo:padding-top="0.127cm" fo:padding-bottom="0.127cm" fo:padding-left="0.254cm" fo:padding-right="0.254cm"';
      const gk = JSON.stringify([el.fill, outline?el.line:null, outline?el.lineW??1:null, el.anchor, el.type,inset,el.noWrap,el.dash,el.fillOpacity,el.lineOpacity,el.lineCap,el.lineJoin,el.verticalText,gradientOf(el),el.shadow,fitted(el)]);
      const gs = reg(gStyles, 'gr', gk, (n) => `<style:style style:name="${n}" style:family="graphic"><style:graphic-properties draw:stroke="${outline?(el.dash?'dash':'solid'):'none'}"${outline&&el.dash?` draw:stroke-dash="${el.dash==='dot'?'OBPDot':'OBPDash'}"`:''}${outline ? ` svg:stroke-color="${hexc(el.line)}" svg:stroke-width="${cm(el.lineW ?? 1)}"${strokeAttrs(el)}` : ''}${fillAttrs(el)}${shadowAttrs(el)} ${el.verticalText?' style:writing-mode="tb-rl"':''} draw:textarea-vertical-align="${el.anchor ?? 'top'}" draw:textarea-horizontal-align="justify" draw:auto-grow-height="${fitted(el)}" draw:auto-grow-width="${fitted(el)&&!!el.noWrap}" ${padding} fo:wrap-option="${el.noWrap?'no-wrap':'wrap'}"/></style:style>`);
      const body = parasXml(el.paras);
      if (el.type === 'text') return `<draw:frame draw:style-name="${gs}" ${pos}><draw:text-box>${body}</draw:text-box>${description}</draw:frame>`;
      const native = el.type === 'rect' && el.geom?.prst && !el.geom.av ? ODF_NATIVE[el.geom.prst] : undefined, ratios = shapeRatios(el.type, el.w, el.h, el.geom?.av);
      const extra = el.type === 'rect' && el.geom && !native ? shapePath(el.geom, el.w, el.h) : undefined;
      const geo = el.type === 'ellipse' ? 'ellipse' : el.type === 'roundRect' ? 'round-rectangle' : el.type==='parallelogram'?'parallelogram':el.type==='rightTriangle'?'right-triangle':el.type==='hexagon'?'hexagon':el.type==='pentagon'?'pentagon':el.type==='trapezoid'?'trapezoid':el.type==='star5'?'star5':el.type==='octagon'?'octagon':el.type==='chevron'?'chevron':el.type === 'triangle' ? 'isosceles-triangle' : el.type === 'diamond' ? 'diamond' : el.type === 'rightArrow' ? 'right-arrow' : el.type==='downArrow'?'down-arrow':'rectangle';
      return `<draw:custom-shape draw:style-name="${gs}" ${pos}>${body}<draw:enhanced-geometry draw:type="${native??(extra?'non-primitive':geo)}" svg:viewBox="0 0 21600 21600"${el.type==='roundRect'&&el.geom?.av?` draw:modifiers="${Math.round(cornerShare(el)*21600)}"`:ratios?` draw:modifiers="${ratios.map(v=>Math.round(v*21600)).join(' ')}"`:''}${el.geom?.prst&&(extra||native)?` obp:prst="${esc(el.geom.prst)}"${el.geom.av?` obp:av="${[...el.geom.av.matchAll(/fmla="val (-?\d+)"/g)].map(m=>m[1]).join(' ')}"`:''}`:''}${extra?` draw:enhanced-path="${toOdf(extra)}"`:''}${(isPolygon(el.type)||extra)&&el.fh?' draw:mirror-horizontal="true"':''}${(isPolygon(el.type)||extra)&&el.fv?' draw:mirror-vertical="true"':''}/>${description}</draw:custom-shape>`;
    }
  };
  const pageStyle=(bg?:string,transition?:Slide['transition'],hide?:boolean,hidden?:boolean,speed?:TransitionSpeed,direction?:TransitionDirection,zoom?:Slide['zoomDirection'],advance?:number,splitOrientation?:Slide['splitOrientation'],splitDirection?:Slide['splitDirection'],patternOrientation?:Slide['patternOrientation'],wheelSpokes?:Slide['wheelSpokes'],coverDirection?:Slide['coverDirection'],picture?:string):string=>{
    const d=validTransitionDirection(direction)?direction:'left';
    const bar=d==='up'||d==='down'?'topToBottom':'leftToRight';
    const reverse=d==='up'||d==='left'?' smil:direction="reverse"':'';
    const effect=transition==='fade'?'smil:type="fade" smil:subtype="crossfade"':transition==='push'?`smil:type="pushWipe" smil:subtype="${d==='left'?'fromRight':d==='right'?'fromLeft':d==='up'?'fromBottom':'fromTop'}"`:transition==='wipe'?`smil:type="barWipe" smil:subtype="${bar}"${reverse}`:transition==='zoom'?`smil:type="irisWipe" smil:subtype="rectangle"${zoom==='out'?' smil:direction="reverse"':''}`:transition==='split'?`smil:type="barnDoorWipe" smil:subtype="${splitOrientation==='horizontal'?'horizontal':'vertical'}"${splitDirection==='in'?' smil:direction="reverse"':''}`:
      transition==='circle'?'smil:type="ellipseWipe" smil:subtype="circle"':
      transition==='diamond'?'smil:type="irisWipe" smil:subtype="diamond"':
      transition==='plus'?'smil:type="fourBoxWipe" smil:subtype="cornersOut"':
      transition==='blinds'||transition==='randomBar'?`smil:type="${transition==='blinds'?'blindsWipe':'randomBarWipe'}" smil:subtype="${patternOrientation==='vertical'?'vertical':'horizontal'}"`:
      transition==='checker'?`smil:type="checkerBoardWipe" smil:subtype="${patternOrientation==='vertical'?'down':'across'}"`:
      transition==='dissolve'?'smil:type="dissolve" smil:subtype="default"':
      transition==='wedge'?'smil:type="fanWipe" smil:subtype="centerTop"':
      transition==='wheel'?`smil:type="pinWheelWipe" smil:subtype="${WHEEL_ODP[validWheelSpokes(wheelSpokes)?wheelSpokes:4]}"`:
      transition==='cover'?`smil:type="slideWipe" smil:subtype="${COVER_ODP[validCoverDirection(coverDirection)?coverDirection:'left']}"`:'';
    const timing=validAdvanceAfter(advance)?` presentation:transition-type="automatic" presentation:duration="PT${advance}S"`:effect?' presentation:transition-type="manual"':'';
    const speedAttr=effect?` presentation:transition-speed="${speed==='fast'?'fast':speed==='slow'?'slow':'medium'}" ${effect}`:'';
    if(!bg&&!picture&&!effect&&!timing&&!hide&&!hidden)return'';
    const key=JSON.stringify([bg,picture,effect,timing,speedAttr,hide,hidden]);
    return ` draw:style-name="${reg(pageStyles,'dp',key,n=>`<style:style style:name="${n}" style:family="drawing-page"><style:drawing-page-properties${picture?` draw:background-size="border" draw:fill="bitmap" ${picture}`:bg?` draw:background-size="border" draw:fill="solid" draw:fill-color="${hexc(bg)}"`:''}${timing}${speedAttr}${hide?' presentation:background-objects-visible="false"':''}${hidden?' presentation:visibility="hidden"':''}/></style:style>`)}"`;
  };
  return { elsXml, pageStyle, paragraphs, auto: () => auto.join('') };
  };

  const main = renderer(''), mst = renderer('M');
  const { paragraphs } = main;
  const masterXml = mst.elsXml(deck.master?.els ?? []);
  const masterStyle = mst.pageStyle(deck.master?.bg);
  const backdrops = new Map<string, string>();
  const backdropAttrs = (slide: Slide): string | undefined => {
    const uri = slideBackdrop(deck, slide), d = uri ? dataUriToBytes(uri) : null, ext = d && extFromMime(d.mime); if (!d || !ext) return undefined;
    let file = picOf.get(slide.bgImg!); if (!file) { file = `Pictures/img${pics.length + 1}.${ext}`; picOf.set(slide.bgImg!, file); pics.push({ name: file, bytes: d.bytes, mime: d.mime }); }
    let name = backdrops.get(file); if (!name) { name = 'OBPTlo' + (backdrops.size + 1); backdrops.set(file, name); }
    return `draw:fill-image-name="${name}"${slide.bgTile ? ` style:repeat="repeat" draw:fill-image-width="${cm(slide.bgTile[0])}" draw:fill-image-height="${cm(slide.bgTile[1])}" draw:fill-image-ref-point="top-left"` : ' style:repeat="stretch"'}`;
  };
  const id0 = (slide: Slide) => 'strona' + (deck.slides.indexOf(slide) + 1);
  const pages = deck.slides.map((slide, si) => {
    const ds = main.pageStyle(slide.bg,slide.transition,slide.hideMaster,slide.hidden,slide.transitionSpeed,slide.transitionDirection,slide.zoomDirection,slide.advanceAfter,slide.splitOrientation,slide.splitDirection,slide.patternOrientation,slide.wheelSpokes,slide.coverDirection,backdropAttrs(slide));
    const sec = slide.section ? ` obp:section="${esc(slide.section.name)}" obp:section-id="${esc(slide.section.id)}"` : '';
    const els = main.elsXml(slide.els);
    const steps = animationSteps(slide.els);
    const timing = steps.length ? `<anim:par smil:dur="indefinite" smil:restart="never" presentation:node-type="timing-root"><anim:seq smil:dur="indefinite" presentation:node-type="main-sequence">${steps.map((step) =>
      `<anim:par smil:begin="${step.auto ? `${id0(slide)}.begin` : 'next'}" smil:fill="hold"><anim:par smil:begin="0s" smil:fill="hold">${step.items.map(({ el: e, at }) => {
        const id = animId(e), def = animDef(e.anim)!, dir = def.dir ? ` presentation:preset-sub-type="from-${validAnimationDirection(e.animDirection) ? e.animDirection : 'left'}"` : '';
        const show = (v: string, begin: string) => `<anim:set smil:begin="${begin}" smil:dur="0.001s" smil:fill="hold" smil:targetElement="${id}" smil:attributeName="visibility" smil:to="${v}"/>`;
        const node = e.animStart === 'with' ? 'with-previous' : e.animStart === 'after' ? 'after-previous' : 'on-click';
        return `<anim:par smil:begin="${at / 1000}s" smil:fill="hold" presentation:node-type="${node}" presentation:preset-class="${{ entr: 'entrance', emph: 'emphasis', exit: 'exit' }[def.cls]}" presentation:preset-id="${def.odp}"${dir}>${def.cls === 'entr' ? show('visible', '0s') : ''}${odpEffect(e, id)}${def.cls === 'exit' ? show('hidden', `${Math.max(0, animMs(e) - 1) / 1000}s`) : ''}</anim:par>`;
      }).join('')}</anim:par></anim:par>`).join('')}</anim:seq></anim:par>` : '';
    const notes = slide.notes?.length ? `<presentation:notes><draw:page-thumbnail draw:layer="layout" svg:width="${thumbW.toFixed(3)}cm" svg:height="${thumbH.toFixed(3)}cm" svg:x="${((21-thumbW)/2).toFixed(3)}cm" svg:y="${(2.2+(8.3-thumbH)/2).toFixed(3)}cm" draw:page-number="${si + 1}" presentation:class="page"/><draw:frame presentation:class="notes" svg:width="16.8cm" svg:height="11.8cm" svg:x="2.1cm" svg:y="13.4cm"><draw:text-box>${paragraphs(slide.notes)}</draw:text-box></draw:frame></presentation:notes>` : '';
    return `<draw:page draw:name="${esc(slide.name ?? `Slajd${si + 1}`)}"${slide.name?'':' obp:generated-name="true"'}${ds}${sec}${steps[0]?.auto ? ` draw:id="${id0(slide)}"` : ''} draw:master-page-name="Default">${els}${timing}${notes}</draw:page>`;
  });

  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${DECL} office:version="1.3"><office:font-face-decls/>` +
    `<office:automatic-styles>${main.auto()}</office:automatic-styles>` +
    `<office:body><office:presentation>${pages.join('')}</office:presentation></office:body></office:document-content>`;
  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${DECL} office:version="1.3"><office:styles>` +
    `<style:default-style style:family="graphic"><style:text-properties style:font-name="Calibri" fo:font-family="Calibri" fo:font-size="18pt"/></style:default-style>` +
    `<draw:stroke-dash draw:name="OBPDash" draw:style="rect" draw:dots1="1" draw:dots1-length="400%" draw:distance="300%"/><draw:stroke-dash draw:name="OBPDot" draw:style="round" draw:dots1="1" draw:dots1-length="0cm" draw:distance="0.12cm"/><draw:marker draw:name="Arrow" svg:viewBox="0 0 20 30" svg:d="m10 0-10 30h20z"/><draw:marker draw:name="OBPstealth" svg:viewBox="0 0 20 30" svg:d="M10 0 L0 30 L10 23 L20 30 Z"/><draw:marker draw:name="OBPdiamond" svg:viewBox="0 0 20 30" svg:d="M10 0 L20 15 L10 30 L0 15 Z"/><draw:marker draw:name="OBPoval" svg:viewBox="0 0 20 30" svg:d="M10 0 C23 0 23 30 10 30 C-3 30 -3 0 10 0 Z"/><draw:marker draw:name="OBPopen" svg:viewBox="0 0 20 30" svg:d="M10 0 L0 24 L3 27 L10 9 L17 27 L20 24 Z"/>${gradientDefs()}${Array.from(backdrops, ([file, name]) => `<draw:fill-image draw:name="${name}" xlink:href="${file}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`).join('')}<style:style style:name="standard" style:family="graphic"/></office:styles>` +
    `<office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" fo:page-width="${pageDimension(deck.w)}" fo:page-height="${pageDimension(deck.h)}" style:print-orientation="${deck.h > deck.w ? 'portrait' : 'landscape'}"/></style:page-layout>${mst.auto()}</office:automatic-styles>` +
    `<office:master-styles><style:master-page style:name="Default" style:page-layout-name="PM1"${masterStyle}>${masterXml}</style:master-page></office:master-styles></office:document-styles>`;
  const manifest = `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">` +
    `<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.presentation"/>` +
    `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>` +
    pics.map((p) => `<manifest:file-entry manifest:full-path="${p.name}" manifest:media-type="${p.mime}"/>`).join('') +
    objects.map((o) => `<manifest:file-entry manifest:full-path="${o.name}/" manifest:media-type="${CHART_MIME}"/>` + o.files.map((f) => `<manifest:file-entry manifest:full-path="${o.name}/${f.name}" manifest:media-type="text/xml"/>`).join('')).join('') + `</manifest:manifest>`;
  const zip = new PakerZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', manifest);
  zip.file('content.xml', content);
  zip.file('styles.xml', styles);
  for (const p of pics) zip.file(p.name, p.bytes);
  for (const o of objects) for (const f of o.files) zip.file(`${o.name}/${f.name}`, f.data, { base64: !!f.base64 });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.oasis.opendocument.presentation' });
}

// ======================= import =======================
const A = (el: Element, ns: string, n: string) => el.getAttributeNS(ns, n);
function kids(el: Element): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) out.push(c);
  return out;
}
const toPt = (v: string | null): number | null => {
  const m = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(cm|mm|in|pt|px|pc)$/.exec(v?.trim() ?? '');
  if (!m) return null;
  const n = parseFloat(m[1]);
  if (!Number.isFinite(n)) return null;
  const factor = m[2] === 'pc' ? 12 : m[2] === 'cm' ? 72 / 2.54 : m[2] === 'mm' ? 72 / 25.4 : m[2] === 'in' ? 72 : m[2] === 'px' ? 0.75 : 1;
  const points = n * factor;
  return Number.isFinite(points) ? points : null;
};

interface St { grad?: string; clip?: string; shadowOn?: boolean; shadow?: Partial<Shadow>; grow?: boolean; list?: string; cellBorders?:Partial<Record<TableSide,TableCellEdge>>; cellPadding?:Partial<TextInsets>; family: string; parent?: string; run: Partial<Run>; align?: string; dir?: 'rtl'|'ltr'; fill?: string; fillOn?: boolean; stroke?: string; strokeOn?: boolean; strokeW?: number; mirror?: string; arrow?: boolean; startArrow?: boolean; arrowStyle?:ArrowStyle; arrowStartStyle?:ArrowStyle; verticalText?:boolean; anchor?: string; insets?:Partial<TextInsets>; noWrap?:boolean; opacity?:number; fillOpacity?:number; lineOpacity?:number; lineCap?:LineCap; lineJoin?:LineJoin; dash?:'dash'|'dot'|'solid'; lineSpacing?:number; lineSpacingPt?:number; indentLeft?:number; indentRight?:number; firstLineIndent?:number; spaceBefore?:number; spaceAfter?:number; bg?: string; /** obraz w tle strony; pusta nazwa = strona ma inne tło */ bgPic?: { name: string; repeat?: string; w?: number; h?: number }; trans?:Slide['transition']; transitionSpeed?:TransitionSpeed; transitionDirection?:TransitionDirection; zoomDirection?:Slide['zoomDirection']; splitOrientation?:Slide['splitOrientation']; splitDirection?:Slide['splitDirection']; patternOrientation?:Slide['patternOrientation']; wheelSpokes?:Slide['wheelSpokes']; coverDirection?:Slide['coverDirection']; advanceAfter?:number; hide?: boolean; hidden?:boolean; rowh?: string; colw?: string }

export async function importOdp(data: ArrayBuffer | Uint8Array): Promise<Deck> {
  const zip = await PakerZip.loadAsync(data);
  const parse = parseOfficeXml;
  const cx = await zip.file('content.xml')?.async('string');
  if (!cx) throw new Error('To nie jest poprawny plik ODP (brak content.xml).');
  const sx = await zip.file('styles.xml')?.async('string');
  const content = parse(cx), stylesDoc = sx ? parse(sx) : null;
  const root = content.documentElement;
  const bodies = kids(root).filter(el => el.namespaceURI === NS.office && el.localName === 'body');
  const presentations = bodies.length === 1 ? kids(bodies[0]).filter(el => el.namespaceURI === NS.office && el.localName === 'presentation') : [];
  if (root.namespaceURI !== NS.office || !['document-content','document'].includes(root.localName) || presentations.length !== 1)
    throw new Error('Uszkodzony plik ODP (brak prezentacji).');
  const presentation = presentations[0];
  const pages = kids(presentation).filter(el => el.namespaceURI === NS.draw && el.localName === 'page');
  const docs = stylesDoc ? [stylesDoc, content] : [content];

  const fontNames = new Map<string,string>(), fontsBySource = new Map<Document,Map<string,string>>();
  for (const d of docs){
    const sourceNames = new Map<string,string>();fontsBySource.set(d,sourceNames);
    for (const face of Array.from(d.getElementsByTagNameNS(NS.style, 'font-face'))) {
      const name = A(face, NS.style, 'name'), family = A(face, NS.svg, 'font-family');
      if (name && family) {fontNames.set(name, family);sourceNames.set(name,family);}
    }
  }
  const styles = new Map<string, St>(), masterStyles = new Map<string,St>();
  const defaults = new Map<string, St>(), masterDefaults = new Map<string,St>();
  // Automatic style names are local to the XML part. A master object in
  // styles.xml must not accidentally pick up a same-named slide style.
  let inMasterStyles=false;
  const defaultOf=(family:string)=>inMasterStyles?masterDefaults.get(family)??defaults.get(family):defaults.get(family);
  const withMasterStyles=async<T>(run:()=>Promise<T>):Promise<T>=>{
    const old=inMasterStyles;inMasterStyles=true;
    try{return await run();}finally{inMasterStyles=old;}
  };
  for (const d of docs) for (const st of [...Array.from(d.getElementsByTagNameNS(NS.style, 'style')),
    ...Array.from(d.getElementsByTagNameNS(NS.style,'default-style'))]) {
    const name = A(st, NS.style, 'name');
    const isDefault=st.localName==='default-style';
    if (!name&&!isDefault) continue;
    const s: St = { family: A(st, NS.style, 'family') ?? '', parent: A(st, NS.style, 'parent-style-name') ?? undefined, run: {} };
    const listName = A(st, NS.style, 'list-style-name'); if (listName) s.list = listName;
    for (const p of kids(st)) {
      // LibreOffice zapisuje wygląd komórek na slajdzie jak dla kształtów, we własnej przestrzeni nazw.
      const cellGraphic = s.family === 'table-cell' && p.localName === 'graphic-properties';
      if (p.namespaceURI !== NS.style && !(cellGraphic && p.namespaceURI === LOEXT)) continue;
      if (s.family === 'table-cell' && ['table-cell-properties','paragraph-properties'].includes(p.localName)) {
        const common = A(p,NS.fo,'border');
        // Explicit side-specific declarations override the shorthand. Our
        // uniform border model uses the first visible side when sides differ.
        const sides = ['left','top','right','bottom'].map(side => A(p,NS.fo,'border-' + side) ?? common);
        const specified = sides.filter((side): side is string => side !== null);
        for(const [i,raw] of sides.entries()){
          if(raw===null)continue;const parts=raw.trim().split(/\s+/),side=TABLE_SIDES[i];
          const color=parts.find(v=>/^#[0-9a-f]{6}$/i.test(v)),width=parts.map(v=>v==='0'?0:toPt(v)).find(v=>v!==null&&v>=0&&v<=1584);
          if(parts.includes('none')||parts.includes('hidden')||width===0)(s.cellBorders??={})[side]={width:0};
          else if(width!==undefined&&width!==null)(s.cellBorders??={})[side]={width,color:color?.toLowerCase()};
        }
        const visible = specified.map(side => {
          const parts = side.trim().split(/\s+/);
          if (parts.some(part => part === 'none' || part === 'hidden')) return null;
          const width = parts.map(toPt).find(n => n !== null && n > 0);
          const color = parts.find(part => /^#[0-9a-f]{6}$/i.test(part));
          return width != null ? {width, color} : null;
        }).find(edge => edge !== null);
        if (visible) {
          s.strokeOn = true; s.strokeW = visible.width;
          if (visible.color) s.stroke = visible.color.toLowerCase();
        } else if (specified.length && specified.every(side => /^(?:none|hidden)$/.test(side.trim()) || side.split(/\s+/).some(part => toPt(part) === 0))) {
          s.strokeOn = false; s.strokeW = 0;
        }
      }
      if (p.localName === 'text-properties') {
        const explicitLang=A(p,NS.style,'rfc-language-tag'),baseLang=A(p,NS.fo,'language'),country=A(p,NS.fo,'country');
        if(explicitLang!==null||baseLang!==null){
          const language=safeTextLanguage(explicitLang??(baseLang&&baseLang!=='none'?baseLang+(country&&country!=='none'?'-'+country:''):''));
          s.run.lang=language;
        }
        const trackingRaw=A(p,NS.fo,'letter-spacing');
        if(trackingRaw!==null){const tracking=trackingRaw==='normal'||trackingRaw==='0'?0:toPt(trackingRaw);if(validTracking(tracking))s.run.tracking=tracking;}
        const fs = toPt(A(p, NS.fo, 'font-size')); if (fs) s.run.size = Math.round(fs * 100) / 100;
        const weight = A(p, NS.fo, 'font-weight');
        if (weight && /^(bold|normal|[1-9]00)$/.test(weight)) s.run.b = weight === 'bold' || Number(weight) >= 600;
        const slant = A(p, NS.fo, 'font-style');
        if (slant) s.run.i = slant === 'italic' || slant === 'oblique';
        const u = A(p, NS.style, 'text-underline-style'),ut=A(p,NS.style,'text-underline-type');
        if(u){s.run.u=u!=='none';s.run.underlineStyle=u==='wave'?'wave':ut==='double'?'double':undefined;}
        else if(ut)s.run.underlineStyle=ut==='double'?'double':undefined;
        const underlineColor=A(p,NS.style,'text-underline-color');
        if(underlineColor!==null)s.run.underlineColor=/^#[0-9a-f]{6}$/i.test(underlineColor)?underlineColor.toLowerCase():undefined;
        const strike=A(p,NS.style,'text-line-through-style'),st=A(p,NS.style,'text-line-through-type');
        if(strike){s.run.strike=strike!=='none';s.run.strikeStyle=st==='double'?'double':undefined;}
        else if(st)s.run.strikeStyle=st==='double'?'double':undefined;
        const transform=A(p,NS.fo,'text-transform'),variant=A(p,NS.fo,'font-variant');
        if(transform!==null||variant!==null)s.run.caps=transform==='uppercase'?'all':variant==='small-caps'?'small':undefined;
        const highlight=A(p,NS.fo,'background-color');
        if(highlight==='transparent')s.run.highlight=undefined;
        else if(highlight&&/^#[0-9a-f]{6}$/i.test(highlight))s.run.highlight=highlight.toLowerCase();
        const shift=A(p,NS.style,'text-position')?.trim().split(/\s+/)[0];
        if(shift){
          const n=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(shift)?parseFloat(shift):0;
          s.run.script=shift==='super'||n>0?'super':shift==='sub'||n<0?'sub':undefined;
          s.run.baseline=validScriptBaseline(n)&&n!==0?n:undefined;
        }
        const c = A(p, NS.fo, 'color'); if (/^(true|1)$/.test(A(p,NS.style,'use-window-font-color')??''))s.run.color=undefined;else if (c && /^#[0-9a-f]{6}$/i.test(c)) s.run.color = c.toLowerCase();
        const alias = A(p, NS.style, 'font-name');
        const ff = A(p, NS.fo, 'font-family') ?? (alias && (fontsBySource.get(d)?.get(alias) ?? fontNames.get(alias) ?? alias)); if(ff){
          const value=ff.trim(),quoted=/^(['"])(.*?)\1/.exec(value);
          s.run.font=safeFontFamily(quoted?quoted[2]:value.split(',')[0]);
        }
      } else if (p.localName === 'paragraph-properties') {
        const al = A(p, NS.fo, 'text-align'); if (al) s.align = al;
        const lineRaw=A(p,NS.fo,'line-height')??'';
        const line=/^\d+(?:\.\d+)?%$/.test(lineRaw)?Number(lineRaw.slice(0,-1))/100:undefined;
        if(validLineSpacing(line))s.lineSpacing=line;else {const fixed=toPt(lineRaw);if(validFixedLineSpacing(fixed))s.lineSpacingPt=fixed;}
        for(const [key,attr] of [['spaceBefore','margin-top'],['spaceAfter','margin-bottom']] as const){
          const raw=A(p,NS.fo,attr),n=raw==='0'?0:toPt(raw);
          if(validParagraphSpace(n))s[key]=n;
        }
        for(const [key,attr] of [['indentLeft','margin-left'],['indentRight','margin-right'],['firstLineIndent','text-indent']] as const){
          const raw=A(p,NS.fo,attr),value=raw==='0'?0:toPt(raw);
          if(validIndent(value))s[key]=value;
        }
        const mode=A(p,NS.style,'writing-mode');
        if(mode==='rl-tb'||mode==='rl')s.dir='rtl';
        else if(mode==='lr-tb'||mode==='lr')s.dir='ltr';
      } else if (p.localName === 'graphic-properties') {
        const f = A(p, NS.draw, 'fill'); if (f) { s.fillOn = f !== 'none'; s.grad = f === 'gradient' ? A(p, NS.draw, 'fill-gradient-name') ?? '' : ''; }
        const clip = A(p, NS.fo, 'clip'); if (clip) s.clip = clip;
        const grow = A(p, NS.draw, 'auto-grow-height'); if (grow) s.grow = grow === 'true';
        const shade = A(p, NS.draw, 'shadow'); if (shade) s.shadowOn = shade === 'visible';
        for (const [key, ns, attr] of [['dx', NS.draw, 'shadow-offset-x'], ['dy', NS.draw, 'shadow-offset-y'], ['blur', LOEXT, 'shadow-blur']] as const) { const raw = p.getAttributeNS(ns, attr), v = raw === '0' ? 0 : toPt(raw); if (v !== null) (s.shadow ??= {})[key] = v; }
        const shadeInk = A(p, NS.draw, 'shadow-color'), shadeAlpha = /^(\d+(?:\.\d+)?)%$/.exec(A(p, NS.draw, 'shadow-opacity') ?? '');
        if (shadeInk && /^#[0-9a-f]{6}$/i.test(shadeInk)) (s.shadow ??= {}).color = shadeInk.toLowerCase();
        if (shadeAlpha) (s.shadow ??= {}).opacity = Number(shadeAlpha[1]) / 100;
        if (cellGraphic) for (const side of TABLE_SIDES) { const raw = A(p, NS.fo, 'padding-' + side) ?? A(p, NS.fo, 'padding'), v = raw === '0' ? 0 : toPt(raw); if (v !== null && v >= 0) (s.cellPadding ??= {})[side] = v; }
        const fc = A(p, NS.draw, 'fill-color'); if (fc && /^#[0-9a-f]{6}$/i.test(fc)) s.fill = fc.toLowerCase();
        const sk = A(p, NS.draw, 'stroke'); if (sk) s.strokeOn = sk !== 'none';
        if(sk==='dash'){
          const name=A(p,NS.draw,'stroke-dash');
          const rule=docs.flatMap(doc=>Array.from(doc.getElementsByTagNameNS(NS.draw,'stroke-dash'))).find(el=>A(el,NS.draw,'name')===name);
          const length=rule?toPt(A(rule,NS.draw,'dots1-length')):null;
          s.dash=(name==='OBPDot'||length===0)?'dot':'dash';
        }else if(sk==='solid'||sk==='none')s.dash='solid';
        const wrap=A(p,NS.fo,'wrap-option');
        if(wrap==='no-wrap'||wrap==='wrap')s.noWrap=wrap==='no-wrap';
        const rawOpacity=A(p,NS.draw,'image-opacity')??'';
        const opacity=/^\d+(?:\.\d+)?%$/.test(rawOpacity)?Number(rawOpacity.slice(0,-1))/100:undefined;
        if(validImageOpacity(opacity))s.opacity=opacity;
        for(const [key,ns,attr] of [['fillOpacity',NS.draw,'opacity'],['lineOpacity',NS.svg,'stroke-opacity']] as const){
          const raw=A(p,ns,attr);if(raw===null)continue;
          const val=/^\d+(?:\.\d+)?%$/.test(raw)?Number(raw.slice(0,-1))/100:/^(?:0(?:\.\d+)?|1(?:\.0+)?)$/.test(raw)?Number(raw):undefined;
          if(validImageOpacity(val))s[key]=val;
        }
        const cap=A(p,NS.svg,'stroke-linecap'),join=A(p,NS.draw,'stroke-linejoin');
        const lineCap=cap==='butt'?'flat':cap;
        if(validLineCap(lineCap))s.lineCap=lineCap;
        if(validLineJoin(join))s.lineJoin=join;
        const sc = A(p, NS.svg, 'stroke-color'); if (sc && /^#[0-9a-f]{6}$/i.test(sc)) s.stroke = sc.toLowerCase();
        const width = A(p,NS.svg,'stroke-width'); const sw = width?.trim()==='0' ? 0 : toPt(width); if (sw !== null && sw >= 0) s.strokeW = sw;
        const mirror=A(p,NS.style,'mirror');if(mirror!==null)s.mirror=mirror;
        const markerStyle=(name:string):ArrowStyle=>{
          const low=name.toLowerCase();return low.includes('diamond')?'diamond':low.includes('oval')||low.includes('circle')?'oval':low.includes('stealth')||low.includes('concave')?'stealth':low.includes('open')?'open':'triangle';
        };
        const ms = A(p, NS.draw, 'marker-start'); if (ms !== null){s.startArrow=!!ms&&ms!=='none';s.arrowStartStyle=markerStyle(ms);}
        const me = A(p, NS.draw, 'marker-end'); if (me !== null){s.arrow=!!me&&me!=='none';s.arrowStyle=markerStyle(me);}
        const writingMode=A(p,NS.style,'writing-mode');
        if(writingMode==='tb-rl'||writingMode==='lr-tb'||writingMode==='rl-tb')s.verticalText=writingMode==='tb-rl';
        const an = A(p, NS.draw, 'textarea-vertical-align'); if (an) s.anchor = an;
        const common=A(p,NS.fo,'padding');
        for(const side of ['left','top','right','bottom'] as const){
          const raw=A(p,NS.fo,'padding-'+side)??common;if(raw===null)continue;
          const n=raw.trim()==='0'?0:toPt(raw);
          if(n!==null&&n>=0&&n<=2147483647/12700)(s.insets??={})[side]=n;
        }
      } else if (p.localName === 'table-cell-properties') {
        const bgc = A(p, NS.fo, 'background-color'); if(bgc==='transparent'){s.fillOn=false;}else if (bgc && /^#[0-9a-f]{6}$/i.test(bgc)) { s.fill = bgc.toLowerCase(); s.fillOn = true; }
        const vertical=A(p,NS.style,'vertical-align');if(vertical==='top'||vertical==='middle'||vertical==='bottom')s.anchor=vertical;
        const pad=A(p,NS.fo,'padding');
        for(const side of TABLE_SIDES){const individual=A(p,NS.fo,'padding-'+side),raw=individual??pad;
          // The legacy exporter always injected 0.15cm padding; don't add a
          // per-cell record for that unchanged default. Explicit sides win.
          if(raw===null||individual===null&&raw==='0.15cm')continue;
          const value=raw.trim()==='0'?0:toPt(raw);if(value!==null&&Number.isFinite(value)&&value>=0&&value<=2147483647/12700)(s.cellPadding??={})[side]=value;
        }
      } else if (p.localName === 'table-row-properties') {
        s.rowh = A(p, NS.style, 'row-height') ?? A(p, NS.style, 'min-row-height') ?? undefined;
      } else if (p.localName === 'table-column-properties') {
        const cwid = A(p, NS.style, 'column-width'); if (cwid) s.colw = cwid;
      } else if (p.localName === 'drawing-page-properties') {
        const visible = A(p, NS.presentation, 'background-objects-visible');
        if (visible) s.hide = visible === 'false' || visible === '0';
        const visibility=A(p,NS.presentation,'visibility');
        if(visibility==='hidden'||visibility==='visible')s.hidden=visibility==='hidden';
        const f = A(p, NS.draw, 'fill'); const fc = A(p, NS.draw, 'fill-color');
        if (f === 'solid' && fc && /^#[0-9a-f]{6}$/i.test(fc)) s.bg = fc.toLowerCase();
        if (f && f !== 'none') s.bgPic = f === 'bitmap' ? { name: A(p, NS.draw, 'fill-image-name') ?? '', repeat: A(p, NS.style, 'repeat') ?? 'repeat', w: toPt(A(p, NS.draw, 'fill-image-width')) ?? 0, h: toPt(A(p, NS.draw, 'fill-image-height')) ?? 0 } : { name: '' };
        const smil='urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0';
        const sm=p.getAttributeNS(smil,'type')??'',sub=p.getAttributeNS(smil,'subtype')??'',reverse=p.getAttributeNS(smil,'direction')==='reverse',ts=A(p,NS.presentation,'transition-style')??'';
        const speed=A(p,NS.presentation,'transition-speed');if(speed==='fast'||speed==='slow')s.transitionSpeed=speed;else if(speed==='medium')s.transitionSpeed='med';
        const mode=A(p,NS.presentation,'transition-type'),raw=A(p,NS.presentation,'duration')??'';
        const time=/^PT(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?$/.exec(raw);
        if(mode==='automatic'&&time){
          const seconds=Number(time[1]??0)*3600+Number(time[2]??0)*60+Number(time[3]??0);
          if(validAdvanceAfter(seconds))s.advanceAfter=seconds;
        }
        if(/^fade$/i.test(sm)||/fade/.test(ts))s.trans='fade';
        else if(sm==='barWipe'){
          s.trans='wipe';s.transitionDirection=sub==='topToBottom'?(reverse?'up':'down'):(reverse?'left':'right');
        }else if(sm==='barnDoorWipe'){s.trans='split';s.splitOrientation=sub==='horizontal'?'horizontal':'vertical';s.splitDirection=reverse?'in':'out';}
        else if(sm==='ellipseWipe'&&sub==='circle'&&!reverse)s.trans='circle';
        else if(sm==='irisWipe'&&sub==='diamond'&&!reverse)s.trans='diamond';
        else if(sm==='fourBoxWipe'&&sub==='cornersOut'&&!reverse)s.trans='plus';
        else if(sm==='blindsWipe'||sm==='randomBarWipe'){
          s.trans=sm==='blindsWipe'?'blinds':'randomBar';s.patternOrientation=sub==='vertical'?'vertical':'horizontal';
        }else if(sm==='checkerBoardWipe'){s.trans='checker';s.patternOrientation=sub==='down'?'vertical':'horizontal';}
        else if(sm==='dissolve')s.trans='dissolve';
        else if(sm==='fanWipe'&&sub==='centerTop'&&!reverse)s.trans='wedge';
        else if(sm==='pinWheelWipe'&&!reverse){
          const n=Object.entries(WHEEL_ODP).find(([,v])=>v===sub)?.[0],spokes=Number(n);
          if(validWheelSpokes(spokes)){s.trans='wheel';s.wheelSpokes=spokes;}
        }else if(sm==='slideWipe'&&!reverse){
          const d=Object.entries(COVER_ODP).find(([,v])=>v===sub)?.[0];
          if(validCoverDirection(d)){s.trans='cover';s.coverDirection=d;}
          else s.trans='push';
        }else if(/push|slide/i.test(sm)||/move|uncover|roll|stripes|wipe/.test(ts)){
          s.trans='push';
          s.transitionDirection=sub==='fromLeft'?'right':sub==='fromBottom'?'up':sub==='fromTop'?'down':'left';
        }else if(/iris|zoom|clock|star|heart|fan|ellipse/i.test(sm)||/open|close|zoom|dissolve/.test(ts)){
          s.trans='zoom';if(reverse)s.zoomDirection='out';
        }
      }
    }
    // style z content.xml nadpisują te ze styles.xml o tej samej nazwie tylko, gdy brak
    if (isDefault) {
      if (s.family && (!defaults.has(s.family)||d===content)) defaults.set(s.family,s);
      if(s.family&&d===stylesDoc)masterDefaults.set(s.family,s);
    } else {
      const key = s.family + ':' + name;
      if (!styles.has(key) || d === content) styles.set(key, s);
      if(d===stylesDoc)masterStyles.set(key,s);
    }
  }
  const chain = (name: string | null, family: string): St[] => {
    const out: St[] = [], seen = new Set<string>();
    while (name && !seen.has(name)) {
      seen.add(name);
      const key=family+':'+name, fallback=':'+name;
      const style:St|undefined=(inMasterStyles?masterStyles.get(key)??masterStyles.get(fallback):undefined)??styles.get(key)??styles.get(fallback);
      if (!style) break;
      out.push(style);
      name = style.parent ?? null;
    }
    return out.reverse(); // od najogólniejszego
  };
  const merged = (name: string | null, family: string): St => {
    const r: St = { family: '', run: {} };
    for (const s of chain(name, family)) { Object.assign(r.run, s.run); if(s.cellBorders)r.cellBorders={...r.cellBorders,...s.cellBorders};if(s.cellPadding)r.cellPadding={...r.cellPadding,...s.cellPadding}; if(s.insets)r.insets={...r.insets,...s.insets}; if(s.shadow)r.shadow={...r.shadow,...s.shadow}; if(s.lineSpacing!==undefined)r.lineSpacingPt=undefined;if(s.lineSpacingPt!==undefined)r.lineSpacing=undefined; for (const k of ['grad','clip','shadowOn','grow','list','align', 'dir', 'fill', 'fillOn', 'stroke', 'strokeOn', 'strokeW', 'mirror', 'arrow', 'startArrow', 'arrowStyle','arrowStartStyle','verticalText','anchor', 'bg', 'bgPic', 'trans', 'transitionSpeed','transitionDirection','zoomDirection','splitOrientation','splitDirection','patternOrientation','wheelSpokes','coverDirection','advanceAfter','hide', 'hidden', 'rowh', 'colw','noWrap','opacity','fillOpacity','lineOpacity','lineCap','lineJoin','dash','lineSpacing','lineSpacingPt','indentLeft','indentRight','firstLineIndent','spaceBefore','spaceAfter'] as const) if (s[k] !== undefined) (r as any)[k] = s[k]; }
    return r;
  };

  /** Gradient z nazwanej definicji ODF. */
  const gradientNamed = (name: string | undefined): Gradient | undefined => {
    if (!name) return undefined;
    const g = docs.flatMap((d) => Array.from(d.getElementsByTagNameNS(NS.draw, 'gradient'))).find((e) => A(e, NS.draw, 'name') === name); if (!g) return undefined;
    const pct = (k: string, d: number) => { const m = /^(\d+(?:\.\d+)?)%$/.exec(A(g, NS.draw, k) ?? ''); return m ? Number(m[1]) / 100 : d; };
    const dim = (c: string, k: number) => (/^#[0-9a-f]{6}$/i.test(c) ? '#' + [1, 3, 5].map((i) => Math.round(parseInt(c.slice(i, i + 2), 16) * k).toString(16).padStart(2, '0')).join('') : c);
    const own = Array.from(g.children).filter((e) => e.localName === 'gradient-stop').map((e) => ({ at: Number(A(e, NS.svg, 'offset')), color: e.getAttributeNS(LOEXT, 'color-value') ?? '' }));
    const border = Math.min(0.99, pct('border', 0)), style = A(g, NS.draw, 'style') ?? 'linear';
    let stops = own.length > 1 && own.every((s) => s.at >= 0 && s.at <= 1 && /^#/.test(s.color)) ? own : [{ at: 0, color: dim(A(g, NS.draw, 'start-color') ?? '', pct('start-intensity', 1)) }, { at: 1, color: dim(A(g, NS.draw, 'end-color') ?? '', pct('end-intensity', 1)) }];
    if (border) stops = [{ at: 0, color: stops[0].color }, ...stops.map((s) => ({ ...s, at: border + s.at * (1 - border) }))];
    const raw = A(g, NS.draw, 'angle') ?? '0', angle = /deg$/.test(raw) ? parseFloat(raw) : /rad$/.test(raw) ? parseFloat(raw) * 180 / Math.PI : parseFloat(raw) / 10;
    if (style === 'axial') stops = [...stops.map((s) => ({ ...s, at: s.at / 2 })), ...stops.map((s) => ({ ...s, at: 1 - s.at / 2 })).reverse()];
    else if (style !== 'linear') return makeGradient('radial', 0, stops.map((s) => ({ ...s, at: 1 - s.at })).reverse());
    return makeGradient('linear', 90 - (Number.isFinite(angle) ? angle : 0), stops);
  };
  const shadowFrom = (st: St): Shadow | undefined => (st.shadowOn ? shadowOf({ shadow: { dx: 8.5, dy: 8.5, blur: 0, color: '#808080', opacity: 1, ...st.shadow } }) : undefined);

  // rozmiar slajdu
  const deck: Deck = { w: 960, h: 540, slides: [], media: {} };
  const firstPage = pages[0];
  const masters = Array.from((stylesDoc ?? content).getElementsByTagNameNS(NS.style, 'master-page'));
  const masterName = firstPage ? A(firstPage, NS.draw, 'master-page-name') : null;
  const mp = masters.find((m) => A(m, NS.style, 'name') === masterName) ?? masters[0];
  const layoutName = mp && A(mp, NS.style, 'page-layout-name');
  const layout = layoutName && docs.flatMap(d => Array.from(d.getElementsByTagNameNS(NS.style, 'page-layout')))
    .find(el => A(el, NS.style, 'name') === layoutName);
  const plp = (layout && layout.getElementsByTagNameNS(NS.style, 'page-layout-properties')[0])
    || (stylesDoc ?? content).getElementsByTagNameNS(NS.style, 'page-layout-properties')[0];
  const rawWidth = plp ? A(plp, NS.fo, 'page-width') : null, rawHeight = plp ? A(plp, NS.fo, 'page-height') : null;
  if (rawWidth !== null || rawHeight !== null) {
    const pw = toPt(rawWidth), ph = toPt(rawHeight);
    const valid = (v: number | null): v is number => v !== null && Number.isSafeInteger(Math.round(v)) && Math.round(v) > 0;
    if (!valid(pw) || !valid(ph)) throw new Error('Niepoprawne wymiary slajdu ODP.');
    const physical=(value:number,raw:string|null)=>/^-?\d+(?:\.\d{1,3})?cm$/.test(raw??'')&&Math.abs(value-Math.round(value))<=0.015?Math.round(value):value;
    deck.w = physical(pw,rawWidth); deck.h = physical(ph,rawHeight);
  }

  const mediaTypes=new Map<string,string>();
  const manifestXml=await zip.file('META-INF/manifest.xml')?.async('string');
  if(manifestXml){
    const doc=parse(manifestXml),ns='urn:oasis:names:tc:opendocument:xmlns:manifest:1.0';
    if(doc.documentElement.namespaceURI===ns&&doc.documentElement.localName==='manifest')for(const entry of kids(doc.documentElement)){
      if(entry.namespaceURI!==ns||entry.localName!=='file-entry')continue;
      const path=A(entry,ns,'full-path'),mime=A(entry,ns,'media-type');
      if(path&&mime){mediaTypes.set(path,mime.toLowerCase());try{mediaTypes.set(decodeURIComponent(path),mime.toLowerCase());}catch{/* use exact name */}}
    }
  }
  const mediaCache = new Map<string, string>();
  const addMedia = async (path: string): Promise<string | null> => {
    path = path.replace(/^\.\//, '');
    if (!zip.file(path)) {
      try { path = decodeURIComponent(path); } catch { return null; }
    }
    if (mediaCache.has(path)) return mediaCache.get(path)!;
    const known=mimeFromName(path),declared=mediaTypes.get(path);
    const mime=known??(declared&&['image/png','image/jpeg','image/gif','image/bmp','image/webp'].includes(declared)?declared:null), f=zip.file(path);
    if (!mime || !f) return null;
    const id = `m${Object.keys(deck.media).length + 1}`;
    const bytes=await f.async('uint8array');
    if(!bytes.length)return null;
    if(!known){
      const sig=(a:number[],offset=0)=>a.every((v,i)=>bytes[i+offset]===v);
      const matching=mime==='image/png'?sig([137,80,78,71,13,10,26,10]):mime==='image/jpeg'?sig([255,216]):mime==='image/gif'?sig([71,73,70,56]):mime==='image/bmp'?sig([66,77]):sig([82,73,70,70])&&sig([87,69,66,80],8);
      if(!matching)return null;
    }
    deck.media[id] = bytesToDataUri(bytes, mime);
    mediaCache.set(path, id);
    return id;
  };

  // Flat XML presentations (and some ODP producers) provide the picture
  // as base64 binary data instead of a Pictures/ relationship. Recognize
  // only supported raster signatures; never execute or fetch a payload.
  const addInlineMedia = (image: Element): string | null => {
    const binary = kids(image).find(c => c.namespaceURI === NS.office && c.localName === 'binary-data');
    if (!binary) return null;
    const encoded = (binary.textContent ?? '').replace(/[\t\r\n ]/g,'');
    if (!encoded || encoded.length > 64*1024*1024 || !/^[A-Za-z0-9+/]*={0,2}$/.test(encoded)) return null;
    let decoded: string;
    try { decoded = atob(encoded); } catch { return null; }
    const bytes = Uint8Array.from(decoded, c => c.charCodeAt(0));
    if (!imageSize(bytes)) return null;
    const signature = (a:number[], offset=0) => a.every((v,i)=>bytes[i+offset]===v);
    const mime = signature([137,80,78,71,13,10,26,10]) ? 'image/png' :
      signature([255,216]) ? 'image/jpeg' : signature([71,73,70]) ? 'image/gif' :
      signature([66,77]) ? 'image/bmp' : signature([82,73,70,70]) && signature([87,69,66,80],8) ? 'image/webp' : null;
    if (!mime) return null;
    const id = `m${Object.keys(deck.media).length + 1}`;
    deck.media[id] = bytesToDataUri(bytes,mime);
    return id;
  };

  const parasOf = (box: Element, base: Partial<Run>, bulletDefault: boolean, pageNumber = NUM_FIELD): Para[] => {
    const out: Para[] = [];
    const flatText = (n: Node, props: Partial<Run>, runs: Run[]) => {
      // Keep adjacent whitespace and text within the same styled span in one run.
      let last: Run | undefined;
      const append = (t: string) => {
        if (last && last === runs[runs.length - 1]) last.t += t;
        else { last = { ...props, t }; runs.push(last); }
      };
      for (let x = n.firstChild; x; x = x.nextSibling) {
        if (x.nodeType === 3 || x.nodeType===4) { const t = (x.nodeValue ?? '').replace(/[ \t\r\n]+/g, ' '); if (t) append(t); }
        else if (x.nodeType === 1) {
          const e = x as Element;
          if (e.namespaceURI !== NS.text) continue;
          if (e.localName === 's') {
            const count = Number(A(e, NS.text, 'c') ?? '1');
            append(' '.repeat(Number.isSafeInteger(count) && count > 0 && count <= 65536 ? count : 1));
          }
          else if (e.localName === 'tab') runs.push({ t: '\t', ...props });
          else if (e.localName === 'line-break') runs.push({ t: '\n', ...props });
          else if (e.localName === 'page-number') runs.push({ t: pageNumber, ...props });
          else if (e.localName === 'span') flatText(e, { ...props, ...merged(A(e, NS.text, 'style-name'), 'text').run }, runs);
          else if(e.localName==='a')flatText(e,{...props,...merged(A(e,NS.text,'style-name'),'text').run,href:safeSlideHref(A(e,NS.xlink,'href'))},runs);
          else flatText(e, props, runs);
        }
      }
    };
    const listAt=(name:string|null,level:number):{ink?:string;size?:number;none?:boolean;left?:number;hang?:number;char?:string;format?:NumberFormat;start?:number}|undefined=>{
      if(!name)return;
      const source=inMasterStyles?[stylesDoc,content]:[content,stylesDoc];
      for(const doc of source){
        if(!doc)continue;
        const style=Array.from(doc.getElementsByTagNameNS(NS.text,'list-style')).find(el=>A(el,NS.style,'name')===name);
        if(!style)continue;
        const lvl=kids(style).find(el=>el.namespaceURI===NS.text&&['list-level-style-bullet','list-level-style-number'].includes(el.localName)&&Number(A(el,NS.text,'level'))===level+1);
        if(!lvl)return;
        const box=kids(lvl).find(e=>e.localName==='list-level-properties'),align=box&&kids(box).find(e=>e.localName==='list-level-label-alignment');
        const length=(e:Element|undefined,ns:string,k:string)=>{const raw=e&&A(e,ns,k);return raw==='0'?0:toPt(raw??null)??undefined;};
        let place:{left?:number;hang?:number;ink?:string;size?:number}={};
        if(align){const left=length(align,NS.fo,'margin-left'),first=length(align,NS.fo,'text-indent');
          // Starsze wersje programu zapisywały tu stałe wartości, niezależne od wcięcia akapitu.
          if(left!==undefined&&first!==undefined&&!(A(align,NS.fo,'text-indent')==='-0.6cm'&&A(align,NS.fo,'margin-left')===(0.9*(level+1)).toFixed(2)+'cm'))place={left,hang:-first};
        }else if(box){const before=length(box,NS.text,'space-before')??0,width=length(box,NS.text,'min-label-width');if(width!==undefined)place={left:before+width,hang:width};}
        const markFont=kids(lvl).find(e=>e.localName==='text-properties');
        const ink=markFont&&A(markFont,NS.style,'use-window-font-color')!=='true'?A(markFont,NS.fo,'color'):null,size=/^(\d+(?:\.\d+)?)%$/.exec(markFont&&A(markFont,NS.fo,'font-size')||'');
        if(ink&&/^#[0-9a-f]{6}$/i.test(ink))place.ink=ink.toLowerCase();
        if(size&&Number(size[1])!==100)place.size=Number(size[1])/100;
        if(lvl.localName==='list-level-style-bullet')return {...place,char:safeBulletChar(plainBullet(A(lvl,NS.text,'bullet-char'),markFont&&(A(markFont,NS.fo,'font-family')??A(markFont,NS.style,'font-name'))))};
        if(!A(lvl,NS.style,'num-format'))return {none:true};
        const glyph=A(lvl,NS.style,'num-format'),suffix=A(lvl,NS.style,'num-suffix')??'.';
        const base=glyph==='1'?'arabic':glyph==='a'?'alphaLc':glyph==='A'?'alphaUc':glyph==='i'?'romanLc':glyph==='I'?'romanUc':undefined;
        const format=base&&(suffix==='.'||suffix===')')?base+(suffix===')'?'ParenR':'Period'):undefined;
        const rawStart=A(lvl,NS.text,'start-value'),start=rawStart&&/^\d+$/.test(rawStart)?Number(rawStart):undefined;
        return {...place,...(validNumberFormat(format)?{format,...(validNumberStart(start)?{start}:{})}:{})};
      }
    };
    const para = (p: Element, listed: boolean,level:number,style:string|null,itemStart?:number) => {
      const sn = A(p, NS.text, 'style-name');
      const ms = merged(sn, 'paragraph');
      const runs: Run[] = [];
      const defaultParagraph=defaultOf('paragraph');
      const effective={...defaultParagraph?.run,...base,...ms.run};
      flatText(p, effective, runs);
      if(!runs.length){
        const span=Array.from(p.getElementsByTagNameNS(NS.text,'span'))[0];
        const inherited=span?merged(A(span,NS.text,'style-name'),'text').run:{};
        if(Object.keys(effective).length||Object.keys(inherited).length)runs.push({...effective,...inherited,t:''});
      }
      const al = ms.align ?? defaultParagraph?.align;
      const dir=ms.dir??defaultParagraph?.dir;
      const lineSpacing=ms.lineSpacing??(ms.lineSpacingPt===undefined?defaultParagraph?.lineSpacing:undefined),lineSpacingPt=ms.lineSpacingPt??(ms.lineSpacing===undefined?defaultParagraph?.lineSpacingPt:undefined),before=ms.spaceBefore??defaultParagraph?.spaceBefore,after=ms.spaceAfter??defaultParagraph?.spaceAfter;
      const info=listed?listAt(style,level):undefined,bullet=listed&&!info?.none,bulletChar=info?.char;
      let left=ms.indentLeft??defaultParagraph?.indentLeft,right=ms.indentRight??defaultParagraph?.indentRight,first=ms.firstLineIndent??defaultParagraph?.firstLineIndent;
      if(bullet&&info?.left!==undefined&&!left&&!first){
        // Wcięcie listy; zwykłe (27 pt na poziom) zostaje domyślne.
        const usual=(n:number,d:number)=>Math.abs(n-d)<0.06?undefined:Math.round(n*100)/100,at=usual(info.left,27*(level+1)),hang=usual(-(info.hang??0),-27);
        first=hang;if(dir==='rtl'){right=at;left=undefined;}else{left=at;right=right||undefined;}
      }
      out.push({ runs,...(dir?{dir}:{}),...(bullet&&validBulletLevel(level)&&level>0?{bulletLevel:level}:{}),...(bulletChar&&bulletChar!=='•'?{bulletChar}:{}),...(bullet&&info?.ink&&info.ink!==((runs.find(r=>r.t)??runs[0])?.color??'#000000')?{markColor:info.ink}:{}),...(bullet&&validMarkSize(info?.size)?{markSize:info.size}:{}),...(info?.format?{numberFormat:info.format,...(validNumberStart(itemStart)?{numberStart:itemStart}:{})}:{}),...(validIndent(left)?{indentLeft:left}:{}),...(validIndent(right)?{indentRight:right}:{}),...(validIndent(first)?{firstLineIndent:first}:{}),...(validFixedLineSpacing(lineSpacingPt)?{lineSpacingPt}:validLineSpacing(lineSpacing)?{lineSpacing}:{}),...(validParagraphSpace(before)?{spaceBefore:before}:{}),...(validParagraphSpace(after)?{spaceAfter:after}:{}), align: al==='center'?'center':al==='justify'?'justify':al==='right'||(al==='end'&&dir!=='rtl')||((al==='start'||!al)&&dir==='rtl')?'right':undefined, bullet: bullet || undefined });
    };
    const walk = (el: Element, bullet: boolean,level=-1,style:string|null=null,itemStart?:number) => {
      for (const c of kids(el)) {
        if (c.namespaceURI !== NS.text) continue;
        if (c.localName === 'p' || c.localName === 'h') para(c, bullet,level,style,itemStart);
        else if (c.localName === 'list'){
          const list=A(c,NS.text,'style-name')??style;
          const depth=Math.min(8,level+1);
          let at=listAt(list,depth)?.start??1;
          const priorAtDepth=out.filter(p=>p.bullet&&p.numberFormat&&((p.bulletLevel??0)===depth)),previous=priorAtDepth[priorAtDepth.length-1];
          // Continued lists without an explicit start use the preceding sequence.
          if(A(c,NS.text,'continue-numbering')==='true'&&previous){
            const prior=paragraphNumbers(out);const i=out.lastIndexOf(previous);if(prior[i]!==undefined)at=Math.min(32767,prior[i]!+1);
          }
          for(const li of kids(c))if(li.namespaceURI===NS.text&&(li.localName==='list-item'||li.localName==='list-header')){
            const raw=A(li,NS.text,'start-value'),start=raw&&/^\d+$/.test(raw)?Number(raw):undefined;
            if(validNumberStart(start))at=start;
            walk(li,li.localName!=='list-header',depth,list,at);
            if(li.localName==='list-item')at=Math.min(32767,at+1);
          }
        }else if(c.localName==='section')walk(c,bullet,level,style,itemStart);
        else if(c.localName==='list-item'||c.localName==='list-header')walk(c,bullet,level,style,itemStart);
      }
    };
    walk(box, bulletDefault);
    return out;
  };

  // A native draw:z-index takes precedence over serialization order. Sort
  // sibling drawing nodes only; an entire group remains one stacking unit.
  const drawingOrder = (parent: Element): Element[] => {
    const nodes=kids(parent).filter(node=>node.namespaceURI===NS.draw);
    const rank=(node:Element) => {
      const direct=A(node,NS.draw,'z-index');
      const linked=direct===null&&node.localName==='a'?kids(node).filter(c=>c.namespaceURI===NS.draw):[];
      const raw=direct??(linked.length===1?A(linked[0],NS.draw,'z-index'):null), value=Number(raw);
      return raw!==null&&/^\d+$/.test(raw)&&Number.isSafeInteger(value)?value:null;
    };
    // Unranked nodes retain their serialization slots, including legacy OBP
    // groups with global child indices but no index on the group itself.
    const indexed=nodes.filter(node=>rank(node)!==null).sort((a,b)=>rank(a)!-rank(b)!);
    let i=0;
    return nodes.map(node=>rank(node)===null?node:indexed[i++]);
  };

  const tied: { line: El; which: 'from' | 'to'; id: string }[] = [];
  const noteEnds = (node: Element, line: El, reverse = false) => {
    for (const [which, tag, far] of [['from', 'start', reverse], ['to', 'end', !reverse]] as const) {
      const id = A(node, NS.draw, `${tag}-shape`) ?? node.getAttributeNS(NS_OBP, which); if (id) tied.push({ line, which: far ? 'to' : 'from', id });
    }
  };
  const handle = async (node: Element, els: El[], remember?: (node:Element, el:El)=>void, dx = 0, dy = 0) => {
      const ln = node.localName;
      if (node.namespaceURI !== NS.draw) return;
      const name=safeObjectName(A(node,NS.draw,'name'));
      const namedObject=name?{name}:{};
      const paintProps=(st:St)=>{
        const {fillOpacity,lineOpacity,lineCap,lineJoin}=st;
        return {...(validImageOpacity(fillOpacity)&&fillOpacity<1?{fillOpacity}:{}),...(validImageOpacity(lineOpacity)&&lineOpacity<1?{lineOpacity}:{}),...(validLineCap(lineCap)?{lineCap}:{}),...(validLineJoin(lineJoin)?{lineJoin}:{})};
      };
      const description = kids(node).find(c => c.namespaceURI === NS.svg && c.localName === 'desc')?.textContent?.trim()
        || kids(node).find(c => c.namespaceURI === NS.svg && c.localName === 'title')?.textContent?.trim() || undefined;
      const transform = A(node, NS.draw, 'transform')?.trim() ?? '';
      // Impress writes a double reflection as a half-turn around the local origin.
      const rotation = /^rotate\s*\(\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*\)\s*(?=translate)/.exec(transform);
      const halfTurn = rotation && Math.abs(Math.abs(Number(rotation[1])) - Math.PI) < 1e-6 &&
        !['g','a'].includes(ln);
      const simpleRotation=rotation&&['frame','custom-shape','rect','ellipse','circle','path','polygon','polyline'].includes(ln)&&Number.isFinite(Number(rotation[1]));
      const offset = /^translate\s*\(\s*([^,\s)]+)(?:[,\s]+([^,\s)]+))?\s*\)$/.exec((halfTurn||simpleRotation)&&rotation ? transform.slice(rotation[0].length) : transform);
      let reversed = false, rotationAngle:number|undefined;
      if (offset) {
        const shift = (v:string) => !v || v === '0' ? 0 : toPt(v);
        const tx = shift(offset[1]), ty = shift(offset[2]);
        if (tx === null || ty === null || !Number.isFinite(dx + tx) || !Number.isFinite(dy + ty))
          throw new Error('Niepoprawne przesunięcie obiektu ODP.');
        dx += tx; dy += ty; reversed = !!halfTurn;
        if(simpleRotation&&!halfTurn&&rotation)rotationAngle=normalizeRotation(-Number(rotation[1])*180/Math.PI);
      } else if (/^translate\s*\(/.test(transform) && !/\)\s+\w+\s*\(/.test(transform)) {
        throw new Error('Niepoprawne przesunięcie obiektu ODP.');
      } else if (transform && ['g','a','line','connector','frame','custom-shape','rect','ellipse','circle','path','polygon','polyline'].includes(ln)) {
        // The current model cannot faithfully retain arbitrary affine transforms.
        // Do not open an apparently untransformed shape that would overwrite its geometry on save.
        throw new Error('Nieobsługiwana transformacja obiektu ODP.');
      }
      if (ln === 'g' || ln === 'a') {
        const start = els.length;
        for (const c of drawingOrder(node)) {
          const index = els.length;
          await handle(c, els, remember, dx, dy);
          if (els.length > index) remember?.(c, els[els.length - 1]);
        }
        if(ln==='a'){const href=safeSlideHref(A(node,NS.xlink,'href'));if(href)for(const child of els.slice(start))child.href??=href;}
        if (ln === 'g' && els.length > start + 1) {
          const group = newId();
          for (const child of els.slice(start)) child.grp = group;
        }
        return;
      }
      if (ln === 'line' || ln === 'connector') {
        const raw = ['x1','y1','x2','y2'].map(key=>A(node,NS.svg,key));
        let [x1,y1,x2,y2] = raw.map(v=>v?.trim()==='0'?0:toPt(v));
        if (raw.some((v,i)=>v!==null && [x1,y1,x2,y2][i]===null))
          throw new Error('Niepoprawna geometria linii ODP.');
        if (x1 === null || y1 === null || x2 === null || y2 === null) return;
        if(reversed){x1=-x1;y1=-y1;x2=-x2;y2=-y2;}
        if (![dx+Math.min(x1,x2),dy+Math.min(y1,y2),Math.abs(x2-x1),Math.abs(y2-y1)].every(Number.isFinite))
          throw new Error('Niepoprawna geometria linii ODP.');
        const named = merged(A(node, NS.draw, 'style-name'), 'graphic');
        const def = defaultOf('graphic');
        const lst = { ...def, ...named, run: named.run };
        const reverse = !!lst.startArrow && !lst.arrow;
        const arrowStyle=reverse?lst.arrowStartStyle:lst.arrowStyle;
        const lineShade = shadowFrom(lst);
        els.push({ id: newId(), type: lst.arrow || reverse ? 'arrow' : 'line', ...(lineShade ? { shadow: lineShade } : {}), ...namedObject, ...paintProps(lst), ...(lst.dash==='dash'||lst.dash==='dot'?{dash:lst.dash}:{}), doubleArrow:!!lst.arrow&&!!lst.startArrow||undefined, ...(arrowStyle&&arrowStyle!=='triangle'?{arrowStyle}:{}), ...(lst.arrow&&lst.startArrow&&lst.arrowStartStyle&&lst.arrowStartStyle!==(arrowStyle??'triangle')?{arrowStartStyle:lst.arrowStartStyle}:{}), alt: description, x: dx + Math.min(x1, x2), y: dy + Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), line: lst.stroke ?? '#333333', lineW: lst.strokeOn === false ? 0 : lst.strokeW ?? 1, fh: (x2 < x1) !== reverse || undefined, fv: (y2 < y1) !== reverse || undefined });
        const made = els[els.length - 1], kind = ln === 'connector' ? A(node, NS.draw, 'type') ?? 'standard' : 'line';
        if (kind === 'standard' || kind === 'curve') {
          const conn = connectorFromPath(A(node, NS.svg, 'd') ?? '');
          if (conn) { const shape = { ...conn, ...(kind === 'curve' ? { curved: true } : {}) }; made.conn = reverse ? reverseConnector(shape) : shape; }
        }
        noteEnds(node, made, reverse);
        return;
      }
      if (!['frame', 'custom-shape', 'rect', 'ellipse', 'circle', 'path', 'polygon', 'polyline'].includes(ln)) return;
      const rawGeometry = ['x','y','width','height'].map(key => A(node,NS.svg,key));
      let [x,y,w,h] = rawGeometry.map(v => v?.trim() === '0' ? 0 : toPt(v));
      if (rawGeometry.some((v,i)=>v!==null && [x,y,w,h][i]===null))
        throw new Error('Niepoprawna geometria obiektu ODP.');
      // SVG-style circle and ellipse producers can specify centre and radii
      // rather than the bounding-box attributes used by Impress.
      if ((ln === 'circle' || ln === 'ellipse') && w === null && h === null) {
        const radiusKeys = ln === 'circle' ? ['r','r'] : ['rx','ry'];
        const raw = ['cx','cy',...radiusKeys].map(key => A(node,NS.svg,key));
        if (raw[2] !== null || raw[3] !== null) {
          const [cx,cy,rx,ry] = raw.map(v => v?.trim() === '0' ? 0 : toPt(v));
          if (raw.some((v,i)=>v!==null && [cx,cy,rx,ry][i]===null) || rx === null || ry === null ||
              rx < 0 || ry < 0 || ![2*rx,2*ry,(cx??0)-rx,(cy??0)-ry].every(Number.isFinite))
            throw new Error('Niepoprawna geometria obiektu ODP.');
          x=(cx??0)-rx; y=(cy??0)-ry; w=2*rx; h=2*ry;
        }
      }
      if (w === null || h === null) return;
      if (!Number.isFinite(dx+(x??0)-(reversed?w:0)) || !Number.isFinite(dy+(y??0)-(reversed?h:0)))
        throw new Error('Niepoprawna geometria obiektu ODP.');
      if(w<0||h<0)throw new Error('Niepoprawne wymiary obiektu ODP.');
      const pst = merged(A(node, NS.presentation, 'style-name'), 'presentation');
      const graphic = merged(A(node, NS.draw, 'style-name'), 'graphic');
      const def = defaultOf('graphic');
      // Graphic-family defaults supply the inherited typeface and size of
      // drawing text. A paragraph-family default and then explicit shape
      // styles can override them; do not throw the graphic defaults away.
      const gst = { ...def, ...pst, ...graphic, run: { ...def?.run, ...defaultOf('paragraph')?.run, ...pst.run, ...graphic.run } };
      const base: Partial<Run> = gst.run;
      const anchor = (gst.anchor ?? pst.anchor) as El['anchor'] | undefined;
      const insets=customTextInsets({...def?.insets,...pst.insets,...graphic.insets});
      const pos = { x: dx + (x ?? 0) - (reversed ? w : 0), y: dy + (y ?? 0) - (reversed ? h : 0), w, h };
      if(rotationAngle!==undefined){
        const a=rotationAngle*Math.PI/180,c=Math.cos(a),q=Math.sin(a),cx=(x??0)+w/2,cy=(y??0)+h/2;
        pos.x=dx+c*cx-q*cy-w/2;pos.y=dy+q*cx+c*cy-h/2;
        if(!Number.isFinite(pos.x)||!Number.isFinite(pos.y))throw new Error('Niepoprawna geometria obróconego obiektu ODP.');
      }
      const rotationProps=rotationAngle!==undefined?{rotation:rotationAngle}:{};
      if (ln === 'frame') {
        const images = kids(node).filter(c => c.namespaceURI === NS.draw && c.localName === 'image');
        const tb = kids(node).find((c) => c.namespaceURI === NS.draw && c.localName === 'text-box');
        const tbl = kids(node).find((c) => c.namespaceURI === NS.table && c.localName === 'table');
        // Impress embeds a fallback picture alongside its editable table.
        const hasTable = tbl && tbl.getElementsByTagNameNS(NS.table,'table-row').length > 0;
        // A frame may contain alternative renderings; retain editable text
        // instead of an image preview when the text box has real content.
        const textParas = tb ? parasOf(tb, base, false) : undefined;
        const hasText = textParas?.some(p => p.runs.some(run => run.t.trim()));
        const plug = kids(node).find((c) => c.namespaceURI === NS.draw && c.localName === 'plugin'), src = (plug && A(plug, NS.xlink, 'href') || '').replace(/^\.\//, '');
        let av: El['av'];
        if (plug && src) {
          const t = avType(src), f = zip.file(src) ?? zip.file(src.replace(/^vnd\.sun\.star\.Package:/, '')), param = (n: string) => kids(plug).some((c) => c.localName === 'param' && A(c, NS.draw, 'name') === n && A(c, NS.draw, 'value') === 'true') || undefined;
          const extra = { ...(param('Loop') ? { loop: true } : {}), ...(param('Mute') ? { mute: true } : {}) };
          if (f && t) { const m = 'm' + newId(), data = await f.async('uint8array'); if (data.length <= MAX_AV) { deck.media[m] = avUri(data, t.mime); av = { kind: t.kind, media: m, ...extra }; } }
          else if (safeAvUrl(src)) av = { kind: t?.kind ?? 'video', url: safeAvUrl(src), ...extra };
        }
        // Wykres z danymi ma pierwszeństwo przed swoim obrazkiem.
        const embedded = kids(node).find((c) => c.namespaceURI === NS.draw && c.localName === 'object'), objectPath = (embedded && A(embedded, NS.xlink, 'href') || '').replace(/^\.\//, '').replace(/\/$/, '');
        const charted = objectPath && !hasText && !hasTable ? await readOdfObject(zip, objectPath) : undefined;
        if (charted) {
          const key = 'o' + newId(); (deck.odf ??= {})[key] = charted.keep;
          els.push({ id: newId(), type: 'chart', ...pos, ...namedObject, ch: charted.ch, ...(charted.paint ? { chLook: charted.paint } : {}), alt: description ?? '', odf: key }); return;
        }
        const look = shadowFrom(gst), effects = look ? { shadow: look } : {};
        let emptyEmbeddedImage=false;
        for (const img of hasTable || hasText ? [] : images) {
          const href = A(img, NS.xlink, 'href');
          const id = (href && !href.startsWith('http') ? await addMedia(href) : null) ?? addInlineMedia(img);
          if (!id) {
            if(href && !href.startsWith('http')){
              let path=href.replace(/^\.\//,'');
              if(!zip.file(path)){try{path=decodeURIComponent(path);}catch{/* invalid URL encoding */}}
              const f=zip.file(path);
              if(f&&mimeFromName(path)&&!(await f.async('uint8array')).length)emptyEmbeddedImage=true;
            }
            continue;
          }
          // The frame's own description is the alternative text; a short title is only a fallback.
          const alt = description ?? '';
          const mirror=gst.mirror?.trim().split(/\s+/)??[];
          const horizontal=mirror.includes('horizontal')||
            mirror.includes(deck.slides.length%2===0?'horizontal-on-odd':'horizontal-on-even');
          const clip = /^rect\(\s*([^)]+)\)$/.exec(gst.clip ?? '')?.[1].split(/[\s,]+/).map((v) => (v === '0' || v === 'auto' ? 0 : toPt(v)));
          let crop: El['crop'];
          if (clip?.length === 4 && clip.every((v) => v !== null) && clip.some(Boolean)) {
            const file = dataUriToBytes(deck.media[id]), full = file && imagePoints(file.bytes);
            if (full) { const near = (v: number) => Math.round(v * 1e5) / 1e5, c = { top: near(clip[0]! / full.h), right: near(clip[1]! / full.w), bottom: near(clip[2]! / full.h), left: near(clip[3]! / full.w) }; if (validImageCrop(c)) crop = c; }
          }
          els.push({ id: newId(), type: 'image', ...pos, ...effects, ...(crop ? { crop } : {}), ...(av ? { av } : {}), ...rotationProps, ...namedObject, ...paintProps(gst), img: id, alt,...(gst.dash==='dash'||gst.dash==='dot'?{dash:gst.dash}:{}),...(validImageOpacity(gst.opacity)&&gst.opacity<1?{opacity:gst.opacity}:{}),
            fh:horizontal!==reversed||undefined,fv:mirror.includes('vertical')!==reversed||undefined,
            line:gst.strokeOn?gst.stroke??'#000000':undefined,lineW:gst.strokeOn?gst.strokeW??1:undefined });
          return;
        }
        if (av) { const img = 'm' + newId(); deck.media[img] = NO_POSTER; els.push({ id: newId(), type: 'image', ...pos, av, ...namedObject, img }); return; }
        // A native embedded object without an image fallback cannot be represented
        // by the current slide model. Stop rather than silently drop it on save.
        const object = kids(node).find(c => c.namespaceURI === NS.draw && (c.localName === 'object' || c.localName === 'object-ole'));
        if (object && !tb && !tbl) throw new Error('Nieobsługiwany osadzony obiekt ODP bez obrazu podglądu.');
        if(emptyEmbeddedImage&&!tb&&!tbl)throw new Error('Uszkodzony obraz ODP: pusty plik osadzony.');
        if(images.length&&!tb&&!tbl)throw new Error('Nie można odczytać obrazu ODP: brak obsługiwanego osadzonego pliku.');
        if (tb) {
          const paras = textParas!;
          if (!A(node, NS.presentation, 'class') || description || paras.some((p) => p.runs.some((r) => r.t.trim())) || gst.fillOn || gst.strokeOn) {
            const grad = gst.fillOn ? gradientNamed(gst.grad) : undefined;
            els.push({ id: newId(), type: 'text', ...pos, ...effects, ...(grad ? { grad } : {}), ...(gst.grow && A(node, NS.draw, 'style-name') ? { fitH: pos.h } : {}), ...rotationProps, ...(gst.verticalText?{verticalText:true}:{}), ...namedObject, ...paintProps(gst), paras, ...(insets?{insets}:{}), ...(gst.noWrap?{noWrap:true}:{}), ...(gst.dash==='dash'||gst.dash==='dot'?{dash:gst.dash}:{}), alt: description, fill: gst.fillOn ? grad?.base ?? gst.fill : undefined, line: gst.strokeOn ? gst.stroke ?? '#000000' : undefined, lineW: gst.strokeW, anchor: anchor ?? (A(node, NS.presentation, 'class') === 'title' ? 'middle' : 'top') });
          }
        } else if (tbl) {
          if(rotationAngle!==undefined)throw new Error('Nieobsługiwany obrót tabeli ODP.');
          // A slide table only stores plain cell text, not nested table structures.
          if (tbl.getElementsByTagNameNS(NS.table,'table').length)
            throw new Error('Nieobsługiwana zagnieżdżona tabela ODP.');
          const expand = (nodes: Element[], axis: 'rows' | 'columns', limit: number) => {
            const out: Element[] = [];
            for (const node of nodes) {
              const raw = A(node, NS.table, 'number-' + axis + '-repeated') ?? '1';
              const repeat = Number(raw);
              if (!/^\+?\d+$/.test(raw.trim()) || !Number.isSafeInteger(repeat) || repeat < 1)
                throw new Error('Niepoprawna liczba powtórzeń tabeli ODP.');
              if (out.length + repeat > limit) throw new Error('Zbyt duża tabela na slajdzie.');
              for (let i = 0; i < repeat; i++) out.push(node);
            }
            return out;
          };
          const owned = (tag:string) => Array.from(tbl.getElementsByTagNameNS(NS.table,tag)).filter(node => {
            let parent = node.parentElement;
            while (parent && !(parent.namespaceURI === NS.table && parent.localName === 'table')) parent = parent.parentElement;
            return parent === tbl;
          });
          const rowsT = expand(owned('table-row'), 'rows', 4096);
          if (!rowsT.length) throw new Error('Uszkodzona tabela ODP: brak wierszy.');
          const maxColumns = Math.min(4096, Math.floor(1000000 / Math.max(1, rowsT.length)));
          const columns = expand(owned('table-column'), 'columns', maxColumns);
          const rawStyles:Record<string,TableCellStyle>={},sharedStyles=new Map<string,TableCellStyle>();
          const cells: string[][] = rowsT.map((row,ri) => expand(kids(row).filter(c => c.namespaceURI === NS.table && (c.localName === 'table-cell' || c.localName === 'covered-table-cell')), 'columns', maxColumns).map((cell,ci) => {
            if(cell.localName==='covered-table-cell')return '';
            const sn=A(cell,NS.table,'style-name')||A(row,NS.table,'default-cell-style-name')||(columns[ci]&&A(columns[ci],NS.table,'default-cell-style-name'))||null;
            const st=merged(sn,'table-cell');
            const paragraphs=parasOf(cell,{...base,...st.run},false),r0=paragraphs[0]?.runs[0]??st.run;
            const anchor=st.anchor;
            const paraAlign=paragraphs[0]?.align??(st.align==='center'?'center':st.align==='right'||st.align==='end'?'right':st.align==='justify'?'justify':st.align==='left'||st.align==='start'?'left':undefined);
            const spanOf=(k:string)=>{const v=Number(A(cell,NS.table,k)||1);return Number.isInteger(v)&&v>=1&&v<=4096?v:1;},span:[number,number]=[spanOf('number-rows-spanned'),spanOf('number-columns-spanned')];
            const rawStyle:TableCellStyle={...(span[0]*span[1]>1?{span}:{}),fill:st.fillOn===false?'transparent':st.fillOn?st.fill:undefined,color:r0?.color,size:r0?.size,font:r0?.font,b:r0?.b,i:r0?.i,u:r0?.u,strike:r0?.strike,align:paraAlign,
              anchor:anchor==='top'||anchor==='middle'||anchor==='bottom'?anchor:undefined,borders:st.cellBorders,padding:st.cellPadding};
            const styleKey=JSON.stringify(rawStyle);let shared=sharedStyles.get(styleKey);
            if(!shared){if(sharedStyles.size>=100000)throw new Error('Zbyt wiele różnych formatów komórek tabeli ODP.');shared=rawStyle;sharedStyles.set(styleKey,shared);}
            rawStyles[`${ri}:${ci}`]=shared;
            if(paragraphs.length)return paragraphs.map(p=>p.runs.map(r=>r.t).join('')).join('\n');
            const type=A(cell,NS.office,'value-type'),value=type==='string'?'string-value':type==='date'?'date-value':type==='time'?'time-value':type==='boolean'?'boolean-value':['float','currency','percentage'].includes(type??'')?'value':null;
            return value?A(cell,NS.office,value)??'':'';
          }));
          const nc = Math.max(columns.length, ...cells.map((r) => r.length));
          if (!nc) throw new Error('Uszkodzona tabela ODP: brak kolumn.');
          cells.forEach((r) => { while (r.length < nc) r.push(''); });
          const first = rowsT[0] ? kids(rowsT[0]).find((c) => c.namespaceURI === NS.table && c.localName === 'table-cell') : undefined;
          const headerFlag = A(tbl, NS.table, 'use-first-row-styles');
          const style = first && (A(first, NS.table, 'style-name') ||
            A(rowsT[0], NS.table, 'default-cell-style-name') ||
            (columns[0] && A(columns[0], NS.table, 'default-cell-style-name')));
          const fst = style ? merged(style, 'table-cell') : null;
          const firstRun = first && parasOf(first, fst?.run ?? {}, false)[0]?.runs[0];
          const hdr = headerFlag == null
            ? !!owned('table-header-rows').length || !!(fst?.fillOn && fst.fill && fst.fill !== '#ffffff')
            : headerFlag === 'true' || headerFlag === '1';
          const positiveExtent = (v: string | null): number => {
            const n = toPt(v);
            return n !== null && Number.isFinite(n) && n > 0 ? n : 0;
          };
          const widths = columns.map((c) => positiveExtent(merged(A(c, NS.table, 'style-name'), 'table-column').colw ?? null));
          while (widths.length < nc) widths.push(0);
          const sum = widths.reduce((a2, b2) => a2 + b2, 0);
          const heights = rowsT.map(r => positiveExtent(merged(A(r, NS.table, 'style-name'), 'table-row').rowh ?? null));
          const totalHeight = heights.reduce((a,b) => a+b, 0);
          const shares = (values: number[], total: number, extent: number) => {
            const missing = values.filter(v => v <= 0).length;
            const fallback = missing && extent > total ? (extent - total) / missing : total / Math.max(1, values.length - missing);
            return values.map(v => (v > 0 ? v : fallback) / (total + missing * fallback));
          };
          const rowH = totalHeight > 0 ? shares(heights,totalHeight,h) : undefined;
          const colW = widths.length === nc && sum > 0 ? shares(widths,sum,w) : Array(nc).fill(1 / nc);
          const alt = kids(node).find(c=>c.namespaceURI===NS.svg && c.localName==='desc')?.textContent?.trim() || kids(node).find(c=>c.namespaceURI===NS.svg && c.localName==='title')?.textContent?.trim() || undefined;
          if(cells.length){
            const table:El={ id: newId(), type: 'table', ...pos, ...namedObject, cells, colW, rowH, alt, fs: firstRun?.size ?? fst?.run?.size ?? 18, hdr, fill: fst?.fillOn ? fst.fill : '#2b6cb0', line: fst?.stroke ?? '#999999', lineW: fst?.strokeOn === false ? 0 : fst?.strokeW ?? 1 };
            for(const [key,value] of Object.entries(rawStyles)){
              const style=compactTableCellStyle(table,Number(key.split(':')[0]),value);if(style)(table.cellStyles??={})[key]=style;
            }
            els.push(table);
          }
        }
        return;
      }
      const enhanced = kids(node).find(c => c.namespaceURI === NS.draw && c.localName === 'enhanced-geometry');
      const described = /^(bent|curved) ([2-5]) ([01]) ([01]) ([01])((?: -?\d+(?:\.\d+)?)*)$/.exec(node.getAttributeNS(NS_OBP, 'connector') ?? '');
      const shade = shadowFrom(gst), shadowProps = shade ? { shadow: shade } : {};
      if (ln === 'path' && described) {
        const adj = described[6].trim() ? described[6].trim().split(' ').map(Number) : [], conn = { ...(described[1] === 'curved' ? { curved: true } : {}), n: Number(described[2]), adj, ...(described[3] === '1' ? { vert: true } : {}) };
        if (connectorOf({ type: 'line', conn })) {
          const start = gst.arrowStartStyle;
          els.push({ id: newId(), type: gst.arrow ? 'arrow' : 'line', conn, ...pos, ...shadowProps, ...namedObject, ...paintProps(gst), ...(gst.dash==='dash'||gst.dash==='dot'?{dash:gst.dash}:{}), ...(gst.arrow&&gst.startArrow?{doubleArrow:true}:{}), ...(gst.arrow&&gst.arrowStyle&&gst.arrowStyle!=='triangle'?{arrowStyle:gst.arrowStyle}:{}), ...(gst.arrow&&gst.startArrow&&start&&start!==(gst.arrowStyle??'triangle')?{arrowStartStyle:start}:{}), alt: description, line: gst.stroke ?? '#333333', lineW: gst.strokeOn === false ? 0 : gst.strokeW ?? 1, fh: described[4] === '1' || undefined, fv: described[5] === '1' || undefined });
          noteEnds(node, els[els.length - 1]);
          return;
        }
      }
      // Linie i wielokąty rysowane ręcznie: ścieżka w polu obiektu.
      const points = ln === 'polygon' || ln === 'polyline' ? (A(node, NS.draw, 'points') ?? '').trim().split(/[\s,]+/).join(' ') : '';
      const drawn = ln === 'path' || points ? fromSvgPath(points ? `M${points}${ln === 'polygon' ? ' Z' : ''}` : A(node, NS.svg, 'd') ?? '', A(node, NS.svg, 'viewBox') ?? '') : undefined;
      if (/^(path|polygon|polyline)$/.test(ln) && !drawn) return;
      const rawType = enhanced ? A(enhanced, NS.draw, 'type') ?? '' : '', modifiers = enhanced ? A(enhanced, NS.draw, 'modifiers') : null;
      const savedPrst = enhanced?.getAttributeNS(NS_OBP, 'prst'), savedAv = enhanced?.getAttributeNS(NS_OBP, 'av');
      const preset = savedPrst && /^[A-Za-z]\w*$/.test(savedPrst) ? odfPreset('ooxml-' + savedPrst, savedAv ?? null) : odfPreset(rawType, modifiers);
      const ODF_BASIC: Record<string, string> = { parallelogram: 'parallelogram', rtTriangle: 'right-triangle', hexagon: 'hexagon', pentagon: 'pentagon', trapezoid: 'trapezoid', star5: 'star5', octagon: 'octagon', chevron: 'chevron', triangle: 'isosceles-triangle', diamond: 'diamond', rightArrow: 'right-arrow', leftArrow: 'left-arrow', downArrow: 'down-arrow', upArrow: 'up-arrow', ellipse: 'ellipse', roundRect: 'round-rectangle', rect: 'rectangle' };
      const basic = preset?.prst ? ODF_BASIC[preset.prst] : undefined;
      const geo = ln === 'ellipse' || ln === 'circle' ? 'ellipse' : ln === 'rect' && (toPt(A(node, NS.draw, 'corner-radius')) ?? 0) > 0 ? 'round-rectangle' : enhanced ? basic ?? rawType : 'rectangle';
      const type: ElType = geo==='parallelogram'?'parallelogram':geo==='right-triangle'?'rightTriangle':geo==='hexagon'?'hexagon':geo==='pentagon'||geo==='regular-pentagon'?'pentagon':geo==='trapezoid'?'trapezoid':geo==='star5'||geo==='star-5'?'star5':geo==='octagon'?'octagon':geo==='chevron'?'chevron':geo === 'isosceles-triangle' ? 'triangle' : geo === 'diamond' ? 'diamond' : (geo === 'right-arrow'||geo==='left-arrow') ? 'rightArrow' : (geo==='down-arrow'||geo==='up-arrow')?'downArrow': geo === 'ellipse' ? 'ellipse' : geo === 'round-rectangle' ? 'roundRect' : 'rect';
      const flipX=enhanced&&/^(true|1)$/.test(A(enhanced,NS.draw,'mirror-horizontal')??'');
      const flipY=enhanced&&/^(true|1)$/.test(A(enhanced,NS.draw,'mirror-vertical')??'');
      const odfPath = enhanced && A(enhanced, NS.draw, 'enhanced-path'), odfBox = enhanced && A(enhanced, NS.svg, 'viewBox') || '';
      const equations = new Map(Array.from(enhanced?.getElementsByTagNameNS(NS.draw, 'equation') ?? [], (e): [string, string] => [A(e, NS.draw, 'name') ?? '', A(e, NS.draw, 'formula') ?? '']));
      const knownShape = type !== 'rect' || geo === 'rectangle', extraGeom = knownShape || !preset?.prst ? undefined : preset;
      const freeform = drawn ?? (!knownShape && !extraGeom && odfPath ? fromOdf(odfPath, odfBox) ?? evaluateOdfPath(odfPath, odfBox, modifiers ?? '', equations, w * 2540 / 72, h * 2540 / 72) : undefined);
      // Zaokrąglenie i inne regulacje kształtów podstawowych.
      const round = type === 'roundRect' ? (basic ? undefined : modifiers && /^\d+(\.\d+)?$/.test(modifiers.trim()) ? Math.round(Number(modifiers) / 21600 * 100000) : undefined) : undefined;
      const shares = !basic && modifiers ? ratiosToAdjust(type, modifiers.trim().split(/\s+/).map((v) => Number(v) / 21600), w, h) : undefined;
      const usualAv: Record<string, number[]> = { chevron: [50000], rightArrow: [50000, 50000], downArrow: [50000, 50000], parallelogram: [25000], hexagon: [25000] };
      const ownAv = shares ? (shares.some((v, i) => Math.abs(v - usualAv[type][i]) > 150) ? odfPreset('ooxml-' + type, shares.join(' '))?.av : undefined) : basic && type !== 'rect' ? preset?.av : round !== undefined && Math.abs(round - 16667) > 1 ? odfPreset('ooxml-roundRect', String(round))?.av : undefined;
      const grad = gst.fillOn ? gradientNamed(gst.grad) : undefined;
      els.push({ id: newId(), type, ...pos, ...shadowProps, ...(grad ? { grad } : {}), ...(ownAv ? { geom: { av: ownAv } } : {}), ...(gst.grow && ln === 'custom-shape' && graphic.grow ? { fitH: pos.h } : {}), ...(freeform || extraGeom ? { geom: freeform ? { path: freeform } : extraGeom!, ...(flipX ? { fh: true } : {}), ...(flipY ? { fv: true } : {}) } : {}), ...rotationProps, ...(gst.verticalText?{verticalText:true}:{}), ...namedObject, ...paintProps(gst), ...(insets?{insets}:{}), ...(gst.noWrap?{noWrap:true}:{}), ...(gst.dash==='dash'||gst.dash==='dot'?{dash:gst.dash}:{}), ...(isPolygon(type)?{fh:((!!flipX!==(geo==='left-arrow'))!==reversed)||undefined,fv:((!!flipY!==(geo==='up-arrow'))!==reversed)||undefined}:{}), alt: description, paras: parasOf(node, base, false), fill: gst.fillOn && ln !== 'polyline' ? grad?.base ?? gst.fill ?? '#729fcf' : undefined, line: gst.strokeOn ? gst.stroke ?? '#3465a4' : undefined, lineW: gst.strokeW, anchor: anchor ?? 'middle' });
    };
  /** Obraz w tle: własny slajdu, a gdy slajd nie ma tła, to z jego wzorca. */
  const applyBackdrop = async (slide: Slide, pic: St['bgPic']) => {
    if (!pic?.name) return;
    const rule = docs.flatMap((d) => Array.from(d.getElementsByTagNameNS(NS.draw, 'fill-image'))).find((e) => A(e, NS.draw, 'name') === pic.name);
    const href = rule && A(rule, NS.xlink, 'href'), id = rule ? (href ? await addMedia(href) : null) ?? addInlineMedia(rule) : null; if (!id) return;
    slide.bgImg = id; slide.bg = undefined;
    const d = pic.repeat === 'repeat' ? dataUriToBytes(deck.media[id]) : null, own = d ? imagePoints(d.bytes) : null, w = pic.w || own?.w || 0, h = pic.h || own?.h || 0;
    // Kafelek większy od slajdu i tak pokazuje się raz; wtedy wystarcza zwykłe rozciągnięcie.
    if (w > 0 && h > 0 && (w < deck.w * 0.98 || h < deck.h * 0.98)) slide.bgTile = [w, h];
  };
  const sections = new Map<string, Section>();
  // wzorzec: obiekty strony głównej pierwszego slajdu (bez symboli zastępczych)
  if (mp) await withMasterStyles(async()=>{
    const master: Slide = { els: [] };
    const ms = merged(A(mp, NS.draw, 'style-name'), 'drawing-page');
    if (ms.bg && !/^#f{6}$/i.test(ms.bg)) master.bg = ms.bg;
    for (const c of drawingOrder(mp)) if (!c.getAttributeNS(NS.presentation, 'class')) await handle(c, master.els);
    if (master.els.length || master.bg) deck.master = master;
  });
  for (const page of pages) {
    const slide: Slide = { els: [] };
    const name = A(page,NS.draw,'name');
    if(name?.trim() && page.getAttributeNS(NS_OBP,'generated-name')!=='true') slide.name=name;
    const ps = merged(A(page, NS.draw, 'style-name'), 'drawing-page');
    if (ps.hide) slide.hideMaster = true;
    if(ps.hidden)slide.hidden=true;
    const secName = page.getAttributeNS(NS_OBP, 'section');
    if (secName !== null && page.hasAttributeNS(NS_OBP, 'section')) {
      const key = page.getAttributeNS(NS_OBP, 'section-id') || secName;
      if (!sections.has(key)) sections.set(key, { id: newId(), name: secName });
      slide.section = sections.get(key);
    }
    const pageMasterName = A(page, NS.draw, 'master-page-name');
     const pageMaster = masters.find(m => A(m, NS.style, 'name') === pageMasterName) ?? mp;
     const otherMaster = !!pageMaster && pageMaster !== mp;
     if (pageMaster && otherMaster) await withMasterStyles(async()=>{
       const ms = merged(A(pageMaster, NS.draw, 'style-name'), 'drawing-page');
       slide.bg = ps.bg ?? ms.bg ?? '#ffffff';
       if (!slide.hideMaster) {
         for (const c of drawingOrder(pageMaster)) if (!c.getAttributeNS(NS.presentation, 'class')) await handle(c, slide.els);
       }
       slide.hideMaster = true;
     }); else if (ps.bg && (!/^#f{6}$/i.test(ps.bg) || deck.master?.bg)) slide.bg = ps.bg;
    let pic = ps.bgPic;
    if (!pic && pageMaster) await withMasterStyles(async () => { pic = merged(A(pageMaster, NS.draw, 'style-name'), 'drawing-page').bgPic; });
    await applyBackdrop(slide, pic);
    if(ps.trans)slide.transition=ps.trans;
    if(validTransitionSpeed(ps.transitionSpeed)&&ps.transitionSpeed!=='med')slide.transitionSpeed=ps.transitionSpeed;
    if(validTransitionDirection(ps.transitionDirection)&&ps.transitionDirection!=='left')slide.transitionDirection=ps.transitionDirection;
    if(ps.zoomDirection==='out')slide.zoomDirection='out';
    if(ps.trans==='split'){
      if(validSplitOrientation(ps.splitOrientation)&&ps.splitOrientation!=='vertical')slide.splitOrientation=ps.splitOrientation;
      if(validSplitDirection(ps.splitDirection)&&ps.splitDirection!=='out')slide.splitDirection=ps.splitDirection;
    }
    if(isPatternTransition(ps.trans)&&validPatternOrientation(ps.patternOrientation)&&ps.patternOrientation!=='horizontal')slide.patternOrientation=ps.patternOrientation;
    if(ps.trans==='wheel'&&validWheelSpokes(ps.wheelSpokes)&&ps.wheelSpokes!==4)slide.wheelSpokes=ps.wheelSpokes;
    if(ps.trans==='cover'&&validCoverDirection(ps.coverDirection)&&ps.coverDirection!=='left')slide.coverDirection=ps.coverDirection;
    if(validAdvanceAfter(ps.advanceAfter))slide.advanceAfter=ps.advanceAfter;
    const nt = kids(page).find((k) => k.namespaceURI === NS.presentation && k.localName === 'notes');
    if (nt) {
      const boxes: Element[] = [];
      const collect = (node: Element) => {
        for (const shape of kids(node)) {
          if (shape.namespaceURI !== NS.draw) continue;
          const kind = A(shape, NS.presentation, 'class');
          if (kind && kind !== 'notes') continue;
          if (['g','frame','a'].includes(shape.localName)) collect(shape);
          else if (['text-box','custom-shape','rect','ellipse'].includes(shape.localName)) boxes.push(shape);
        }
      };
      collect(nt);
      const pageNumber = String(deck.slides.length + 1);
      const txt = (boxes.length ? boxes : [nt]).map(b=>{
        const paragraphs=parasOf(b,{},false,pageNumber),numbers=paragraphNumbers(paragraphs);
        return paragraphs.map((p,i)=>{
          const marker=p.bullet?(p.numberFormat&&numbers[i]!==undefined?numberingLabel(p.numberFormat,numbers[i]!):safeBulletChar(p.bulletChar)??'•'):'';
          return (marker?'  '.repeat(p.bulletLevel??0)+marker+' ':'')+p.runs.map(r=>r.t).join('');
        }).join('\n');
      }).join('\n');
      if (txt.length) slide.notes = txt;
    }
    const byId = new Map<string, El>();
    const remember = (c: Element, el: El) => {
      const xid = c.getAttributeNS('http://www.w3.org/XML/1998/namespace', 'id') || c.getAttributeNS(NS.draw, 'id');
      if(xid){
        const prior=byId.get(xid);
        if(prior&&prior!==el)throw new Error('Uszkodzony plik ODP (powielony identyfikator obiektu).');
        byId.set(xid,el);
      }
    };
    for (const c of drawingOrder(page)) {
      const n0 = slide.els.length; await handle(c, slide.els, remember);
      if (slide.els.length > n0) remember(c, slide.els[slide.els.length - 1]);
    }
    for (const { line, which, id } of tied.splice(0)) attachWhereItEnds(line, which, byId.get(id));
    const NS_ANIM = 'urn:oasis:names:tc:opendocument:xmlns:animation:1.0', NS_SMIL = 'urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0';
    const animationOrder:El[]=[];
    const secs = (raw: string | null | undefined) => { const m = /^(\d+(?:\.\d+)?)(ms|s)$/.exec(raw ?? ''); return m ? Math.round(Number(m[1]) * (m[2] === 's' ? 1000 : 1)) : NaN; };
    for (const pr of Array.from(page.getElementsByTagNameNS(NS_ANIM, 'par'))) {
      if (!/^(entrance|emphasis|exit)$/.test(A(pr, NS.presentation, 'preset-class') ?? '')) continue;
      const def = odpAnim(A(pr, NS.presentation, 'preset-id') ?? '');
      const effects = Array.from(pr.getElementsByTagName('*')).filter((e) => e.namespaceURI === NS_ANIM);
      const tgt = [pr, ...effects].map((e) => e.getAttributeNS(NS_SMIL, 'targetElement')).find(Boolean);
      const el = tgt ? byId.get(tgt) : undefined;
      if (!def || !el || el.anim) continue;
      el.anim = def.id;
      const node = A(pr, NS.presentation, 'node-type'), wait = secs(pr.getAttributeNS(NS_SMIL, 'begin'));
      if (node === 'with-previous') el.animStart = 'with'; else if (node === 'after-previous') el.animStart = 'after';
      if (node !== 'after-previous' && wait > 0 && wait <= 60000) el.animDelay = wait;
      if (!isInstant(def.id)) {
        const filter = effects.find((e) => e.localName === 'transitionFilter');
        const all = effects.filter((e) => e.localName !== 'set').map((e) => (secs(e.getAttributeNS(NS_SMIL, 'begin')) || 0) + secs(e.getAttributeNS(NS_SMIL, 'dur')) * (e.getAttributeNS(NS_SMIL, 'autoReverse') === 'true' ? 2 : 1)).filter(Number.isFinite);
        const duration = filter ? secs(filter.getAttributeNS(NS_SMIL, 'dur')) : Math.max(0, ...all);
        if (validAnimationDuration(duration) && duration !== 500) el.animDuration = duration;
        if (def.dir) {
          const sub = filter?.getAttributeNS(NS_SMIL, 'subtype'), reverse = filter?.getAttributeNS(NS_SMIL, 'direction') === 'reverse', named = /^from-(left|right|top|bottom)$/.exec(A(pr, NS.presentation, 'preset-sub-type') ?? '')?.[1];
          const direction = filter && /barWipe/.test(filter.getAttributeNS(NS_SMIL, 'type') ?? '') ? (sub === 'topToBottom' ? (reverse ? 'bottom' : 'top') : (reverse ? 'right' : 'left')) : named;
          if (validAnimationDirection(direction) && direction !== 'left') el.animDirection = direction;
        }
      }
      animationOrder.push(el);
    }
    recordAnimationOrder(slide.els,animationOrder);
    deck.slides.push(slide);
  }
  if (!deck.slides.length) deck.slides.push({ els: [] });
  return deck;
}




