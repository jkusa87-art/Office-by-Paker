import { T } from '../i18n';
import { parseCsv, parseSeparated } from '../io/delimited';
import { documentSaves } from '../ui';
import { slidePrintSize } from './printSize';
import { documentGuard, draftQueue } from '../navigation';
// Edytor Prezentacje: miniatury, scena 960x540, obiekty (tekst, kształty, obrazy), pokaz slajdów.
import { mountMobile, isPhone } from '../mobile';
import { mountSaveMenu, compactToolbar, allToolsItem, mountMenuBar, item, sheet, shortcutsTable, openSite } from '../menubar';
import { addRecent } from '../recent';
import { readMaybeEncrypted } from '../io/unlock';
import { fileImportGate } from '../io/importGate';
import { EXTRA_SHAPES, shapePath, shapeTextBox } from './shapes';
import { canAttach, followLine, joinShapes, lineEnds, nearestSite, placeLine, remapEnds, reshapeLine, setEnd, settleLines, sitesOf, pointOn, type Point } from './links';
import { connectorOf, connectorPath, cornerShare, gradientCss, gradientOf, gradientSvg, shadowCss, shadowOf, shapeAdjust, shapeRatios } from './paint';
import { chartSvg } from '../sheets/chart';
import { rasterizeChart, ensureChartPreviews } from './chartPreview';
export { rasterizeChart } from './chartPreview';
import { ANIMS, CLASS_LABEL, animDef, animMs, animationSteps, isInstant, keyframes } from './anim';
import { AV_ACCEPT, avSource, avType, MAX_AV, plate, videoPoster } from './av';
import { applyLayout, slideFrom } from './template';
import { parseChartData, chartToText } from '../sheets/chart-text';
import { mergeTableCells, splitTableCells, slideBackdrop, validMarkSize, tl, tableSpans, makeTable, tableEdit, editTableAtCell, tableEditTracks, validSlideText, tableReorder, tableTrackChange, tableShares, tableCellStyle, tableCellEdge, TABLE_SIDES, validTableRange, formatTableRange, formatTableGeometryRange, TableGeometryUpdate, copyTableCellFormat, clearTableRangeFormat, fillTableRange, tableRangeTsv, tableRangeCsv, tableNumberSeries, tableFillFromEdge, tableRangeBorderPreset, tableTrimRange, tableTransposeSquare, tableTextToColumns, tableSwapTracks, tableReverseTracks, tableRemoveDuplicateRows, pasteTableData, transferTableRange, transferBetweenSlideTables, transposeSlideTable, sortSlideTable, TableRange, TableCellStyle, distributeTable, parseTableSize, tableForSlide, MAX_NEW_TABLE_ROWS, MAX_NEW_TABLE_COLS, isLine, isPolygon, canFlip, flipSlideElements, animationElements, recordAnimationOrder, safeSlideHref, validImageCrop, validTextInsets, customTextInsets, DEFAULT_TEXT_INSETS, validLineSpacing, validFixedLineSpacing, validTracking, safeTextLanguage, validBulletLevel, safeBulletChar, validNumberFormat, validNumberStart, paragraphNumbers, numberingLabel, NumberFormat, validIndent, validParagraphSpace, validImageOpacity, validLineCap, validLineJoin, safeObjectName, validRotation, normalizeRotation, canRotate, validArrowStyle, ArrowStyle, validScriptBaseline, validFontSize, safeFontFamily, validTransitionSpeed, validTransitionDirection, validSplitOrientation, validSplitDirection, splitClipFrames, isMaskTransition, isPatternTransition, validPatternOrientation, validWheelSpokes, validCoverDirection, coverOffset, maskTransitionFrames, CoverDirection, validAnimationDirection, validAdvanceAfter, validAnimationDuration, transitionDurationMs, moveAnimationStep, TransitionSpeed, TransitionDirection, AnimationDirection, LineCap, LineJoin, Deck, El, ElType, Para, Run, Slide, THEMES, applyTheme, blankSlide, contentSlide, newDeck, newId, NUM_FIELD, addSection, moveSection, removeSection, renameSection, slideBg, sectionRuns, pictureSlide, sectionSlide, titleSlide, twoColSlide, fitSlideTemplate, alignSlideElements, slideLayoutUnits, distributeSlideElements, groupSlideElements, moveSlideLayer, resizeDeckCanvas, resizeImageBox, slideDuplicateOffset } from './model';
import { esc, colorToHex } from '../io/util';
import { showCtxMenu, type CtxEntry } from '../ctxpopup';
import { mountAiPanel } from '../ai/panel';
import { extractSlides } from '../ai/core';
import { openSlideWizard, type DeckSpec } from './wizard';
import { createVoice } from '../voicecmd';
import { findSlideMatches, replaceSlideMatches, REPLACE_SLIDE_LIMIT, type SlideSearchScope, type SlideSearchHit } from './search';
export { findSlideMatches } from './search';
export type { SlideSearchScope, SlideSearchHit } from './search';
import { dialog, download, readAsDataUrl, toast } from '../ui';
import { printJob, type PrintJob } from '../printing';
import { mountShare } from '../share';

const slideMime = 'application/x-paker-slide-selection';
type ObjectClip = { els: El[]; media: Deck['media']; token: string; fallbackText?: string };
// The system clipboard carries a reference only. Never deserialize outside objects.
let sharedClip: ObjectClip | null = null;

function selectionText(els: El[], page: number) {
  const quote = (s:string) => /["\t\r\n]/.test(s) ? '"' + s.replace(/"/g,'""') + '"' : s;
  return els.map(el => {
    if (el.cells) return el.cells.map(row => row.length===1 && row[0]==='' ? '""' : row.map(quote).join('\t')).join('\n');
    if (el.ch) return el.ch.title;
    return el.paras?.map(p => p.runs.map(r => r.t).join('')).join('\n').split(NUM_FIELD).join(String(page)) || el.alt || '';
  }).filter(Boolean).join('\n');
}

const DRAFT_KEY = 'obp.slides.draft.v1';
const ACCENT = '#dd6b20';
const FONTS = ['Arial', 'Calibri', 'Georgia', 'Times New Roman', 'Verdana', 'Courier New'];
const SIZES = [12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 60, 72];
const DEF_FONT = 'Arial';

// CSS serializes a custom family as a quoted value. Keep imported families,
// including names with commas and escaped quotes, instead of restricting
// edited runs to the six suggested toolbar fonts.
const cssFamily = (name:string) => JSON.stringify(name.replace(/[\u0000-\u001f\u007f]/g,' '));
function firstFontFamily(value:string): string {
  const match = /^\s*(?:"((?:\\.|[^"\\])*)"|'((?:\\.|[^'\\])*)'|([^,]+))/.exec(value);
  return (match?.[1] ?? match?.[2] ?? match?.[3] ?? '').replace(/\\(["'\\])/g,'$1').trim();
}

const clone = <T>(o: T): T => JSON.parse(JSON.stringify(o));
const toHex = (c: string) => {
  const m = c.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/);
  return m ? '#' + [m[1], m[2], m[3]].map((n) => (+n).toString(16).padStart(2, '0')).join('') : c;
};

function inkWithOpacity(color:string|undefined,opacity:number|undefined):string{
  if(!color)return 'transparent';
  if(!validImageOpacity(opacity)||opacity===1)return color;
  const hex=colorToHex(color);if(!hex)return color;
  const rgb=[0,2,4].map(i=>parseInt(hex.slice(i,i+2),16));
  return `rgba(${rgb.join(',')},${opacity})`;
}
/** Rysuje slajd (w jednostkach 960x540) do kontenera. */
let markerSequence = 0;
function applyTextInsets(node:HTMLElement,el:El){
  if(el.verticalText){node.style.writingMode='vertical-rl';node.style.textOrientation='mixed';}
  if(el.noWrap){node.style.whiteSpace='pre';for(const p of Array.from(node.querySelectorAll<HTMLElement>('p')))p.style.whiteSpace='pre';}
  if(el.insets&&validTextInsets(el.insets)){
    const {top,right,bottom,left}=el.insets;
    node.style.padding=`${top}px ${right}px ${bottom}px ${left}px`;
  }
  // Tekst stoi w polu wewnątrz kształtu (romb, trójkąt, strzałka), a nie przy jego rogu.
  const inner=el.type==='text'||el.type==='roundRect'?undefined:shapeTextBox(el.type,el.type==='rect'?el.geom?.prst??'':undefined,el.fh,el.fv);
  if(inner){const [l,t,r,b]=el.type==='chevron'?[1,0,1,0].map(v=>v*(1-(shapeRatios('chevron',el.w,el.h,el.geom?.av)?.[0]??.7))):inner;node.style.boxSizing='border-box';node.style.borderStyle='solid';node.style.borderColor='transparent';node.style.borderWidth=`${Math.round(t*el.h*10)/10}px ${Math.round(r*el.w*10)/10}px ${Math.round(b*el.h*10)/10}px ${Math.round(l*el.w*10)/10}px`;}
}
/** Wypełnienie SVG: kolor albo gradient z własną definicją. */
function svgInk(el: El): { defs: string; fill: string } {
  const g = gradientOf(el); if (!g) return { defs: '', fill: esc(String(el.fill || 'none')) };
  const id = 'slide-grad-' + (++markerSequence); return { defs: `<defs>${gradientSvg(g, id)}</defs>`, fill: `url(#${id})` };
}
export function paintSlide(box: HTMLElement, deck: Deck, slide: Slide, skip?: string,interactiveLinks=false) {
  box.innerHTML = '';
  box.style.width = deck.w + 'px';
  box.style.height = deck.h + 'px';
  box.style.background = slideBg(deck, slide);
  // Obraz w tle z pliku, dopóki ktoś nie zmieni koloru tła.
  const backdrop = slideBackdrop(deck, slide);
  if (backdrop) { box.style.backgroundImage = `url("${backdrop}")`; box.style.backgroundSize = slide.bgTile ? `${slide.bgTile[0]}px ${slide.bgTile[1]}px` : '100% 100%'; }
  const num = deck.slides.indexOf(slide) + 1;
  const under = slide !== deck.master && !slide.hideMaster ? deck.master?.els ?? [] : [];
  for (const el of [...under, ...slide.els]) {
    const d = document.createElement('div');
    d.className = 'sel-el ' + el.type + (under.includes(el) ? ' mst' : '');
    d.dataset.id = el.id;
    const name=safeObjectName(el.name);if(name){d.dataset.name=name;if(!interactiveLinks)d.title=name;}
    if (el.alt?.trim() && el.type!=='image' && el.type!=='chart' && el.type!=='table') {
      // Text boxes and labelled shapes retain their readable text; purely
      // graphic shapes expose their description as an image's accessible name.
      const hasText=(el.paras??[]).some(p=>p.runs.some(run=>run.t.trim()));
      d.setAttribute('role',hasText || el.id===skip ? 'group' : 'img');
      d.setAttribute('aria-label',el.alt.trim());
    }
    if(canRotate(el.type)&&validRotation(el.rotation)){d.style.transform=`rotate(${el.rotation}deg)`;d.style.transformOrigin='center center';}
    Object.assign(d.style, { left: el.x + 'px', top: el.y + 'px', width: el.w + 'px', height: el.h + 'px' });
    const shade = shadowOf(el); if (shade) d.style.filter = shadowCss(shade, canRotate(el.type) && validRotation(el.rotation) ? el.rotation : 0);
    const extraPath = el.type === 'rect' && el.geom ? shapePath(el.geom, el.w, el.h) : undefined;
    if (extraPath) {
      const W = Math.max(1, el.w), H = Math.max(1, el.h), svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg'), sw = el.lineW ?? 1;
      svg.setAttribute('width', String(W)); svg.setAttribute('height', String(H)); svg.setAttribute('viewBox', '0 0 100 100'); svg.setAttribute('preserveAspectRatio', 'none');
      d.style.isolation = 'isolate'; // kształt pod tekstem
      svg.style.cssText = `position:absolute;left:0;top:0;z-index:-1;overflow:visible;pointer-events:none${el.fh || el.fv ? `;transform:scale(${el.fh ? -1 : 1},${el.fv ? -1 : 1})` : ''}`;
      const ink = svgInk(el);
      svg.innerHTML = `${ink.defs}<path d="${extraPath}" fill-rule="nonzero" fill="${ink.fill}"${validImageOpacity(el.fillOpacity) ? ` fill-opacity="${el.fillOpacity}"` : ''}${el.line && sw > 0 ? ` stroke="${esc(String(el.line))}" stroke-width="${esc(String(sw))}" vector-effect="non-scaling-stroke" stroke-linejoin="round"${validImageOpacity(el.lineOpacity) ? ` stroke-opacity="${el.lineOpacity}"` : ''}${el.dash ? ` stroke-dasharray="${el.dash === 'dot' ? `${sw},${sw * 2}` : `${sw * 4},${sw * 2}`}"` : ''}` : ''}/>`;
      d.appendChild(svg);
    } else if (isLine(el.type) || isPolygon(el.type)) {
      const W = el.w, H = el.h, ns = 'http://www.w3.org/2000/svg';
      const vw = Math.max(1,W), vh = Math.max(1,H);
      const svg = document.createElementNS(ns, 'svg');
      svg.setAttribute('width', String(vw)); svg.setAttribute('height', String(vh));
      svg.setAttribute('viewBox', '0 0 ' + vw + ' ' + vh);
      svg.style.cssText = 'position:absolute;left:0;top:0;overflow:visible;pointer-events:none';
      if (!isLine(el.type)) { d.style.isolation = 'isolate'; svg.style.zIndex = '-1'; } // napis nad wypełnieniem
      const sw = el.lineW ?? (isLine(el.type) ? 3 : 1); const col = el.line ?? (isLine(el.type) ? '#333333' : undefined);
      if (isLine(el.type)) {
        const markerId = 'slide-arrow-' + (++markerSequence);
        const x1 = el.fh ? W : 0, x2 = el.fh ? 0 : W, y1 = el.fv ? H : 0, y2 = el.fv ? 0 : H;
        const markerShape=(id:string,style:ArrowStyle|undefined)=>{
          const path=style==='stealth'?'M0 0 L4 2 L0 4 L1 2 Z':style==='diamond'?'M0 2 L2 0 L4 2 L2 4 Z':style==='oval'?'M0 2 C0 -0.5 4 -0.5 4 2 C4 4.5 0 4.5 0 2 Z':style==='open'?'M0 0 L4 2 L0 4 L0.3 3.2 L2.7 2 L0.3 0.8 Z':'M0,0 L4,2 L0,4 z';
          return `<marker id="${id}" markerWidth="4" markerHeight="4" refX="3.2" refY="2" orient="auto-start-reverse" markerUnits="strokeWidth"><path d="${path}" fill="${esc(String(col))}"${validImageOpacity(el.lineOpacity)?` fill-opacity="${el.lineOpacity}"`:''}/></marker>`;
        };
        const separateStart=el.doubleArrow&&(el.arrowStartStyle??el.arrowStyle??'triangle')!==(el.arrowStyle??'triangle');
        const startMarkerId=separateStart?markerId+'-start':markerId;
        if(el.type==='arrow')svg.innerHTML=`<defs>${markerShape(markerId,el.arrowStyle)}${separateStart?markerShape(startMarkerId,el.arrowStartStyle??el.arrowStyle):''}</defs>`;
        const conn = connectorOf(el);
        svg.innerHTML += `<${conn ? `path fill="none" d="${connectorPath(conn, W, H, el.fh, el.fv)}"` : `line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}"`} stroke="${esc(String(col))}" stroke-width="${esc(String(sw))}"${validImageOpacity(el.lineOpacity)?` stroke-opacity="${el.lineOpacity}"`:''}${validLineCap(el.lineCap)?` stroke-linecap="${el.lineCap==='flat'?'butt':el.lineCap}"`:''}${el.dash?` stroke-dasharray="${el.dash==='dot'?`${sw},${sw*2}`:`${sw*4},${sw*2}`}"`:''}${el.type === 'arrow' ? ` marker-end="url(#${markerId})"${el.doubleArrow ? ` marker-start="url(#${startMarkerId})"` : ''}` : ''}/>`;
        d.style.minHeight = '12px'; d.style.minWidth = '12px';
      } else {
        const q = shapeRatios(el.type, W, H, el.geom?.av) ?? [0.5, 0.25];
        const pts =
          el.type==='pentagon'?[[W*.5,0],[W,H*.38],[W*.81,H],[W*.19,H],[0,H*.38]]:
          el.type==='trapezoid'?[[W*.25,0],[W*.75,0],[W,H],[0,H]]:
          el.type==='star5'?[[W*.5,0],[W*.62,H*.35],[W,H*.38],[W*.70,H*.62],[W*.81,H],[W*.5,H*.77],[W*.19,H],[W*.3,H*.62],[0,H*.38],[W*.38,H*.35]]:
          el.type==='octagon'?[[W*.29,0],[W*.71,0],[W,H*.29],[W,H*.71],[W*.71,H],[W*.29,H],[0,H*.71],[0,H*.29]]:
          el.type==='chevron'?[[0,0],[W*q[0],0],[W,H*.5],[W*q[0],H],[0,H],[W*(1-q[0]),H*.5]]:
          el.type==='parallelogram'?[[W*q[0],0],[W,0],[W*(1-q[0]),H],[0,H]]:el.type==='rightTriangle'?[[0,0],[W,H],[0,H]]:el.type==='hexagon'?[[W*q[0],0],[W*(1-q[0]),0],[W,H*.5],[W*(1-q[0]),H],[W*q[0],H],[0,H*.5]]:el.type === 'triangle' ? [[W * Math.min(1, Math.max(0, shapeAdjust(el.geom?.av, 0, 50000) / 100000)), 0], [W, H], [0, H]] : el.type === 'diamond' ? [[W / 2, 0], [W, H / 2], [W / 2, H], [0, H / 2]] : el.type==='downArrow' ? [[W*q[1],0],[W*(1-q[1]),0],[W*(1-q[1]),H*q[0]],[W,H*q[0]],[W/2,H],[0,H*q[0]],[W*q[1],H*q[0]]] : [[0, H * q[1]], [W * q[0], H * q[1]], [W * q[0], 0], [W, H / 2], [W * q[0], H], [W * q[0], H * (1 - q[1])], [0, H * (1 - q[1])]];
        const ink = svgInk(el);
        svg.innerHTML = `${ink.defs}<polygon points="${pts.map(([x,y])=>[el.fh?W-x:x,el.fv?H-y:y].join(',')).join(' ')}" fill="${ink.fill}"${validImageOpacity(el.fillOpacity)?` fill-opacity="${el.fillOpacity}"`:''} ${col ? `stroke="${esc(String(col))}" stroke-width="${esc(String(sw))}"${validImageOpacity(el.lineOpacity)?` stroke-opacity="${el.lineOpacity}"`:''}${validLineJoin(el.lineJoin)?` stroke-linejoin="${el.lineJoin}"`:''}${el.dash?` stroke-dasharray="${el.dash==='dot'?`${sw},${sw*2}`:`${sw*4},${sw*2}`}"`:''}` : ''}/>`;
      }
      d.appendChild(svg);
    } else if (el.type !== 'text' && el.type !== 'image' && el.type !== 'table') {
      const g = gradientOf(el); d.style.background = g ? gradientCss(g, el.fillOpacity) : inkWithOpacity(el.fill,el.fillOpacity);
      if (el.line) d.style.border = `${el.lineW ?? 1}px ${el.dash==='dot'?'dotted':el.dash?'dashed':'solid'} ${inkWithOpacity(el.line,el.lineOpacity)}`;
      if (el.type === 'ellipse') d.style.borderRadius = '50%';
      if (el.type === 'roundRect') d.style.borderRadius = Math.min(el.w, el.h) * cornerShare(el) + 'px';
    } else if (el.type === 'text') {
      const g = gradientOf(el); if (el.fill) d.style.background = g ? gradientCss(g, el.fillOpacity) : inkWithOpacity(el.fill,el.fillOpacity);
      if (el.line) d.style.border = `${el.lineW ?? 1}px ${el.dash==='dot'?'dotted':el.dash?'dashed':'solid'} ${inkWithOpacity(el.line,el.lineOpacity)}`;
    }
    if (el.av && interactiveLinks) {
      d.classList.add('av');
      const m = document.createElement(el.av.kind), src = avSource(deck, el), poster = el.img && deck.media[el.img];
      m.controls = true; m.preload = 'metadata'; m.loop = !!el.av.loop; m.muted = !!el.av.mute; m.dataset.auto = el.av.auto ? '1' : '';
      if (m instanceof HTMLVideoElement) { m.playsInline = true; if (poster) m.poster = poster; }
      else if (poster) { const pic = document.createElement('img'); pic.src = poster; pic.alt = el.alt ?? ''; d.appendChild(pic); }
      m.setAttribute('aria-label', el.alt?.trim() || T(el.av.kind === 'video' ? 'Film' : 'Dźwięk')); m.src = src;
      // Kliknięcie odtwarzacza nie przechodzi do następnego slajdu.
      for (const ev of ['click', 'dblclick', 'pointerdown'] as const) m.addEventListener(ev, (e) => e.stopPropagation());
      d.appendChild(m);
    } else if (el.type === 'image') {
      if (el.av) { d.classList.add('av'); d.dataset.av = el.av.kind; }
      if(el.line && (el.lineW??1)>0)d.style.border=`${el.lineW??1}px ${el.dash==='dot'?'dotted':el.dash?'dashed':'solid'} ${inkWithOpacity(el.line,el.lineOpacity)}`;
      const img = document.createElement('img');
      img.src = (el.img && deck.media[el.img]) || '';
      img.alt = el.alt ?? '';
      img.draggable = false;
      if(validImageOpacity(el.opacity))img.style.opacity=String(el.opacity);
      if(el.crop&&validImageCrop(el.crop)){
        const crop=el.crop, rw=1-crop.left-crop.right,rh=1-crop.top-crop.bottom;
        const viewport=document.createElement('div');viewport.className='image-crop';
        viewport.style.cssText='position:absolute;inset:0;overflow:hidden';
        Object.assign(img.style,{position:'absolute',left:`${-100*crop.left/rw}%`,top:`${-100*crop.top/rh}%`,width:`${100/rw}%`,height:`${100/rh}%`,objectFit:'fill',maxWidth:'none',maxHeight:'none'});
        if(el.fh||el.fv)viewport.style.transform=`scale(${el.fh?-1:1},${el.fv?-1:1})`;
        viewport.appendChild(img);d.appendChild(viewport);
      }else{
        if(el.fh||el.fv)img.style.transform=`scale(${el.fh?-1:1},${el.fv?-1:1})`;
        d.appendChild(img);
      }
    } else if (el.type === 'chart' && el.ch) {
      d.innerHTML = chartSvg({ type: el.ch.type, title: el.ch.title, hole: el.ch.hole, paint: el.chLook }, { cats: el.ch.cats, series: el.ch.series }, el.w, el.h).replace('<svg ', '<svg preserveAspectRatio="none" style="width:100%;height:100%;display:block" ');
      const graphic = d.querySelector('svg');
      if (graphic) {
        graphic.setAttribute('role','img');
        graphic.setAttribute('aria-label',el.alt?.trim() || el.ch.title?.trim() || T('Wykres'));
      }
    } else if (el.type === 'table') {
      d.appendChild(tableDom(el, !under.includes(el) && el.id === skip));
    } else if ((under.includes(el) || el.id !== skip) && !isLine(el.type)) {
      const t = document.createElement('div');
      t.className = 'txt';
      t.dataset.anchor = el.anchor ?? 'top';
      t.innerHTML = parasToHtml(el.paras ?? [],interactiveLinks);applyTextInsets(t,el);
      if(num){
        // Replace the field in visible text only, not in hyperlink targets,
        // data attributes or font names in serialized HTML.
        const walker=document.createTreeWalker(t,NodeFilter.SHOW_TEXT);
        for(let node=walker.nextNode();node;node=walker.nextNode())if(node.nodeValue?.includes(NUM_FIELD))
          node.nodeValue=node.nodeValue.split(NUM_FIELD).join(String(num));
      }
      d.appendChild(t);
    }
    const objectHref=safeSlideHref(el.href);
    if(objectHref){
      d.dataset.pakerObjectLink=objectHref;
      if(interactiveLinks){
        const link=document.createElement('a');link.href=objectHref;link.target='_blank';link.rel='noopener noreferrer';
        link.className='object-link';link.setAttribute('aria-label',el.alt?.trim()||el.paras?.flatMap(p=>p.runs.map(r=>r.t)).join(' ').trim()||objectHref);
        link.style.cssText='position:absolute;inset:0;z-index:1;cursor:pointer;background:transparent';
        // Text hyperlinks remain independently clickable above the object link.
        for(const textLink of Array.from(d.querySelectorAll<HTMLAnchorElement>('.txt a[href]')))Object.assign(textLink.style,{position:'relative',zIndex:'2'});
        if(d.getAttribute('role')==='img')d.setAttribute('role','group');
        d.appendChild(link);
      }
    }
    box.appendChild(d);
  }
}

/** Tabela slajdu jako <table>; w trybie edycji komórki są edytowalne. */
export function tableDom(el: El, editable: boolean): HTMLElement {
  const t = document.createElement('table');
  t.className = 'sl-table' + (editable ? ' editing' : '');
  if (el.alt?.trim()) t.setAttribute('aria-label',el.alt);
  const cells = el.cells ?? [];
  const cols = cells.reduce((max,row)=>Math.max(max,row.length),0);
  const cw = tableShares(el.colW, cols);
  const rh = tableShares(el.rowH, cells.length);
  const cg = document.createElement('colgroup');
  for (let i=0;i<cols;i++) { const c = document.createElement('col'); c.style.width = ((cw[i] ?? 1 / cols) * 100) + '%'; cg.appendChild(c); }
  t.appendChild(cg);
  const spans = tableSpans(el);
  cells.forEach((row, ri) => {
    const tr = document.createElement('tr'); tr.style.height = (el.h * rh[ri]) + 'px';
    const visible = cols<=4096 && cells.length*cols<=1000000 ? cols : row.length;
    for (let ci=0;ci<visible;ci++) {
      if (spans.hidden.has(`${ri}:${ci}`)) continue;
      const txt=row[ci] ?? '';
      const td = document.createElement('td'), span = spans.of.get(`${ri}:${ci}`);
      if (span) { td.rowSpan = span[0]; td.colSpan = span[1]; }
      td.dataset.r = String(ri); td.dataset.c = String(ci);
      td.textContent = txt;
      const style=tableCellStyle(el,ri,ci),head=el.hdr&&ri===0;
      td.style.fontSize=(style.size??18)+'px';
      td.style.border=`${el.lineW??1}px solid ${el.line??'#999999'}`;
      if(style.fill)td.style.background=style.fill;
      if(style.color)td.style.color=style.color;
      if(style.font)td.style.fontFamily=cssFamily(style.font);
      for(const side of TABLE_SIDES){
        if(style.borders?.[side]){const edge=tableCellEdge(el,style,side);td.style.setProperty('border-'+side,`${edge.width}px solid ${edge.color}`);}
        if(style.padding?.[side]!==undefined)td.style.setProperty('padding-'+side,`${style.padding[side]}px`);
      }
      td.style.fontWeight=style.b?'bold':'normal';
      td.style.fontStyle=style.i?'italic':'normal';
      td.style.textDecorationLine=[style.u?'underline':'',style.strike?'line-through':''].filter(Boolean).join(' ')||'none';
      td.style.textAlign=style.align??'left';td.style.verticalAlign=style.anchor??'middle';
      if(head)td.setAttribute('role','columnheader');
      if (editable) {
        td.setAttribute('contenteditable','true'); td.tabIndex = 0;
        // A cell stores text, not rich HTML. Keep pasted markup out of the
        // table so that nested rows, links and images cannot change its structure.
        const insertPlain=(plain:string,range:Range,selection:Selection)=>{
          if(!plain||!td.contains(range.startContainer)||!td.contains(range.endContainer))return;
          try { if(td.ownerDocument.execCommand?.('insertText',false,plain))return; } catch { /* use plain-text fallback */ }
          range.deleteContents();
          const text=td.ownerDocument.createTextNode(plain);
          range.insertNode(text);range.setStartAfter(text);range.collapse(true);
          selection.removeAllRanges();selection.addRange(range);
          td.dispatchEvent(new Event('input',{bubbles:true}));
        };
        const matrix=(plain:string):boolean=>{
          if(!plain.includes('\t'))return false;
          let rows:string[][];
          try{rows=parseSeparated(plain,'\t');}catch{return false;}
          if(!rows.length||rows.length>t.rows.length-ri||rows.reduce((n,r)=>n+r.length,0)>1000000)return false;
          const targets:{cell:HTMLTableCellElement;value:string}[]=[];
          for(const [dy,cells] of rows.entries())for(const [dx,value] of cells.entries()){
            const cell=t.querySelector<HTMLTableCellElement>(`td[data-r="${ri+dy}"][data-c="${ci+dx}"]`);
            if(!cell||cell.getAttribute('contenteditable')!=='true')return false;
            targets.push({cell,value});
          }
          if(!targets.length)return false;
          // If the matrix won't fit, leave the original text to the normal
          // single-cell paste fallback; never silently truncate a selection.
          for(const {cell,value} of targets)cell.textContent=value;
          td.dispatchEvent(new Event('input',{bubbles:true}));return true;
        };
        // A drop is also an external editing input. Never insert arbitrary HTML
        // or delete the source selection when copying text into a table cell.
        td.addEventListener('dragover',e=>{
          e.preventDefault();e.stopPropagation();
          if(e.dataTransfer)e.dataTransfer.dropEffect=e.dataTransfer.types.includes('text/plain')?'copy':'none';
        });
        td.addEventListener('drop',e=>{
          e.preventDefault();e.stopPropagation();
          const plain=e.dataTransfer?.getData('text/plain').replace(/\r\n?/g,'\n');
          if(!plain||!validSlideText(plain))return;
          const doc=td.ownerDocument,selection=doc.getSelection();
          const point=doc.caretRangeFromPoint?.(e.clientX,e.clientY);
          if(!selection||!point||!td.contains(point.startContainer)||!td.contains(point.endContainer))return;
          point.collapse(true);td.focus();selection.removeAllRanges();selection.addRange(point);
          if(!matrix(plain))insertPlain(plain,point,selection);
        });
        td.addEventListener('paste', e=>{
          if(!e.clipboardData)return;
          e.preventDefault();
          const plain=e.clipboardData.getData('text/plain').replace(/\r\n?/g,'\n');
          if(!validSlideText(plain))return;
          if(matrix(plain))return;
          const selection=td.ownerDocument.getSelection();
          if(!plain||!selection||selection.rangeCount!==1)return;
          const range=selection.getRangeAt(0);
          insertPlain(plain,range,selection);
        });
      }
      tr.appendChild(td);
    }
    t.appendChild(tr);
  });
  return t;
}

export { parseChartData, chartToText };

export function parasToHtml(paras: Para[],interactiveLinks=false): string {
  const numbers=paragraphNumbers(paras);
  return paras.map((p,index) => {
    const inner = p.runs.map((r) => {
      const underlineStyle=r.underlineStyle==='wave'?'wavy':r.underlineStyle==='double'?'double':'solid';
      const strikeStyle=r.strikeStyle==='double'?'double':'solid';
      const underlineColor=r.u&&r.underlineColor&&/^#[0-9a-f]{6}$/i.test(r.underlineColor)?r.underlineColor:undefined;
      const splitDecoration=!!r.u&&!!r.strike&&(underlineStyle!==strikeStyle||!!underlineColor);
      const decorations=[r.u?'underline':'',r.strike&&!splitDecoration?'line-through':''].filter(Boolean).join(' ');
      const decorationStyle=r.u?underlineStyle:strikeStyle;
      const st = [
        r.b ? 'font-weight:700' : '', r.i ? 'font-style:italic' : '',
        decorations?'text-decoration:'+decorations:'',decorations&&decorationStyle!=='solid'?'text-decoration-style:'+decorationStyle:'',underlineColor?'text-decoration-color:'+underlineColor:'',
        r.caps==='all'?'text-transform:uppercase':r.caps==='small'?'font-variant:small-caps':'',
        r.highlight&&/^#[0-9a-f]{6}$/i.test(r.highlight)?'background-color:'+r.highlight:'',
        validScriptBaseline(r.baseline)?'vertical-align:'+((r.size??18)*r.baseline/100)+'px':r.script ? 'vertical-align:'+r.script : '',
        validTracking(r.tracking)?'letter-spacing:'+r.tracking+'px':'',
        r.color ? `color:${r.color}` : '', `font-size:${r.size ?? 18}px`, r.font ? `font-family:${cssFamily(r.font)}` : '',
      ].filter(Boolean).join(';');
      const href=safeSlideHref(r.href);
      const lang=safeTextLanguage(r.lang);const langAttr=lang?` lang="${esc(lang)}"`:'';
      const empty=r.t===''?' data-paker-empty-run="1"':'';
      const baseline=validScriptBaseline(r.baseline)?` data-baseline="${r.baseline}"`:'';
      const underlineInk=underlineColor?` data-underline-color="${underlineColor}"`:'';
      const rawText=esc(r.t)||'&#8203;';
      const text=splitDecoration?`<span style="text-decoration:line-through;text-decoration-style:${strikeStyle}"${empty}>${rawText}</span>`:rawText;
      if(href&&interactiveLinks)return `<a href="${esc(href)}" target="_blank" rel="noopener noreferrer" style="${esc(st)}"${langAttr}${empty}${baseline}${underlineInk}>${text}</a>`;
      return `<span style="${esc(st+(href?';cursor:default':''))}"${href?` data-paker-link="${esc(href)}"`:''}${langAttr}${empty}${baseline}${underlineInk}>${text}</span>`;
    }).join('');
    const spacing=(validFixedLineSpacing(p.lineSpacingPt)?';line-height:'+p.lineSpacingPt+'px':validLineSpacing(p.lineSpacing)?';line-height:'+p.lineSpacing:'')+(validParagraphSpace(p.spaceBefore)?';margin-top:'+p.spaceBefore+'px':'')+(validParagraphSpace(p.spaceAfter)?';margin-bottom:'+p.spaceAfter+'px':'');
    const level=p.bullet&&validBulletLevel(p.bulletLevel)?p.bulletLevel:0;
    const numbered=validNumberFormat(p.numberFormat)&&numbers[index]!==undefined;
    const glyph=numbered?numberingLabel(p.numberFormat!,numbers[index]!):p.bullet?safeBulletChar(p.bulletChar):undefined,custom=glyph&&glyph!=='•';
    const markInk=p.bullet&&p.markColor&&/^#[0-9a-f]{6}$/i.test(p.markColor)?p.markColor:undefined,markSize=p.bullet&&validMarkSize(p.markSize)?p.markSize:undefined;
    const explicitLeft=validIndent(p.indentLeft)?p.indentLeft:undefined,explicitRight=validIndent(p.indentRight)?p.indentRight:undefined,first=validIndent(p.firstLineIndent)?p.firstLineIndent:undefined;
    const left=explicitLeft??(p.bullet&&p.dir!=='rtl'?(level+1)*27:undefined),right=explicitRight??(level&&p.dir==='rtl'?level*27:undefined);
    const physical=(left!==undefined?';margin-left:'+left+'px':'')+(right!==undefined?';margin-right:'+right+'px':'')+(first!==undefined?';text-indent:'+first+'px':'');
    const data=(level?` data-bullet-level="${level}"`:'')+(custom&&!numbered?` data-bullet-char="${esc(glyph)}"`:'')+(markInk?` data-mark-color="${markInk}"`:'')+(markSize?` data-mark-size="${markSize}"`:'')+(numbered?` data-number-format="${p.numberFormat}"`:'')+(numbered&&validNumberStart(p.numberStart)?` data-number-start="${p.numberStart}"`:'')+(explicitLeft!==undefined?` data-indent-left="${explicitLeft}"`:'')+(explicitRight!==undefined?` data-indent-right="${explicitRight}"`:'')+(first!==undefined?` data-first-line-indent="${first}"`:'');
    // Wcięcie z pliku: znak stoi na początku wiersza, a tekst równo za nim.
    const hang=p.bullet&&p.dir!=='rtl'&&(first??-27)<0?-(first??-27):undefined;
    const lead=p.runs.find(r=>r.t)??p.runs[0],list=hang!==undefined?`;text-indent:${-hang}px;--hang:${hang}px;--mark:${Math.round((lead?.size??18)*(markSize??1)*100)/100}px${markInk?';--mark-ink:'+markInk:lead?.color&&/^#[0-9a-f]{6}$/i.test(lead.color)?';--mark-ink:'+lead.color:''}`:custom?';display:list-item;list-style-position:inside;list-style-type:'+JSON.stringify(glyph+' '):'';
    const styles='text-align:'+String(p.align??'left')+spacing+physical+list;
    return `<p class="${p.bullet?(custom?'bul-custom':'bul')+(hang!==undefined?' bul-hang':''):''}"${hang!==undefined?` data-mark="${esc(glyph??'•')}"`:''}${p.dir?` dir="${p.dir}"`:''}${data} style="${esc(styles)}">${inner || '<span data-paker-empty-run="1">&#8203;</span>'}</p>`;
  }).join('');
}

/** Odczytuje akapity z edytowanego diva (computed style, więc działa też po execCommand). */
export function htmlToParas(root: HTMLElement): Para[] {
  const paras: Para[] = [];
  const blocks: HTMLElement[] = [];
  const kids = Array.from(root.childNodes);
  if (!kids.some((k) => k.nodeType === 1 && /^(P|DIV)$/.test((k as HTMLElement).tagName))) blocks.push(root);
  else for (const k of kids) {
    if (k.nodeType === 1 && /^(P|DIV)$/.test((k as HTMLElement).tagName)) blocks.push(k as HTMLElement);
    else if (k.textContent?.trim()) { const p = document.createElement('p'); p.append(k.cloneNode(true)); blocks.push(p); }
  }
  for (const b of blocks) {
    const runs: Run[] = [];
    // Browsers use <br> both for a manual line break and as the sole
    // placeholder in an empty contenteditable paragraph. Keep real breaks.
    const realText = (node: Node) => {
      const el = node.parentElement;
      const text = node.textContent ?? '';
      return el?.hasAttribute('data-paker-empty-run') && node === el.firstChild && text.startsWith('\u200b') ? text.slice(1) : text;
    };
    const walker = document.createTreeWalker(b, NodeFilter.SHOW_TEXT);
    let hasText = false;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) if (realText(node)) { hasText = true; break; }
    const emptyBreak = !hasText && b.querySelectorAll('br').length === 1;
    const append = (t: string, el: Element, keepEmpty = false) => {
        if (!t && !keepEmpty) return;
        const cs = getComputedStyle(el);
        const r: Run = { t };
        for(let ancestor:Element|null=el;ancestor&&b.contains(ancestor);ancestor=ancestor.parentElement){
          const lang=safeTextLanguage(ancestor.getAttribute('lang'));if(lang){r.lang=lang;break;}
        }
        const tracking=cs.letterSpacing;
        if(tracking?.endsWith('px')&&validTracking(parseFloat(tracking)))r.tracking=parseFloat(tracking);
        if (parseInt(cs.fontWeight, 10) >= 600 || cs.fontWeight === 'bold') r.b = true;
        if (cs.fontStyle === 'italic') r.i = true;
        // Inline decoration and baseline shifts can belong to a parent
        // formatting tag created by contenteditable, not the text's own span.
        for(let styleEl:Element|null=el;styleEl&&b.contains(styleEl);styleEl=styleEl.parentElement){
          const st=styleEl===el?cs:getComputedStyle(styleEl);
          const decoration=st.textDecorationLine||st.textDecoration||'';
          const kind=st.textDecorationStyle||'';
          const explicitInk=styleEl.getAttribute('data-underline-color');if(explicitInk&&/^#[0-9a-f]{6}$/i.test(explicitInk)){r.u=true;r.underlineColor=explicitInk.toLowerCase();}
          if(decoration.includes('underline')||styleEl.tagName==='U'){r.u=true;if(!r.underlineStyle){if(kind==='double')r.underlineStyle='double';else if(kind==='wavy')r.underlineStyle='wave';}if(!r.underlineColor&&st.textDecorationColor&&st.textDecorationColor!=='currentcolor'){const ink=toHex(st.textDecorationColor);if(/^#[0-9a-f]{6}$/i.test(ink)&&ink!==toHex(st.color))r.underlineColor=ink;}}
          if(decoration.includes('line-through')||['S','STRIKE','DEL'].includes(styleEl.tagName)){r.strike=true;if(kind==='double')r.strikeStyle='double';}
          if(!r.caps){if(st.textTransform==='uppercase')r.caps='all';else if(st.fontVariant==='small-caps')r.caps='small';}
          if(!r.highlight){
            const bg=st.backgroundColor||'';
            if(bg&&!/^(transparent|rgba\([^)]*,\s*0(?:\.0+)?\))$/i.test(bg)){
              const color=toHex(bg);if(/^#[0-9a-f]{6}$/i.test(color))r.highlight=color;
            }
          }
          const rawBaseline=styleEl.getAttribute('data-baseline');
          if(r.baseline===undefined&&rawBaseline!==null&&validScriptBaseline(Number(rawBaseline))){
            r.baseline=Number(rawBaseline);r.script=r.baseline>0?'super':r.baseline<0?'sub':undefined;
          }
          if(!r.script&&r.baseline===undefined){
            const shift=st.verticalAlign;
            if(shift==='super'||styleEl.tagName==='SUP')r.script='super';
            else if(shift==='sub'||styleEl.tagName==='SUB')r.script='sub';
          }
        }
        for(let link:Element|null=el;link&&b.contains(link);link=link.parentElement){
          const href=safeSlideHref(link.getAttribute('data-paker-link')??(link.tagName==='A'?link.getAttribute('href'):null));
          if(href){r.href=href;break;}
        }
        if (cs.color) r.color = toHex(cs.color);
        const fs = parseFloat(cs.fontSize);
        if (fs) r.size = Math.round(fs * 100) / 100;
        const ff = firstFontFamily(cs.fontFamily || '');
        if (ff && ff.toLowerCase() !== DEF_FONT.toLowerCase()) r.font = ff;
        const last = runs[runs.length - 1];
        if (last && JSON.stringify({ ...last, t: '' }) === JSON.stringify({ ...r, t: '' })) last.t += t; else runs.push(r);
    };
    const walk = (n: Node) => {
      if (n.nodeType === 3) {
        const el = n.parentElement!;
        // Only the marker from an originally empty run is synthetic.
        // Keep actual zero-width spaces in user content.
        append(realText(n), el, el.hasAttribute('data-paker-empty-run'));
      }
      else if (n.nodeName === 'BR') {
        if (!emptyBreak) append('\n', n.parentElement!);
      } else n.childNodes.forEach(walk);
    };
    b.childNodes.forEach(walk);
    const al = getComputedStyle(b).textAlign;
    if (!runs.length) append('', b.querySelector('[data-paker-empty-run]') ?? b, true);
    const p: Para = { runs: runs.length ? runs : [{ t: '', size: 18 }] };
    if (al === 'center' || al === 'right' || al === 'justify') p.align = al;
    const dir=b.getAttribute('dir')??root.getAttribute('dir');
    if(dir==='rtl'||dir==='ltr')p.dir=dir;
    else if(getComputedStyle(b).direction==='rtl')p.dir='rtl';
    if (b.classList.contains('bul')||b.classList.contains('bul-custom')){
      p.bullet=true;const level=Number(b.dataset.bulletLevel??0),glyph=safeBulletChar(b.dataset.bulletChar);
      if(validBulletLevel(level)&&level>0)p.bulletLevel=level;
      if(glyph&&glyph!=='•')p.bulletChar=glyph;
      if(/^#[0-9a-f]{6}$/i.test(b.dataset.markColor??''))p.markColor=b.dataset.markColor;
      if(validMarkSize(Number(b.dataset.markSize)))p.markSize=Number(b.dataset.markSize);
      const format=b.dataset.numberFormat,start=Number(b.dataset.numberStart);
      if(validNumberFormat(format)){p.numberFormat=format;if(validNumberStart(start))p.numberStart=start;}
    }
    for(const [key,field] of [['indentLeft','indentLeft'],['indentRight','indentRight'],['firstLineIndent','firstLineIndent']] as const){
      const raw=b.dataset[field];if(raw!==undefined){const value=Number(raw);if(validIndent(value))p[key]=value;}
    }
    const line=Number(b.style.lineHeight),fixed=parseFloat(b.style.lineHeight);
    if(b.style.lineHeight.endsWith('px')&&validFixedLineSpacing(fixed))p.lineSpacingPt=fixed;else if(b.style.lineHeight&&validLineSpacing(line))p.lineSpacing=line;
    for(const [key,css] of [['spaceBefore','marginTop'],['spaceAfter','marginBottom']] as const){
      const raw=b.style[css],value=parseFloat(raw);
      if(raw.endsWith('px')&&validParagraphSpace(value))p[key]=value;
    }
    paras.push(p);
  }
  return paras.length ? paras : [{ runs: [{ t: '', size: 18 }] }];
}

export async function mountSlides(root: HTMLElement, initial: File | null) {
  root.innerHTML = `
  <div class="writer slides">
    <div class="topbar">
      <a class="home" href="#/" title="Wróć do pakietu">Office <b>by Paker</b></a>
      <span class="appname" style="background:${ACCENT}">Prezentacje</span>
      <input id="title" class="doc-title" value="${T('Prezentacja bez nazwy')}" spellcheck="false">
      <div class="spacer"></div>
      <button class="btn" id="voice" title="Polecenia głosowe i dyktowanie punktów">🎙 Głos</button><button class="btn" id="slwiz" title="Kreator prezentacji: temat, liczba slajdów, styl">🎞 Kreator</button><button class="btn" id="ai" title="Asystent AI (własny klucz API)">✨ Asystent</button>
      <button class="btn" id="new">Nowa</button>
      <button class="btn" id="open">Otwórz…</button>
      <button class="btn" id="presenter" title="Widok prowadzącego: bieżący i następny slajd, notatki, zegar">🎤 Prowadzący</button>
      <button class="btn" id="play" title="Pokaz od bieżącego slajdu (Shift+F5)">▶ Pokaz</button>
      <div class="dd">
        <button class="btn primary" id="save" style="background:${ACCENT};border-color:${ACCENT}">Zapisz jako ▾</button>
        <div class="dd-menu" id="savemenu">
          <button data-fmt="pptx">Prezentacja PowerPoint (.pptx)</button>
          <button data-fmt="odp">Prezentacja OpenDocument (.odp)</button>
          <hr><button data-fmt="pdf">Drukuj… (także do PDF)</button>
        </div>
      </div>
      <input type="file" id="fileinput" hidden accept=".pptx,.pptm,.potx,.ppsx,.ppsm,.odp">
      <input type="file" id="imginput" multiple hidden accept="image/*"><input type="file" id="avinput" hidden accept="${AV_ACCEPT}">
    </div>
    <div class="toolbar">
      <button class="tb" id="undo" title="Cofnij (Ctrl+Z)">↶</button><button class="tb" id="redo" title="Ponów (Ctrl+Y)">↷</button><span class="sep"></span>
      <select id="layout" title="Nowy slajd"><option value="">＋ Nowy slajd…</option><option value="content">Tytuł i punkty</option><option value="title">Tytułowy</option><option value="two">Dwie kolumny</option><option value="picture">Obraz i opis</option><option value="section">Nagłówek sekcji</option><option value="blank">Pusty</option></select>
      <select id="theme" title="Motyw (kolory całej prezentacji)"><option value="">🎨 Motyw…</option>${THEMES.map((t) => `<option value="${t.id}">${t.name}</option>`).join('')}</select>
      <button class="tb txt" id="sl-dup" title="Duplikuj slajd">⧉ slajd</button><button class="tb txt" id="sl-del" title="Usuń slajd">✕ slajd</button>
      <button class="tb txt" id="sl-up" title="Przesuń slajd w górę">▲</button><button class="tb txt" id="sl-down" title="Przesuń slajd w dół">▼</button>
      <button class="tb txt" id="master" title="Slajd wzorcowy: tło i obiekty widoczne na wszystkich slajdach">▦ Wzorzec</button>
      <label class="tb colorbtn" title="Tło slajdu">▭<input type="color" id="bg" value="#ffffff"></label>
      <select id="trans" title="Przejście do tego slajdu w pokazie"><option value="">Przejście: brak</option><option value="fade">Zanikanie</option><option value="push">Przesunięcie</option><option value="zoom">Powiększenie</option><option value="wipe">Odsłanianie</option><option value="split">Rozsunięcie</option><option value="circle">Okrąg</option><option value="diamond">Romb</option><option value="plus">Krzyż</option><option value="blinds">Żaluzje</option><option value="checker">Szachownica</option><option value="randomBar">Losowe pasy</option><option value="dissolve">Mozaikowe przenikanie</option><option value="wedge">Klin</option><option value="wheel">Koło sektorowe</option><option value="cover">Nasuwanie</option></select><button class="tb txt" id="trans-all" title="Zastosuj to przejście do wszystkich slajdów">wszystkie</button><select id="anim" title="Animacja zaznaczonego obiektu w pokazie: wejście, wyróżnienie albo wyjście"><option value="">Animacja: brak</option>${(Object.keys(CLASS_LABEL) as (keyof typeof CLASS_LABEL)[]).map(c=>`<optgroup label="${T(CLASS_LABEL[c])}">${ANIMS.filter(a=>a.cls===c).map(a=>`<option value="${a.id}">${T(a.label)}</option>`).join('')}</optgroup>`).join('')}</select><span class="sep"></span>
      <button class="tb txt" id="add-text" title="Pole tekstowe">T pole</button>
      <button class="tb" id="add-rect" title="Prostokąt">▭</button><button class="tb" id="add-round" title="Zaokrąglony prostokąt">▢</button><button class="tb" id="add-ellipse" title="Elipsa">◯</button><button class="tb" id="add-tri" title="Trójkąt">△</button><button class="tb" id="add-dia" title="Romb">◇</button><button class="tb" id="add-rarr" title="Strzałka blokowa">⇨</button><button class="tb" id="add-darr" title="Strzałka blokowa w dół">⇩</button><button class="tb" id="add-uarr" title="Strzałka blokowa w górę">⇧</button><button class="tb" id="add-line" title="Linia">╱</button><button class="tb" id="add-arrow" title="Strzałka">↗</button><button class="tb txt" id="flip" title="Odwróć w pionie">⇅</button><button class="tb txt" id="flip-h" title="Odwróć w poziomie">⇄</button>
      <button class="tb txt" id="add-img" title="Wstaw obraz">🖼 obraz</button><button class="tb txt" id="add-av" title="Wstaw film lub dźwięk">🎬 film</button><span class="sep"></span>
      <select id="font" title="Czcionka">${FONTS.map((f) => `<option>${f}</option>`).join('')}</select>
      <select id="size" title="Rozmiar (pt)">${SIZES.map((s) => `<option ${s === 18 ? 'selected' : ''}>${s}</option>`).join('')}</select>
      <button class="tb" id="bold" title="Pogrubienie (Ctrl+B)"><b>B</b></button><button class="tb" id="italic" title="Pochylenie (Ctrl+I)"><i>I</i></button><button class="tb" id="underline" title="Podkreślenie (Ctrl+U)"><u>U</u></button><button class="tb" id="strike" title="Przekreślenie"><s>S</s></button><button class="tb" id="super" title="Indeks górny">x²</button><button class="tb" id="sub" title="Indeks dolny">x₂</button><button class="tb" id="link" title="Hiperłącze">🔗</button>
      <label class="tb colorbtn" title="Kolor tekstu">A<input type="color" id="color" value="#000000"></label>
      <label class="tb colorbtn hl" title="Wypełnienie obiektu">▇<input type="color" id="fill" value="#dd6b20"></label>
      <label class="tb colorbtn" title="Obrys obiektu">□<input type="color" id="line" value="#333333"></label><span class="sep"></span>
      <select id="line-width" title="Grubość obrysu (pt)"><option value="">Grubość obrysu</option><option value="0">Brak obrysu</option>${[0.5,1,1.5,2,3,4,6,8,12,16].map(width=>`<option value="${width}">${width} pt</option>`).join('')}</select>
      <button class="tb" id="al-left" title="Do lewej">≡</button><button class="tb" id="al-center" title="Wyśrodkuj">☰</button><button class="tb" id="al-right" title="Do prawej">≣</button><button class="tb" id="al-justify" title="Wyjustuj">☷</button><button class="tb" id="dir-ltr" title="Kierunek tekstu od lewej do prawej">¶→</button><button class="tb" id="dir-rtl" title="Kierunek tekstu od prawej do lewej">←¶</button>
      <button class="tb" id="bullet" title="Punktory">•≡</button><span class="sep"></span>
      <button class="tb" id="al-l" title="Wyrównaj obiekty do lewej (Shift+klik zaznacza kilka)">⇤</button><button class="tb" id="al-c" title="Wyśrodkuj poziomo">⇹</button><button class="tb" id="al-r" title="Wyrównaj do prawej">⇥</button><button class="tb" id="al-t" title="Wyrównaj do góry">⤒</button><button class="tb" id="al-m" title="Wyśrodkuj pionowo">⇕</button><button class="tb" id="al-b" title="Wyrównaj do dołu">⤓</button><button class="tb txt" id="dist-h" title="Rozmieść poziomo (min. 3 obiekty)">↔ rozmieść</button><button class="tb txt" id="dist-v" title="Rozmieść pionowo (min. 3 obiekty)">↕ rozmieść</button><button class="tb txt" id="grp" title="Grupuj zaznaczone obiekty">grupuj</button><button class="tb txt" id="ungrp" title="Rozgrupuj">rozgrupuj</button><span class="sep"></span>
      <button class="tb txt" id="front" title="Na wierzch">▲ wierzch</button><button class="tb txt" id="back" title="Na spód">▼ spód</button>
      <button class="tb txt" id="add-chart" title="Wstaw wykres (dwuklik edytuje dane)">📊 wykres</button><button class="tb txt" id="add-table" title="Wstaw tabelę">▦ tabela</button><span class="tablegrp" id="tblgrp"><button class="tb txt" id="tb-rowp" title="Dodaj wiersz (pod aktywną komórką)">+wiersz</button><button class="tb txt" id="tb-rowm" title="Usuń wiersz">−wiersz</button><button class="tb txt" id="tb-colp" title="Dodaj kolumnę (za aktywną komórką)">+kolumna</button><button class="tb txt" id="tb-colm" title="Usuń kolumnę">−kolumna</button><button class="tb txt" id="tb-even-cols" title="Rozłóż kolumny równomiernie">↔ kolumny</button><button class="tb txt" id="tb-even-rows" title="Rozłóż wiersze równomiernie">↕ wiersze</button><button class="tb txt" id="tb-header" title="Wiersz nagłówka" aria-pressed="false">Nagłówek</button></span>
      <button class="tb txt" id="el-dup" title="Duplikuj obiekt (Ctrl+D)">⧉ obiekt</button><button class="tb txt" id="el-del" title="Usuń obiekt (Del)">✕ obiekt</button>
    </div>
    <div class="slides-main">
      <div class="thumbs" id="thumbs"></div>
      <div class="stage-col"><div class="master-bar" id="masterbar" hidden>Edytujesz <b>slajd wzorcowy</b> – obiekty i tło pojawią się na wszystkich slajdach. <button class="btn" id="master-close">Zakończ</button></div><div class="stage-wrap" id="stagewrap"><div class="stage-frame" id="frame"><div class="stage" id="stage"></div><div class="handles" id="handles" hidden></div></div></div><div class="notes-pane"><label for="notes">Notatki prelegenta</label><textarea id="notes" rows="3" placeholder="Notatki do tego slajdu (widoczne w widoku prowadzącego, zapisują się w PPTX)"></textarea></div></div>
    </div>
    <div class="statusbar"><span id="stats"></span><span class="spacer"></span><span id="saved"></span></div>
  </div>`;

  const $ = <T extends HTMLElement>(id: string) => root.querySelector<T>('#' + id)!;
  const stage = $('stage'), frame = $('frame'), handles = $('handles'), thumbs = $('thumbs'), wrap = $('stagewrap');
  const title = $<HTMLInputElement>('title');

  let deck: Deck = newDeck();
  let wizardStarter = JSON.stringify(deck);
  let baseline = '';
  const saves = documentSaves();
  let lastFmt: 'pptx' | 'odp' = 'pptx';
  const state = () => JSON.stringify({ deck, title: title.value, fmt: lastFmt });
  let cur = 0;
  let sel: string | null = null;
  let multi = new Set<string>(); // zaznaczenie wielu obiektów (Shift+klik, grupy)
  const selIds = (): string[] => (multi.size > 1 ? [...multi] : sel ? [sel] : []);
  const selEls = () => slide().els.filter((e) => selIds().includes(e.id));
  let editing: string | null = null;
  let scale = 1;
  type Snapshot = { json: string; media: Deck['media'] };
  let clip: ObjectClip | null = null;
  let menuFallback = false;
  const undo: Snapshot[] = [];
  const redo: Snapshot[] = [];
  let masterMode = false;
  const collapsed = new Set<string>();
  function mediaOf(elements: El[]) {
    const media: Deck['media'] = {};
    for (const e of elements) for (const k of [e.img, e.av?.media]) if (k && deck.media[k]) media[k] = deck.media[k];
    return media;
  }
  // History shares immutable image strings instead of serializing them per edit.
  const usedMedia = () => {
    const media = mediaOf([...deck.slides, ...(deck.tpl?.layouts.flatMap(l => l.slide ?? []) ?? [])].flatMap(sl => sl.els).concat(deck.master?.els ?? []));
    for (const sl of [...deck.slides, ...(deck.tpl?.layouts.flatMap(l => l.slide ?? []) ?? [])]) if (sl.bgImg && deck.media[sl.bgImg]) media[sl.bgImg] = deck.media[sl.bgImg];
    return media;
  };
  const snap = (): Snapshot => ({
    json: JSON.stringify({ w:deck.w,h:deck.h,slides: deck.slides, master: deck.master, cur, masterMode }),
    media: usedMedia()
  });

  const slide = () => (masterMode ? (deck.master ??= { els: [] }) : deck.slides[cur]);
  let syncMetaFn: () => void = () => {};
  const selEl = () => slide().els.find((e) => e.id === sel) ?? null;

  function liveEdit(id: string, el: El): Partial<El> | undefined {
    const node = Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(item => item.dataset.id === id);
    if (!node) return;
    if (el.type === 'table') {
      const rows = Array.from(node.querySelectorAll<HTMLTableRowElement>('table.editing tr'));
      if (rows.length) return { cells: rows.map((row,ri) => {
        // Scalona tabela ma w wierszu mniej pól, więc kolumnę podaje samo pole.
        const values:string[] = row.cells.length===(el.cells?.[ri]?.length ?? 0) ? [] : [...(el.cells?.[ri] ?? [])];
        for(const [i,td] of Array.from(row.cells).entries()){const at=Number(td.dataset.c ?? i);while(values.length<at)values.push('');values[at]=cellText(td);}
        function cellText(td:HTMLTableCellElement){return td.childElementCount===0 ? (td.textContent ?? '') : (td.innerText ?? td.textContent ?? '').replace(/\n+$/, '');}
        const originalLength = el.cells?.[ri]?.length ?? 0;
        while(values.length>originalLength && values[values.length-1]==='') values.pop();
        return values;
      }) };
    } else {
      const text = node.querySelector<HTMLElement>('.txt.editing');
      if (text) return { paras: htmlToParas(text) };
    }
  }
  function draftState() {
    const current = editing && slide().els.find(el => el.id === editing);
    const patch = current && liveEdit(current.id, current);
    const saved = {deck, title:title.value, fmt:lastFmt, cur, masterMode};
    return patch ? JSON.stringify(saved, (_, value) => value === current ? {...current, ...patch} : value) : JSON.stringify(saved);
  }
  const drafts = draftQueue(() => {
    const full = draftState();
    try { localStorage.setItem(DRAFT_KEY, full); }
    catch (e) {
      // Szablon z pliku i filmy bywają większe niż miejsce na szkic – wtedy zapisujemy sam układ i treść slajdów.
      const heavy = new Set(deck.slides.flatMap(sl => sl.els).flatMap(x => x.av?.media ?? []));
      if (!deck.tpl && !deck.keep && !heavy.size) throw e;
      const d = JSON.parse(full); delete d.deck.tpl; delete d.deck.keep; for (const k of heavy) delete d.deck.media[k];
      localStorage.setItem(DRAFT_KEY, JSON.stringify(d));
    }
    $('saved').textContent = 'Zapisano roboczo';
  }, 600, () => {
    $('saved').textContent = 'Błąd zapisu szkicu';
    toast(root, 'Nie udało się zapisać szkicu. Zapisz plik ręcznie.');
  });
  stage.addEventListener('input', () => { if (editing) drafts.schedule(); });
  stage.addEventListener('click',e=>{if(e.target instanceof Element&&e.target.closest('.txt.editing a[href]'))e.preventDefault();});
  stage.addEventListener('auxclick',e=>{if(e.target instanceof Element&&e.target.closest('.txt.editing a[href]'))e.preventDefault();});
  const draftSave = () => { drafts.schedule(); drafts.flush(); };
  /** Zatwierdza zmianę do historii; wywołuj po każdej zmianie modelu. */
  function commit(before: Snapshot) {
    if (slide()?.els.some((e) => e.ends)) {
      const was = JSON.parse(before.json) as Pick<Deck, 'slides' | 'master'>, old = new Map([...was.slides, ...(was.master ? [was.master] : [])].flatMap((s) => s.els.map((e) => [e.id, e] as const)));
      settleLines(slide().els, (id) => old.get(id));
    }
    const after = snap();
    if (before.json === after.json) return;
    deck.media = after.media;
    undo.push(before); if (undo.length > 100) undo.shift();
    redo.length = 0;
    drafts.schedule();
  }
  const act = (fn: () => void) => { finishEdit(); const b = snap(); fn(); commit(b); render(); };

  function restore(s: Snapshot) {
    deck.media = { ...s.media };
    const o = JSON.parse(s.json); deck.w=o.w;deck.h=o.h;masterMode = o.masterMode; deck.slides = o.slides; deck.master = o.master; cur = Math.min(o.cur, deck.slides.length - 1); sel = null; multi.clear(); editing = null; render();
    drafts.schedule();
  }
  function doUndo() { finishEdit(); const p = undo.pop(); if (p === undefined) return; redo.push(snap()); restore(p); }
  function doRedo() { finishEdit(); const p = redo.pop(); if (p === undefined) return; undo.push(snap()); restore(p); }

  // ---------- render ----------
  function fit() {
    const pad = isPhone() ? 16 : 48;
    const w = wrap.clientWidth - pad, h = wrap.clientHeight - pad;
    scale = Math.max(0.2, Math.min(w / deck.w, h / deck.h, 1.6));
    frame.style.width = deck.w * scale + 'px';
    frame.style.height = deck.h * scale + 'px';
    stage.style.transform = `scale(${scale})`;
  }
  function renderStage() {
    paintSlide(stage, deck, slide(), editing ?? undefined);
    if (editing) {
      const id = editing, owner = slide();
      const d = Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(node => node.dataset.id === id);
      const el = owner.els.find(e => e.id === id);
      if (!el || !d) editing = null;
      else if (el.type !== 'table') {
        const ed = document.createElement('div');
        ed.className = 'txt editing'; ed.contentEditable = 'true'; ed.dataset.anchor = el.anchor ?? 'top';
        ed.innerHTML = parasToHtml(el.paras ?? [],true);applyTextInsets(ed,el);
        d.appendChild(ed);
        setTimeout(() => {
          if (disposed || !ed.isConnected || editing !== id || slide() !== owner) return;
          ed.focus(); const r = document.createRange(); r.selectNodeContents(ed); getSelection()?.removeAllRanges(); getSelection()?.addRange(r);
        }, 0);
      }
    }
    drawHandles();
  }
  const thumbBox = (s: Slide) => {
    const k = 168 / deck.w;
    const inner = document.createElement('div'); inner.className = 'stage thumbstage';
    inner.style.transform = `scale(${k})`;
    paintSlide(inner, deck, s);
    const box = document.createElement('div'); box.className = 'thumbbox'; box.style.height = deck.h * k + 'px'; box.append(inner);
    return box;
  };
  function sectionHead(id: string, name: string, count: number, first: boolean, last: boolean) {
    const h = document.createElement('div');
    h.className = 'sec-head'; h.dataset.sec = id;
    const owner=deck;
    const live=()=>!disposed&&root.isConnected&&root.contains(h)&&!masterMode&&deck===owner&&owner.slides.some(s=>s.section?.id===id);
    h.innerHTML = `<button type="button" data-a="fold" title="Zwiń / rozwiń" aria-label="Zwiń / rozwiń sekcję" aria-expanded="${!collapsed.has(id)}">${collapsed.has(id) ? '▸' : '▾'}</button><span title="Dwuklik zmienia nazwę">${esc(name)} (${count})</span>` +
      `<button type="button" data-a="up" title="Przesuń sekcję w górę" aria-label="Przesuń sekcję w górę"${first ? ' disabled' : ''}>▲</button><button type="button" data-a="down" title="Przesuń sekcję w dół" aria-label="Przesuń sekcję w dół"${last ? ' disabled' : ''}>▼</button><button type="button" data-a="del" title="Usuń sekcję (slajdy zostają)" aria-label="Usuń sekcję (slajdy zostają)">✕</button>`;
    h.addEventListener('click', (e) => {
      const button = (e.target as HTMLElement).closest<HTMLButtonElement>('button');
      if(!live()||!button||button.disabled)return;
      const a = button.dataset.a;
      if (a === 'fold') {
        const hadFocus=document.activeElement===h.querySelector('[data-a="fold"]');
        if (!collapsed.delete(id)) collapsed.add(id);
        renderThumbs();
        if(hadFocus)Array.from(thumbs.querySelectorAll<HTMLElement>('.sec-head'))
          .find(node=>node.dataset.sec===id)?.querySelector<HTMLButtonElement>('[data-a="fold"]')?.focus();
      }
      else if (a === 'up' || a === 'down') act(() => { cur = moveSection(deck, id, a === 'up' ? -1 : 1); sel = null; });
      else if (a === 'del') act(() => removeSection(deck, id));
    });
    const label=h.querySelector('span')!;
    label.tabIndex=0;
    label.setAttribute('role','button');
    label.setAttribute('aria-label',T('Zmień nazwę sekcji…')+': '+name);
    label.addEventListener('dblclick', () => {if(live())void renameSectionDialog(id);});
    label.addEventListener('keydown',e=>{
      if(!live()||(e.key!=='Enter'&&e.key!==' '))return;
      e.preventDefault();e.stopPropagation();
      if(!e.repeat)void renameSectionDialog(id);
    });
    return h;
  }
  const askSectionName = async (value: string) => (await dialog(root, 'Sekcja', [{ label: 'Nazwa sekcji', value }]))?.[0]?.trim();
  async function renameSectionDialog(id: string) {
    const owner=deck, source=owner.slides.find(s=>s.section?.id===id), section=source?.section;
    if (!source || !section || masterMode) return;
    const n=await askSectionName(section.name);
    if (n && !disposed && root.isConnected && !masterMode && deck===owner &&
        owner.slides.includes(source) && source.section===section) act(()=>renameSection(owner,id,n));
  }
  async function renameSlideDialog() {
    const owner=deck,target=slide();
    if(masterMode)return;
    const name=(await dialog(root,'Zmień nazwę slajdu…',[{label:'Nazwa',value:target.name??''}]))?.[0]?.trim();
    if(name===undefined||disposed||!root.isConnected||masterMode||deck!==owner||!owner.slides.includes(target))return;
    if((target.name??'')!==name)act(()=>{if(name)target.name=name;else delete target.name;});
  }
  // Context menu callbacks can outlive a slide/selection change (keyboard,
  // voice, queued UI action). They must not edit a different target.
  function scopedSlideMenu(x:number,y:number,items:CtxEntry[],guardSelection=false){
    const owner=deck,target=slide(),mode=masterMode,selection=guardSelection?selEls():null;
    const valid=()=>!disposed&&root.isConnected&&deck===owner&&masterMode===mode&&slide()===target&&
      (!selection||(()=>{const current=selEls();return current.length===selection.length&&selection.every(el=>current.includes(el));})());
    showCtxMenu(x,y,items.map((entry):CtxEntry=>entry==='-'?entry:[entry[0],()=>{if(valid())return entry[1]();}]));
  }
  let draggedSlide: {owner:Deck;source:Slide}|null=null;
  function renderThumbs() {
    thumbs.innerHTML = '';
    if (masterMode) {
      const w = document.createElement('div'); w.className = 'thumb cur';
      const n = document.createElement('span'); n.className = 'num'; n.textContent = 'Wzorzec';
      w.append(n, thumbBox(slide()));
      thumbs.appendChild(w);
      return;
    }
    const runs = sectionRuns(deck);
    deck.slides.forEach((s, i) => {
      const r = runs.findIndex((x) => x.from === i);
      if (r >= 0 && s.section) thumbs.appendChild(sectionHead(s.section.id, s.section.name, runs[r].to - runs[r].from, r === 0, r === runs.length - 1));
      if (s.section && collapsed.has(s.section.id)) return;
      const w = document.createElement('div');
      w.className = 'thumb' + (i === cur ? ' cur' : '');
      w.draggable = true; w.dataset.i = String(i);
      w.tabIndex=0;
      w.setAttribute('role','button');
      w.setAttribute('aria-label',T('Slajd')+' '+(i+1)+(s.name?' — '+s.name:'')+(s.hidden?' — '+T('Pomijany w pokazie'):''));
      if(s.name)w.title=s.name;
      if(s.hidden){w.style.opacity='0.65';w.title=(s.name?s.name+' — ':'')+T('Pomijany w pokazie');}
      if(i===cur)w.setAttribute('aria-current','true');
      const n = document.createElement('span'); n.className = 'num'; n.textContent = String(i + 1);
      w.append(n, thumbBox(s));
      const owner=deck;
      const live=()=>!disposed&&root.isConnected&&root.contains(w)&&!masterMode&&deck===owner&&owner.slides[i]===s;
      const activate=(focus:boolean)=>{
        if(!live())return;
        finishEdit();
        if(disposed||masterMode||deck!==owner||owner.slides[i]!==s)return;
        cur=i;sel=null;render();
        if(focus)thumbs.querySelector<HTMLElement>('.thumb[data-i="'+i+'"]')?.focus();
      };
      w.addEventListener('click', () => activate(document.activeElement===w));
      w.addEventListener('keydown',e=>{
        if(!live())return;
        if(e.key==='Enter'||e.key===' '){e.preventDefault();e.stopPropagation();if(!e.repeat)activate(true);return;}
        if(e.key==='F2'){e.preventDefault();e.stopPropagation();if(!e.repeat){activate(true);void renameSlideDialog();}return;}
        if(!e.altKey&&(e.key==='Delete'||((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='d'))){
          e.preventDefault();e.stopPropagation();
          if(!e.repeat){
            activate(true);
            if(!disposed&&!masterMode&&deck===owner&&owner.slides[i]===s&&cur===i){
              $(e.key==='Delete'?'sl-del':'sl-dup').click();
              const visible=Array.from(thumbs.querySelectorAll<HTMLElement>('.thumb[data-i]'));
              const target=visible.find(node=>Number(node.dataset.i)===cur)??visible.reduce<HTMLElement|undefined>((best,node)=>
                !best||Math.abs(Number(node.dataset.i)-cur)<Math.abs(Number(best.dataset.i)-cur)?node:best,undefined);
              target?.focus({preventScroll:true});
            }
          }
          return;
        }
        if(e.key==='ContextMenu'||(e.key==='F10'&&e.shiftKey)){
          e.preventDefault();e.stopPropagation();
          if(!e.repeat){const rect=w.getBoundingClientRect();openThumbMenu(rect.left,rect.bottom,true);}
          return;
        }
        if(!['ArrowUp','ArrowDown','Home','End'].includes(e.key))return;
        e.preventDefault();e.stopPropagation();
        const visible=Array.from(thumbs.querySelectorAll<HTMLElement>('.thumb[data-i]'));
        const pos=visible.indexOf(w);
        const j=e.key==='Home'?0:e.key==='End'?visible.length-1:e.key==='ArrowUp'?Math.max(0,pos-1):Math.min(visible.length-1,pos+1);
        const index=Number(visible[j]?.dataset.i);
        if(Number.isInteger(index)&&index!==i){
          finishEdit();
          if(disposed||masterMode||deck!==owner||!owner.slides[index])return;
          cur=index;sel=null;render();
          thumbs.querySelector<HTMLElement>('.thumb[data-i="'+index+'"]')?.focus();
        }
      });
      const openThumbMenu=(x:number,y:number,keyboard=false)=>{
        if(!live())return;
        if(keyboard||cur!==i)activate(keyboard);
        if(disposed||masterMode||deck!==owner||owner.slides[i]!==s||cur!==i)return;
        scopedSlideMenu(x,y, [
          ['Zmień nazwę slajdu…', () => renameSlideDialog()], ['Duplikuj slajd', () => $('sl-dup').click()], ['Usuń slajd', () => $('sl-del').click()], '-',
          ['Przesuń w górę', () => $('sl-up').click()], ['Przesuń w dół', () => $('sl-down').click()], '-',
          ['Nowy slajd: tytuł i punkty', newSlide('content')],
          ['Nowy slajd: pusty', newSlide('blank')], '-',
          [deck.slides[i].hideMaster ? 'Pokaż wzorzec na tym slajdzie' : 'Ukryj wzorzec na tym slajdzie', () => act(() => { const s = slide(); if (s.hideMaster) delete s.hideMaster; else s.hideMaster = true; })],
          [s.hidden?'Włącz w pokazie':'Pomiń w pokazie',()=>act(()=>{s.hidden=s.hidden?undefined:true;})],
          ...(s.transition?[['Szybkość przejścia…',transitionSpeedDialog] as CtxEntry]:[]),
          ...(s.transition==='push'||s.transition==='wipe'?[['Kierunek przejścia…',transitionDirectionDialog] as CtxEntry]:[]),
          ...(s.transition==='zoom'?[['Kierunek powiększenia…',zoomDirectionDialog] as CtxEntry]:[]),
          ...(s.transition==='split'?[['Oś rozsunięcia…',splitOrientationDialog] as CtxEntry,['Kierunek rozsunięcia…',splitDirectionDialog] as CtxEntry]:[]),
          ...(isPatternTransition(s.transition)?[['Orientacja wzoru…',patternOrientationDialog] as CtxEntry]:[]),
          ...(s.transition==='wheel'?[['Liczba sektorów…',wheelSpokesDialog] as CtxEntry]:[]),
          ...(s.transition==='cover'?[['Kierunek nasuwania…',coverDirectionDialog] as CtxEntry]:[]),
          ['Automatyczne przejście…',advanceDialog],
          ['Rozpocznij pokaz od tego slajdu', () => $('play').click()],
          ['Pokaz w oknie od tego slajdu', () => play(cur,false,false)],
          ['Widok prowadzącego w oknie od tego slajdu',()=>play(cur,true,false)],
        ]);
        if(keyboard)document.querySelector<HTMLElement>('.ctxmenu [role="menuitem"]')?.focus({preventScroll:true});
      };
      w.addEventListener('contextmenu',e=>{if(live()){e.preventDefault();openThumbMenu(e.clientX,e.clientY);}});
      w.addEventListener('dragstart', (e) => {
        if(!e.dataTransfer)return;
        draggedSlide={owner:deck,source:s};
        e.dataTransfer.setData('text/slide', String(i));
      });
      w.addEventListener('dragend',()=>{draggedSlide=null;});
      w.addEventListener('dragover', (e) => {if(draggedSlide?.owner===deck)e.preventDefault();});
      w.addEventListener('drop', (e) => {
        e.preventDefault(); e.stopPropagation();
        const drag=draggedSlide;draggedSlide=null;
        if(!drag||drag.owner!==deck||masterMode||disposed)return;
        const from=deck.slides.indexOf(drag.source),to=deck.slides.indexOf(s);
        if(from<0||to<0||from===to)return;
        act(()=>{const sec=s.section;const [m]=deck.slides.splice(from,1);m.section=sec;deck.slides.splice(to,0,m);cur=to;sel=null;multi.clear();});
      });
      thumbs.appendChild(w);
    });
  }
  let renderedSlide: ReturnType<typeof slide> | undefined;
  function render() {
    // IDs can repeat across imported slides; selections belong to the slide
    // object, not just the ID. Never carry a selection into another slide.
    const current=slide();
    if(renderedSlide!==current||!sel||!current.els.some(e=>e.id===sel)){
      sel=null;multi.clear();
    }else{
      const ids=new Set(current.els.map(e=>e.id));
      for(const id of multi)if(!ids.has(id))multi.delete(id);
    }
    renderedSlide=current;
    fit(); renderStage(); renderThumbs(); syncTools(); syncMetaFn();
    $('stats').textContent = masterMode ? 'Slajd wzorcowy' : `Slajd ${cur + 1} z ${deck.slides.length}${current.name?' — '+current.name:''}`;
  }
  const refreshStageAndThumb = () => { renderStage(); renderThumbs(); syncTools(); };

  const HND = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
  function drawHandles() {
    for(const mark of stage.querySelectorAll<HTMLElement>('[data-slide-search-text]')){const parent=mark.parentNode;mark.replaceWith(...mark.childNodes);parent?.normalize();}
    for(const node of stage.querySelectorAll<HTMLElement>('[data-slide-search-hit]')){delete node.dataset.slideSearchHit;node.style.outline='';node.style.outlineOffset='';}
    if (multi.size) multi = new Set([...multi].filter((id) => slide().els.some((x) => x.id === id)));
    const e = selEl();
    stage.querySelectorAll('.msel').forEach((n) => n.classList.remove('msel'));
    if (multi.size > 1) multi.forEach((id) => Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(node => node.dataset.id === id)?.classList.add('msel'));
    if (!e || editing || multi.size > 1) { handles.hidden = true; return; }
    handles.hidden = false;
    handles.style.transform=canRotate(e.type)&&validRotation(e.rotation)?`rotate(${e.rotation}deg)`:'';
    handles.style.transformOrigin='center center';
    Object.assign(handles.style, { left: e.x * scale + 'px', top: e.y * scale + 'px', width: e.w * scale + 'px', height: e.h * scale + 'px' });
    if (isLine(e.type)) { // linia ma uchwyty tylko na końcach; przyczepiony koniec jest wypełniony
      const spot = (h: string, far: boolean) => `<i class="h${e.ends?.[far ? 'to' : 'from'] ? ' tied' : ''}" data-h="${h}" data-end="${far ? 'to' : 'from'}" style="left:${!!e.fh !== far ? 100 : 0}%;top:${!!e.fv !== far ? 100 : 0}%"></i>`;
      const corner = (far: boolean) => (e.h ? (!!e.fv !== far ? 's' : 'n') : '') + (e.w ? (!!e.fh !== far ? 'e' : 'w') : '');
      handles.innerHTML = spot(corner(false), false) + spot(corner(true), true);
      return;
    }
    handles.innerHTML = HND.map((h) => `<i class="h ${h}" data-h="${h}"></i>`).join('');
  }

  function syncTools() {
    const e = selEl();
    $<HTMLSelectElement>('anim').value = e?.anim ?? ''; ($('anim') as HTMLSelectElement).disabled = !e;
    $('tblgrp').style.display = e?.type === 'table' ? '' : 'none';
    for(const id of ['flip','flip-h'])($<HTMLButtonElement>(id)).disabled=selEls().length<2&&(!e||!canFlip(e.type));
    $('tb-header').setAttribute('aria-pressed', String(e?.type === 'table' && !!e.hdr));
    $('tb-header').classList.toggle('active', e?.type === 'table' && !!e.hdr);
    const r = e?.paras?.[0]?.runs[0];
    const size = $<HTMLSelectElement>('size');
    size.querySelector('[data-imported-size]')?.remove();
    const currentSize = e?.type==='table' ? String(e.fs ?? 18) : r ? String(r.size ?? 18) : '';
    if (currentSize) {
      if (!Array.from(size.options).some(option=>option.value===currentSize)) {
        const option=document.createElement('option');
        option.value=currentSize;option.textContent=currentSize;option.dataset.importedSize='1';size.append(option);
      }
      size.value=currentSize;
    }
    const on = (id: string, v: boolean) => $(id).classList.toggle('active', v);
    const runs=selEls().flatMap(item=>(item.paras??[]).flatMap(p=>p.runs));
    for(const [id,key] of [['bold','b'],['italic','i'],['underline','u'],['strike','strike']] as const){
      const any=runs.some(run=>!!run[key]),all=runs.length>0&&runs.every(run=>!!run[key]);
      on(id,all);
      $(id).setAttribute('aria-pressed',all?'true':any?'mixed':'false');
    }
    for(const mode of ['super','sub'] as const){
      const any=runs.some(run=>run.script===mode),all=runs.length>0&&runs.every(run=>run.script===mode);
      on(mode,all);$(mode).setAttribute('aria-pressed',all?'true':any?'mixed':'false');
    }
    on('al-left', !e?.paras?.[0]?.align || e.paras[0].align === 'left'); on('al-center', e?.paras?.[0]?.align === 'center'); on('al-right', e?.paras?.[0]?.align === 'right'); on('al-justify',e?.paras?.[0]?.align==='justify');
    const paragraphs=selEls().flatMap(e=>e.paras??[]);
    for(const dir of ['ltr','rtl'] as const){
      const onAll=paragraphs.length>0&&paragraphs.every(p=>(p.dir??'ltr')===dir);
      const any=paragraphs.some(p=>(p.dir??'ltr')===dir);
      on('dir-'+dir,onAll);$('dir-'+dir).setAttribute('aria-pressed',onAll?'true':any?'mixed':'false');
    }
    on('bullet', !!e?.paras?.[0]?.bullet);
    const font = $<HTMLSelectElement>('font');
    font.querySelector('[data-imported-font]')?.remove();
    if (r && e?.type!=='table') {
      const family = r.font ?? DEF_FONT;
      if (!Array.from(font.options).some(option=>option.value===family)) {
        const option=document.createElement('option');
        option.value=family;option.textContent=family;option.dataset.importedFont='1';font.append(option);
      }
      font.value=family;
      if (r.color) $<HTMLInputElement>('color').value = r.color;
    }
    $<HTMLInputElement>('bg').value = slideBg(deck, slide());
    if (e?.fill) $<HTMLInputElement>('fill').value = e.fill;
    if (e?.line) $<HTMLInputElement>('line').value = e.line;
    const width=$<HTMLSelectElement>('line-width'),outlines=selEls().filter(el=>el.type!=='chart');
    width.querySelector('[data-imported-width]')?.remove();
    const widths=outlines.map(el=>isLine(el.type)?el.lineW??3:el.type==='table'?el.lineW??1:el.line?el.lineW??1:0);
    const val=widths.length&&widths.every(v=>Number.isFinite(v)&&v===widths[0])?String(widths[0]):'';
    if(val&&!Array.from(width.options).some(option=>option.value===val)){
      const custom=document.createElement('option');custom.value=val;custom.textContent=val+' pt';custom.dataset.importedWidth='1';width.append(custom);
    }
    width.value=val;width.disabled=!outlines.length;
  }

  // ---------- edycja tekstu ----------
  function finishEdit() {
    commitNotes();
    if (!editing) return;
    const id = editing; editing = null;
    const el = slide().els.find(e => e.id === id);
    const patch = el && liveEdit(id, el);
    if (el && patch) {
      const before = snap();
      Object.assign(el, patch);
      commit(before);
    }
    renderStage(); renderThumbs();
  }
  function startEdit(id: string, cell?:{r:number;c:number}) {
    const el = slide().els.find((e) => e.id === id);
    if (!el || el.type === 'image') return;
    if (isLine(el.type)) {
      toast(root,'Aby opisać linię lub strzałkę, wstaw pole tekstowe obok niej.');
      return;
    }
    if (el.type !== 'chart') { editing = id; sel = id; }
    if (el.type === 'chart') { void editChart(el); return; }
    if (el.type === 'table') {
      const owner = slide();
      renderStage(); syncTools();
      setTimeout(() => {
        if (disposed || !stage.isConnected || editing !== id || slide() !== owner) return;
        const shape=Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(node => node.dataset.id === id);
        const target=cell?shape?.querySelector<HTMLElement>(`td[data-r="${cell.r}"][data-c="${cell.c}"][contenteditable]`):undefined;
        (target??shape?.querySelector<HTMLElement>('td[contenteditable]'))?.focus();
      }, 0);
      return;
    }
    if (!el.paras?.length) el.paras = [{ runs: [{ t: '', size: 24 }] }];
    renderStage();
  }
  // Odstępy między akapitami w contenteditable: używamy <p>.
  try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch { /* ignoruj */ }

  /** Zmienia styl wszystkich przebiegów zaznaczonego obiektu (poza trybem edycji). */
  function styleAll(fn: (r: Run) => void, pfn?: (p: Para) => void) {
    const selected = selEls(); if (!selected.length) return;
    act(() => { for (const e of selected) for (const p of e.paras ?? []) { pfn?.(p); p.runs.forEach(fn); } });
  }
  const tool = (id: string, fn: () => void) => $(id).addEventListener('click', fn);
  root.querySelectorAll<HTMLElement>('.toolbar button').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));

  function fmtToggle(cmd: string, key: 'b' | 'i' | 'u' | 'strike') {
    if (editing) { document.execCommand(cmd); return; }
    const runs = selEls().flatMap(e => (e.paras ?? []).flatMap(p=>p.runs));
    if (!runs.length) return;
    const on = runs.every(r=>!!r[key]);
    styleAll((r) => { r[key] = !on || undefined; });
  }
  tool('bold', () => fmtToggle('bold', 'b')); tool('italic', () => fmtToggle('italic', 'i')); tool('underline', () => fmtToggle('underline', 'u'));
  tool('strike',()=>fmtToggle('strikeThrough','strike'));
  tool('link',async()=>{
    const owner=deck,target=slide(),mode=masterMode,id=editing;
    const ed=id?stage.querySelector<HTMLElement>('.txt.editing'):null;
    const selected=selEls();
    const runs=selected.flatMap(e=>(e.paras??[]).flatMap(p=>p.runs));
    const selection=getSelection();
    const range=ed&&selection?.rangeCount?selection.getRangeAt(0).cloneRange():null;
    if(id&&(!ed||!range||range.collapsed||!ed.contains(range.commonAncestorContainer))){
      toast(root,'Zaznacz tekst, aby dodać hiperłącze.');return;
    }
    if(!id&&!runs.length)return;
    const node=range?.startContainer;
    const initial=ed?(node?.nodeType===1?node as Element:node?.parentElement)?.closest('a[href]')?.getAttribute('href')??'':runs[0]?.href??'';
    const result=await dialog(root,'Hiperłącze',[{label:'Adres URL (pusty usuwa hiperłącze)',value:initial}]);
    if(!result||disposed||!root.isConnected||deck!==owner||masterMode!==mode||slide()!==target||editing!==id)return;
    const value=result[0].trim(),href=safeSlideHref(value);
    if(value&&!href){toast(root,'Niepoprawny lub niedozwolony adres hiperłącza.');return;}
    if(ed&&range){
      if(!root.contains(ed)||!ed.contains(range.commonAncestorContainer))return;
      ed.focus();const sel=getSelection();sel?.removeAllRanges();sel?.addRange(range);
      try{document.execCommand(href?'createLink':'unlink',false,href);}catch{/* unsupported browser */}
      drafts.schedule();return;
    }
    const now=selEls();if(now.length!==selected.length||selected.some(e=>!now.includes(e)))return;
    styleAll(r=>{r.href=href;});
  });
  const toggleScript=(mode:'super'|'sub')=>{
    if(editing){document.execCommand(mode==='super'?'superscript':'subscript');return;}
    const runs=selEls().flatMap(e=>(e.paras??[]).flatMap(p=>p.runs));
    if(runs.length){const on=runs.every(r=>r.script===mode);styleAll(r=>{r.script=on?undefined:mode;delete r.baseline;});}
  };
  tool('super',()=>toggleScript('super'));tool('sub',()=>toggleScript('sub'));
  $<HTMLInputElement>('color').addEventListener('input', (ev) => {
    const v = (ev.target as HTMLInputElement).value;
    if (editing) { document.execCommand('styleWithCSS', false, 'true'); document.execCommand('foreColor', false, v); } else styleAll((r) => { r.color = v; });
  });
  $<HTMLSelectElement>('size').addEventListener('change', (ev) => {
    const v = Number((ev.target as HTMLSelectElement).value);
    if (!Number.isFinite(v) || v<=0) return;
    const table=selEl();
    if (editing && table?.type==='table') { act(()=>{table.fs=v;});return; }
    if (editing) {
      const d = stage.querySelector<HTMLElement>('.txt.editing');
      if (d) {
        // Contenteditable can contain plain text or formatting elements (not
        // just spans), particularly after paste or typing in a new paragraph.
        d.style.fontSize = v + 'px';
        d.querySelectorAll<HTMLElement>('*').forEach(el => { el.style.fontSize = v + 'px'; });
        drafts.schedule();
      }
      return;
    }
    const selected=selEls();
    if(selected.length)act(()=>{for(const e of selected){if(e.type==='table')e.fs=v;else for(const p of e.paras??[])for(const r of p.runs)r.size=v;}});
  });
  $<HTMLSelectElement>('font').addEventListener('change', (ev) => {
    const v = (ev.target as HTMLSelectElement).value;
    if (editing) { document.execCommand('fontName', false, v); return; }
    styleAll((r) => { r.font = v === DEF_FONT ? undefined : v; });
  });
  const align = (a: Para['align']) => {
    if (editing) { document.execCommand(a === 'center' ? 'justifyCenter' : a === 'right' ? 'justifyRight' : a==='justify'?'justifyFull':'justifyLeft'); return; }
    styleAll(() => undefined, (p) => { p.align = a === 'left' ? undefined : a; });
  };
  tool('al-left', () => align('left')); tool('al-center', () => align('center')); tool('al-right', () => align('right'));tool('al-justify',()=>align('justify'));
  const setDirection=(dir:'ltr'|'rtl')=>{
    if(editing){
      const ed=stage.querySelector<HTMLElement>('.txt.editing');
      if(!ed)return;
      const selection=getSelection();
      if(!selection?.rangeCount||!ed.contains(selection.getRangeAt(0).commonAncestorContainer))return;
      const range=selection.getRangeAt(0);
      const selected=Array.from(ed.querySelectorAll<HTMLElement>('p,div')).filter(p=>range.intersectsNode(p));
      for(const p of selected.length?selected:[ed])p.dir=dir;
      drafts.schedule();return;
    }
    styleAll(()=>undefined,p=>{p.dir=dir;});
  };
  tool('dir-ltr',()=>setDirection('ltr'));tool('dir-rtl',()=>setDirection('rtl'));
  tool('bullet', () => {
    if (editing) {
      const d = stage.querySelector<HTMLElement>('.editing')!;
      const sel_ = getSelection(); const node = sel_?.anchorNode;
      let p = (node?.nodeType === 3 ? node.parentElement : (node as HTMLElement | null))?.closest('p');
      if (!p || !d.contains(p)) p = d.querySelector('p');
      if(p){
        const was=p.classList.contains('bul')||p.classList.contains('bul-custom');
        if(was){if(p.classList.contains('bul-hang')){delete p.dataset.indentLeft;delete p.dataset.firstLineIndent;p.style.removeProperty('text-indent');}p.classList.remove('bul','bul-custom','bul-hang');delete p.dataset.bulletLevel;delete p.dataset.bulletChar;delete p.dataset.markColor;delete p.dataset.markSize;delete p.dataset.numberFormat;delete p.dataset.numberStart;
          p.style.removeProperty('display');p.style.removeProperty('list-style-position');p.style.removeProperty('list-style-type');
          if(p.dataset.indentLeft===undefined)p.style.removeProperty('margin-left');
          if(p.dataset.indentRight===undefined)p.style.removeProperty('margin-right');
        }else p.classList.add('bul');
      }
      return;
    }
    const paras=selEls().flatMap(e=>e.paras??[]);
    if(!paras.length)return;
    const on = paras.every(p=>!!p.bullet);
    styleAll(() => undefined, (p) => { p.bullet = on ? undefined : true;if(on){if((p.firstLineIndent??-1)<0){delete p.indentLeft;delete p.firstLineIndent;}delete p.bulletLevel;delete p.bulletChar;delete p.markColor;delete p.markSize;delete p.numberFormat;delete p.numberStart;} });
  });
  $<HTMLInputElement>('fill').addEventListener('input', (ev) => { const selected=selEls(); const value=(ev.target as HTMLInputElement).value; if(selected.length)act(()=>{for(const e of selected)e.fill=value;}); });
  $<HTMLInputElement>('line').addEventListener('input', (ev) => { const selected=selEls(); const value=(ev.target as HTMLInputElement).value; if(selected.length)act(()=>{for(const e of selected){e.line=value;if (!(e.lineW!==undefined&&e.lineW>0))e.lineW=isLine(e.type)?3:2;}}); });
  $<HTMLSelectElement>('line-width').addEventListener('change',ev=>{
    const value=(ev.target as HTMLSelectElement).value,w=Number(value);
    if(!value||!Number.isFinite(w)||w<0)return;
    const targets=selEls().filter(el=>el.type!=='chart');
    if(targets.length)act(()=>{for(const el of targets){el.lineW=w;if(w>0&&!el.line)el.line=el.type==='table'?'#999999':'#333333';}});
  });
  $<HTMLInputElement>('bg').addEventListener('input', (ev) => act(() => {
    // Only slides without an explicit background inherit the master.
    slide().bg = (ev.target as HTMLInputElement).value;
  }));

  // ---------- slajdy / obiekty ----------
  $<HTMLSelectElement>('layout').addEventListener('change', (ev) => {
    const s = ev.target as HTMLSelectElement; const v = s.value; s.value = '';
    if (!v || masterMode) return;
    if (v.startsWith('tpl:')) { const l = deck.tpl?.layouts[Number(v.slice(4))]; if (l) act(() => { const ns = slideFrom(l); ns.section = deck.slides[cur].section; deck.slides.splice(cur + 1, 0, ns); cur++; sel = null; }); return; }
    act(() => { const ns = v === 'title' ? titleSlide() : v === 'blank' ? blankSlide() : v === 'two' ? twoColSlide() : v === 'picture' ? pictureSlide() : v === 'section' ? sectionSlide() : contentSlide(); const bg = slideBg(deck, deck.slides[cur]); const th = THEMES.find((t) => t.bg === bg && (bg !== '#ffffff' || !!deck.slides[cur].bg)); ns.section = deck.slides[cur].section; deck.slides.splice(cur + 1, 0, ns); if (th) applyTheme({ ...deck, slides: [ns], master: undefined }, th); fitSlideTemplate(ns, deck.w, deck.h); cur++; sel = null; });
  });
  $<HTMLSelectElement>('theme').addEventListener('change', (ev) => {
    const s = ev.target as HTMLSelectElement; const t = THEMES.find((x) => x.id === s.value); s.value = '';
    if (t) act(() => applyTheme(deck, t));
  });
  tool('sl-dup', () => act(() => { const c = clone(slide()), ids = new Map<string, string>(); c.els.forEach((e) => { const id = newId(); ids.set(e.id, id); e.id = id; }); remapEnds(c.els, ids); deck.slides.splice(cur + 1, 0, c); cur++; }));
  tool('sl-del', () => act(() => { if (deck.slides.length === 1) deck.slides[0] = blankSlide(); else { deck.slides.splice(cur, 1); cur = Math.min(cur, deck.slides.length - 1); } sel = null; }));
  tool('sl-up', () => { if (cur > 0) act(() => { deck.slides[cur].section = deck.slides[cur - 1].section; [deck.slides[cur - 1], deck.slides[cur]] = [deck.slides[cur], deck.slides[cur - 1]]; cur--; }); });
  tool('sl-down', () => { if (cur < deck.slides.length - 1) act(() => { deck.slides[cur].section = deck.slides[cur + 1].section; [deck.slides[cur + 1], deck.slides[cur]] = [deck.slides[cur], deck.slides[cur + 1]]; cur++; }); });

  // New objects must be reachable on portrait/custom-sized slides. Existing
  // objects and deliberate positioning edits are left untouched.
  function fitNewObject(e:El):El {
    const k=Math.min(1,e.w>0?deck.w/e.w:1,e.h>0?deck.h/e.h:1);
    const w=e.w*k,h=e.h*k;
    const scaled=k<1?{
      paras:e.paras?.map(p=>({...p,runs:p.runs.map(r=>({...r,size:(r.size??18)*k}))})),
      ...(e.lineW!==undefined?{lineW:e.lineW*k}:{}),
      ...(e.fs!==undefined?{fs:e.fs*k}:{})
    }:{};
    return {...e,...scaled,w,h,
      x:e.x<0||e.x+w>deck.w?(deck.w-w)/2:e.x,
      y:e.y<0||e.y+h>deck.h?(deck.h-h)/2:e.y};
  }
  function addEl(type: ElType, extra: Partial<El> = {}, media?: string): El {
    const base: El = type === 'text'
      ? { id: newId(), type, x: 300, y: 220, w: 360, h: 80, paras: [{ runs: [{ t: 'Nowy tekst', size: 28 }] }] }
      : { id: newId(), type, x: 340, y: 195, w: 280, h: 150, fill: ACCENT, anchor: 'middle', paras: [{ runs: [{ t: '', size: 24, color: '#ffffff' }], align: 'center' }] };
    const e = fitNewObject({ ...base, ...extra });
    act(() => {
      if (media && e.img) deck.media[e.img] = media;
      slide().els.push(e);
      sel = e.id;
      multi.clear();
    });
    return e;
  }
  const CH_TYPES: [string, NonNullable<El['ch']>['type']][] = [['Kolumnowy', 'column'], ['Liniowy', 'line'], ['Kołowy', 'pie'], ['Słupkowy (poziomy)', 'bar'], ['Warstwowy', 'area'], ['Punktowy (XY)', 'scatter']];
  async function editChart(el?: El) {
    const source = slide(), original=el?.ch, before=JSON.stringify(original);
    const current=()=>!disposed && root.isConnected && source===slide() && (!el || (source.els.includes(el) && el.ch===original && JSON.stringify(el.ch)===before));
    const cur = el?.ch ?? { type: 'column' as const, title: 'Wykres', cats: ['Q1', 'Q2', 'Q3', 'Q4'], series: [{ name: 'Sprzedaż', vals: [12, 19, 8, 15] }, { name: 'Koszty', vals: [7, 11, 6, 9] }] };
    const r = await dialog(root, 'Wykres', [
      { label: 'Typ', value: CH_TYPES.find((t) => t[1] === cur.type)![0], options: CH_TYPES.map((t) => t[0]) },
      { label: 'Tytuł', value: cur.title },
      { label: 'Dane (1. wiersz: nagłówki; potem: etykieta; wartość; …)', value: chartToText(cur), type: 'textarea' },
    ]);
    if (!r || !current()) return;
    let data: ReturnType<typeof parseChartData>;
    try { data = parseChartData(r[2]); }
    catch (error) { toast(root, 'Niepoprawne dane wykresu: ' + (error as Error).message); return; }
    const ch = { type: CH_TYPES.find((t) => t[0] === r[0])![1], title: r[1], ...data };
    const target: El = el ?? fitNewObject({ id: newId(), type: 'chart', x: Math.round((deck.w - 640) / 2), y: 120, w: 640, h: 360, ch });
    const renderDeck=deck,renderWidth=deck.w,renderHeight=deck.h,targetWidth=target.w,targetHeight=target.h;
    const png = await rasterizeChart({ ...target, ch });
    // The exported preview must describe the same geometry used to render it.
    if (!current() || deck!==renderDeck || deck.w!==renderWidth || deck.h!==renderHeight ||
        target.w!==targetWidth || target.h!==targetHeight) return;
    act(() => {
      target.ch = ch;
      if (png) { target.img = 'm' + newId(); deck.media[target.img] = png; }
      else delete target.img;
      if (!el) source.els.push(target);
      sel = target.id;
      multi.clear();
    });
  }
  tool('add-chart', () => void editChart());
  tool('add-table', async () => {
    const owner=slide();
    const v = await dialog(root, 'Tabela', [{ label: `Wiersze (1–${MAX_NEW_TABLE_ROWS})`, value: '4', type:'number' }, { label: `Kolumny (1–${MAX_NEW_TABLE_COLS})`, value: '3', type:'number' }]);
    if (!v||disposed||!root.isConnected||slide()!==owner) return;
    const size = parseTableSize(v[0],v[1]);
    if (!size) { toast(root, `Wpisz całkowitą liczbę wierszy (1–${MAX_NEW_TABLE_ROWS}) i kolumn (1–${MAX_NEW_TABLE_COLS}).`); return; }
    const e = tableForSlide(size.rows,size.cols,deck.w,deck.h);
    act(() => { owner.els.push(e); sel = e.id; multi.clear(); });
  });
  const tblOp = (op: 'addRow' | 'delRow' | 'addCol' | 'delCol') => {
    const a = document.activeElement as HTMLElement | null;
    const td = a?.closest?.('td') as HTMLElement | null;
    const id = td ? editing : sel;
    const e = slide().els.find((x) => x.id === id) ?? selEl();
    if (!e || e.type !== 'table') return;
    const r = td ? +td.dataset.r! : undefined, c = td ? +td.dataset.c! : undefined;
    act(() => {
      if (tableEdit(e, op, op === 'addRow' ? (r === undefined ? undefined : r + 1) : op === 'addCol' ? (c === undefined ? undefined : c + 1) : op === 'delRow' ? r : c) === false)
        toast(root,'Zbyt duża tabela na slajdzie.');
    });
  };
  tool('tb-rowp', () => tblOp('addRow')); tool('tb-rowm', () => tblOp('delRow')); tool('tb-colp', () => tblOp('addCol')); tool('tb-colm', () => tblOp('delCol'));
  const formatTable = (change: (el: El) => void) => {
    const e = selEl();
    if (e?.type === 'table') act(() => change(e));
  };
  tool('tb-even-cols', () => formatTable(e => distributeTable(e,'columns')));
  tool('tb-even-rows', () => formatTable(e => distributeTable(e,'rows')));
  tool('tb-header', () => formatTable(e => { e.hdr = !e.hdr; }));
  tool('add-text', () => {
    const owner = slide(), e = addEl('text');
    setTimeout(() => { if (!disposed && root.isConnected && slide() === owner && owner.els.includes(e)) startEdit(e.id); }, 0);
  });
  tool('add-rect', () => addEl('rect')); tool('add-round', () => addEl('roundRect')); tool('add-ellipse', () => addEl('ellipse'));
  tool('add-tri', () => addEl('triangle')); tool('add-dia', () => addEl('diamond')); tool('add-rarr', () => addEl('rightArrow'));tool('add-darr',()=>addEl('downArrow',{x:400,y:150,w:150,h:220}));tool('add-uarr',()=>addEl('downArrow',{x:400,y:150,w:150,h:220,fv:true}));
  tool('add-line', () => addEl('line', { x: 300, y: 270, w: 300, h: 0, line: '#333333', lineW: 3, fill: undefined, paras: undefined }));
  tool('add-arrow', () => addEl('arrow', { x: 300, y: 270, w: 300, h: 0, line: '#333333', lineW: 3, fill: undefined, paras: undefined }));
  const flip=(axis:'fh'|'fv')=>{
    const els=selEls();if(els.length)act(()=>{flipSlideElements(els,axis);});
  };
  tool('flip',()=>flip('fv'));tool('flip-h',()=>flip('fh'));
  tool('add-img', () => $('imginput').click());
  tool('add-av', () => $('avinput').click());
  $<HTMLInputElement>('avinput').addEventListener('change', async (ev) => {
    const input = ev.target as HTMLInputElement, file = input.files?.[0]; input.value = ''; if (!file) return;
    const type = avType(file.name, file.type), owner = deck, target = slide(), mode = masterMode;
    if (!type) { toast(root, 'Wybierz plik filmu albo dźwięku (np. MP4, WebM, MP3, WAV).'); return; }
    if (file.size > MAX_AV) { toast(root, 'Plik jest za duży. Wybierz film lub dźwięk do 80 MB.'); return; }
    try {
      const uri = (await readAsDataUrl(file)).replace(/^data:[^,]*,/, `data:${type.mime};base64,`);
      const pic = type.kind === 'video' ? await videoPoster(file) : { w: 320, h: 180, png: plate('audio', 320, 180) };
      if (disposed || !root.isConnected || deck !== owner || masterMode !== mode || slide() !== target) return;
      const k = type.kind === 'video' ? Math.min(deck.w * 0.6 / pic.w, deck.h * 0.6 / pic.h) : Math.min(1, deck.w * 0.25 / pic.w), w = pic.w * k, h = pic.h * k;
      act(() => {
        const media = 'm' + newId(), img = 'm' + newId(), el: El = { id: newId(), type: 'image', x: (deck.w - w) / 2, y: (deck.h - h) / 2, w, h, img, name: file.name.slice(0, 200), av: { kind: type.kind, media } };
        deck.media[media] = uri; deck.media[img] = pic.png; target.els.push(el); multi.clear(); sel = el.id;
      });
      if (typeof document.createElement(type.kind).canPlayType === 'function' && !document.createElement(type.kind).canPlayType(type.mime)) toast(root, 'Dodano. Ten program nie odtworzy tego formatu w pokazie, ale PowerPoint może go obsłużyć. Najpewniejsze są MP4 i MP3.');
    } catch { if (!disposed && root.isConnected) toast(root, 'Nie udało się odczytać pliku.'); }
  });
  const YES = () => [T('Nie'), T('Tak')];
  async function avSettings() {
    const el = selEl(), owner = slide(); if (!el?.av) return;
    const yes = YES(), v = (b?: boolean) => yes[b ? 1 : 0];
    const res = await dialog(root, el.av.kind === 'video' ? 'Odtwarzanie filmu' : 'Odtwarzanie dźwięku', [{ label: 'Zacznij razem ze slajdem', value: v(el.av.auto), options: yes }, { label: 'Powtarzaj w kółko', value: v(el.av.loop), options: yes }, { label: 'Wycisz', value: v(el.av.mute), options: yes }]);
    if (!res || disposed || slide() !== owner || !owner.els.includes(el)) return;
    act(() => { const on = (i: number) => (res[i] === yes[1] ? true : undefined); el.av = { ...el.av!, auto: on(0), loop: on(1), mute: on(2) }; });
  }
  /** Układy z otwartego pliku PowerPointa na liście „Nowy slajd”. */
  let layoutsOf: unknown;
  function syncLayouts() {
    if (layoutsOf === deck.tpl) return; layoutsOf = deck.tpl;
    const box = $<HTMLSelectElement>('layout'); box.querySelector('optgroup')?.remove(); if (!deck.tpl) return;
    const g = document.createElement('optgroup'); g.label = T('Układy z pliku');
    deck.tpl.layouts.forEach((l, i) => { const o = document.createElement('option'); o.value = 'tpl:' + i; o.textContent = l.name; g.appendChild(o); }); box.appendChild(g);
  }
  async function changeLayout() {
    const tpl = deck.tpl, target = slide(); if (!tpl || masterMode) return;
    const names = tpl.layouts.map((l, i) => (tpl.layouts.findIndex((x) => x.name === l.name) === i ? l.name : `${l.name} (${i + 1})`));
    const res = await dialog(root, 'Układ slajdu', [{ label: 'Układ', value: names[tpl.layouts.findIndex((l) => l.path === target.layout)] ?? names[0], options: names }]);
    const l = res && tpl.layouts[names.indexOf(res[0])]; if (!l || disposed || deck.tpl !== tpl || slide() !== target) return;
    act(() => applyLayout(target, l));
  }
  let disposed = false;
  async function addImages(files: readonly Blob[]) {
    if(!files.length)return;
    const owner=deck,target=slide(),mode=masterMode;
    const current=()=>!disposed&&root.isConnected&&deck===owner&&masterMode===mode&&slide()===target;
    // Decode one file at a time; don't put a partly loaded selection into
    // history or insert a late image into a subsequently opened slide.
    const decoded:{uri:string;w:number;h:number}[]=[];
    let failed=false;
    for(const f of files){
      try{
        const uri=await readAsDataUrl(f);if(!current())return;
        const image=new Image();
        await new Promise<void>((resolve,reject)=>{
          image.onload=()=>resolve();
          image.onerror=()=>reject(new Error('image'));
          image.src=uri;
        });
        if(!current())return;
        const {naturalWidth:w,naturalHeight:h}=image;
        if(!Number.isFinite(w)||!Number.isFinite(h)||w<=0||h<=0)throw new Error('size');
        decoded.push({uri,w,h});
      }catch{if(!current())return;failed=true;}
    }
    if(!current())return;
    if(decoded.length)act(()=>{
      multi.clear();
      for(const [i,pic] of decoded.entries()){
        const k=Math.min(1,Math.min(560,deck.w)/pic.w,Math.min(400,deck.h)/pic.h);
        const w=Math.max(1,Math.round(pic.w*k)),h=Math.max(1,Math.round(pic.h*k));
        const dx=Math.min(60,i*12),dy=dx;
        const x=Math.max(0,Math.min(deck.w-w,Math.round((deck.w-w)/2+dx)));
        const y=Math.max(0,Math.min(deck.h-h,Math.round((deck.h-h)/2+dy)));
        const id='m'+newId(),el:El={id:newId(),type:'image',x,y,w,h,img:id};
        deck.media[id]=pic.uri;target.els.push(el);multi.add(el.id);sel=el.id;
      }
      if(decoded.length===1)multi.clear();
    });
    if(failed&&current())toast(root,'Nie udało się odczytać obrazu. Wybierz inny plik.');
  }
  $<HTMLInputElement>('imginput').addEventListener('change',async ev=>{
    const input=ev.target as HTMLInputElement,files=Array.from(input.files??[]);
    input.value='';await addImages(files);
  });

  const delEl = () => { if (sel && !editing) act(() => { const ids = selIds(); slide().els = slide().els.filter((e) => !ids.includes(e.id)); sel = null; multi.clear(); }); };
  function copySelection(cut = false, data?: DataTransfer) {
    const els = selEls();
    if (!els.length || editing) return false;
    const text = selectionText(els,cur+1);
    const token = newId() + '-' + Math.random();
    let fallbackText: string | undefined;
    if (data) {
      try { data.setData('text/plain',text); }
      catch { toast(root,'Nie udało się zapisać schowka.'); return false; }
      try { data.setData(slideMime,token); }
      catch { if (!text) { toast(root,'Schowek nie obsługuje tego obiektu.'); return false; } fallbackText = text; }
    }
    clip = { els: clone(els), media: mediaOf(els), token, fallbackText };
    menuFallback = false;
    if (data) sharedClip = clip;
    if (cut) delEl();
    return true;
  }
  function copyFromMenu(cut: boolean) {
    // A user-initiated menu command can trigger a real copy event on desktop.
    const previous = clip;
    try { document.execCommand('copy'); } catch { /* local clipboard below */ }
    if (clip && clip !== previous) {
      if (cut) delEl();
    } else menuFallback = copySelection(cut);
  }
  function duplicate(els: El[], media: Deck['media']) {
    const copies = clone(els);
    // The animation timeline can differ from stacking order. Preserve the
    // original relative click sequence, but append duplicated effects after
    // the destination slide's existing effects instead of interleaving them.
    const existingAnimations=animationElements(slide().els);
    const copiedAnimations=animationElements(copies);
    const groups = new Map<string,string>(), images = new Map<string,string>();
    // Offset the whole selection together. If it fits, keep all copied
    // elements within the destination slide, even after repeated pastes.
    const offset=slideDuplicateOffset(copies,deck.w,deck.h);
    if(!offset){toast(root,'Nieprawidłowe wymiary kopiowanych obiektów.');return [];}
    const {dx,dy}=offset;
    const ids = new Map<string, string>();
    act(() => {
      for (const c of copies) {
        const id = newId(); ids.set(c.id, id); c.id = id; c.x += dx; c.y += dy;delete c.animOrder;
        if (c.grp) {
          if (!groups.has(c.grp)) groups.set(c.grp,'g' + newId());
          c.grp = groups.get(c.grp);
        }
        if (c.img && media[c.img]) {
          const old = c.img;
          if (!images.has(old)) images.set(old, deck.media[old] && deck.media[old] !== media[old] ? 'm' + newId() : old);
          c.img = images.get(old)!;
          deck.media[c.img] = media[old];
        }
        slide().els.push(c);
      }
      remapEnds(copies, ids);
      recordAnimationOrder(slide().els,[...existingAnimations,...copiedAnimations]);
      sel = copies[copies.length - 1].id;
      multi = new Set(copies.map(c => c.id));
    });
    return copies;
  }
  const paste = () => {
    if (!clip) return;
    const els = duplicate(clip.els,clip.media);
    if(els.length)clip = { ...clip, els: clone(els), media: mediaOf(els) };
  };
  const dupEl = () => {
    const els = selEls();
    if (els.length && !editing) duplicate(els,deck.media);
  };
  tool('el-del', delEl); tool('el-dup', dupEl);
  tool('front', () => { const l = selEls(); if (l.length) act(() => { const a = slide().els; const sequence=animationElements(a);slide().els = [...a.filter((x) => !l.includes(x)), ...l];recordAnimationOrder(slide().els,sequence); }); });
  tool('back', () => { const l = selEls(); if (l.length) act(() => { const a = slide().els; const sequence=animationElements(a);slide().els = [...l, ...a.filter((x) => !l.includes(x))];recordAnimationOrder(slide().els,sequence); }); });
  // wyrównanie / rozmieszczenie / grupowanie
  const alignEls = (mode: 'l' | 'c' | 'r' | 't' | 'm' | 'b') => {
    const l = selEls(); if (!l.length) return;
    act(() => alignSlideElements(l,mode,deck.w,deck.h));
  };
  const distribute = (axis: 'h' | 'v') => {
    const units=slideLayoutUnits(selEls());
    if(units.length<3){toast(root,'Zaznacz co najmniej 3 obiekty (Shift+klik)');return;}
    act(()=>distributeSlideElements(units,axis));
  };
  const groupEls = () => { const l = selEls(); if (l.length < 2) { toast(root, 'Zaznacz co najmniej 2 obiekty (Shift+klik)'); return; } act(() => { groupSlideElements(slide(), l); }); multi = new Set(l.map((e) => e.id)); drawHandles(); };
  const ungroupEls = () => { const l = selEls(); if (!l.some((e) => e.grp)) return; act(() => { l.forEach((e) => { delete e.grp; }); }); };
  for (const [id, m] of [['al-l', 'l'], ['al-c', 'c'], ['al-r', 'r'], ['al-t', 't'], ['al-m', 'm'], ['al-b', 'b']] as const) tool(id, () => alignEls(m));
  tool('dist-h', () => distribute('h')); tool('dist-v', () => distribute('v')); tool('grp', groupEls); tool('ungrp', ungroupEls);
  tool('undo', doUndo); tool('redo', doRedo);

  // ---------- mysz: zaznaczanie, przesuwanie, zmiana rozmiaru ----------
  let cancelPointerDrag:(()=>void)|undefined;
  const sitesBox = document.createElement('div'); sitesBox.className = 'sites'; frame.append(sitesBox);
  const hideSites = () => { sitesBox.innerHTML = ''; };
  /** Pokazuje miejsca zaczepienia kształtów w pobliżu ciągniętego końca linii. */
  function showSites(at: Point, on?: Point) {
    const near = 60 / scale, spots: string[] = [];
    for (const el of slide().els) {
      if (!canAttach(el)) continue;
      const points = sitesOf(el).points.map(([x, y]) => pointOn(el, x, y)), xs = points.map((p) => p[0]), ys = points.map((p) => p[1]);
      if (at[0] < Math.min(...xs) - near || at[0] > Math.max(...xs) + near || at[1] < Math.min(...ys) - near || at[1] > Math.max(...ys) + near) continue;
      for (const [x, y] of points) spots.push(`<i${on && Math.hypot(on[0] - x, on[1] - y) < 0.01 ? ' class="on"' : ''} style="left:${x * scale}px;top:${y * scale}px"></i>`);
    }
    sitesBox.innerHTML = spots.join('');
  }
  frame.addEventListener('pointerdown', (ev) => {
    if(ev.button!==0||(ev.pointerType==='touch'&&ev.isPrimary===false))return;
    cancelPointerDrag?.();
    const target = ev.target as HTMLElement;
    if (editing && target.closest('.editing')) return;
    const hnd = target.closest<HTMLElement>('[data-h]');
    const elDom = target.closest<HTMLElement>('.sel-el:not(.mst)');
    if (editing) finishEdit();
    if (!hnd && !elDom) { sel = null; multi.clear(); drawHandles(); syncTools(); return; }
    const id = hnd ? sel : elDom!.dataset.id!;
    const e = slide().els.find((x) => x.id === id);
    if (!e) return;
    if (!hnd && ev.shiftKey) {
      if (!multi.size && sel) multi.add(sel);
      const members = e.grp ? slide().els.filter(x => x.grp === e.grp) : [e];
      const remove = members.every(x => multi.has(x.id));
      for (const member of members) {
        if (remove) multi.delete(member.id);
        else multi.add(member.id);
      }
      sel = multi.size ? [...multi][multi.size - 1] : null; drawHandles(); syncTools(); ev.preventDefault(); return;
    }
    if (!hnd && !(multi.size > 1 && multi.has(e.id))) {
      const mates = e.grp ? slide().els.filter((x) => x.grp === e.grp) : [];
      multi = new Set(mates.length > 1 ? mates.map((x) => x.id) : []);
    }
    const wasSel = sel === e.id;
    sel = e.id; drawHandles(); syncTools();
    const before = snap();
    const sx = ev.clientX, sy = ev.clientY, o = { x: e.x, y: e.y, w: e.w, h: e.h };
    const mates = multi.size > 1 && !hnd ? slide().els.filter((x) => multi.has(x.id)).map((x) => ({ x, ox: x.x, oy: x.y })) : [];
    const mode = hnd?.dataset.h ?? 'move';
    const owner=slide(),ownerDeck=deck,pointer=ev.pointerId;
    const matching=(m:PointerEvent)=>pointer===undefined||m.pointerId===pointer;
    const current=()=>!disposed&&root.isConnected&&deck===ownerDeck&&slide()===owner;
    let moved = false;
    const dragged = new Set([e.id, ...mates.map((m) => m.x.id)]), lineNow = clone(e);
    // Linie przyczepione do przesuwanych kształtów idą za nimi od razu, nie dopiero po puszczeniu.
    const tied = isLine(e.type) ? [] : slide().els.filter((l) => !dragged.has(l.id) && (dragged.has(l.ends?.from?.id ?? '') || dragged.has(l.ends?.to?.id ?? ''))).map((l) => ({ l, was: clone(l) }));
    const putBack = (l: El, was: El) => { for (const k of Object.keys(l)) delete (l as unknown as Record<string, unknown>)[k]; Object.assign(l, clone(was)); };
    const domOf = (id: string) => Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find((node) => node.dataset.id === id);
    const redraw = (l: El) => { const box = document.createElement('div'); paintSlide(box, deck, { els: [l], hideMaster: true }); const node = box.querySelector('.sel-el'); if (node) domOf(l.id)?.replaceWith(node); };
    const endName = hnd?.dataset.end as 'from' | 'to' | undefined;
    const mv = (m: PointerEvent) => {
      if(!matching(m))return;
      if(!current()){cancel();return;}
      const dx = (m.clientX - sx) / scale, dy = (m.clientY - sy) / scale;
      if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return;
      moved = true;
      if (endName) {
        const ends = lineEnds(lineNow), far = endName === 'to' ? 1 : 0, at: Point = [Math.round(ends[far][0] + dx), Math.round(ends[far][1] + dy)];
        putBack(e, lineNow);
        // Alt pozwala postawić koniec dokładnie pod kursorem, bez przyciągania.
        const others = slide().els, hit = m.altKey ? undefined : nearestSite(others, e, at, (m.pointerType === 'touch' ? 26 : 14) / scale);
        setEnd(e, endName, hit?.end);
        // Prawie poziomą lub pionową linię prostujemy, żeby drżenie ręki jej nie przekrzywiło.
        const rest = ends[1 - far], lean = [Math.abs(at[0] - rest[0]), Math.abs(at[1] - rest[1])], axis = lean[0] < lean[1] ? 0 : 1;
        if (!hit && !m.altKey && (m.shiftKey || lean[axis] < 5 / scale)) at[axis] = rest[axis];
        placeLine(e, far ? ends[0] : at, far ? at : ends[1]); if (e.ends) followLine(e, others);
        redraw(e); drawHandles(); showSites(at, hit?.point); return;
      }
      if (mode === 'move' && mates.length) {
        for (const m2 of mates) { m2.x.x = Math.round(m2.ox + dx); m2.x.y = Math.round(m2.oy + dy); const dd = Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(node => node.dataset.id === m2.x.id); if (dd) Object.assign(dd.style, { left: m2.x.x + 'px', top: m2.x.y + 'px' }); }
      } else if (mode === 'move') { e.x = Math.round(o.x + dx); e.y = Math.round(o.y + dy); }
      else {
        let { x, y, w, h } = o;
        const angle=canRotate(e.type)&&validRotation(e.rotation)?e.rotation*Math.PI/180:0;
        const c=Math.cos(angle),q=Math.sin(angle),localX=c*dx+q*dy,localY=-q*dx+c*dy;
        if (mode.includes('e')) w = o.w + localX;
        if (mode.includes('s')) h = o.h + localY;
        if (mode.includes('w')) { w = o.w - localX; x = o.x + localX; }
        if (mode.includes('n')) { h = o.h - localY; y = o.y + localY; }
        if(m.shiftKey&&e.type==='image'){
          const fitted=resizeImageBox(o,mode,localX,localY);
          if(fitted)({x,y,w,h}=fitted);
        }
        // Connectors can be exactly horizontal or vertical, unlike area
        // shapes. Do not silently tilt them when resizing the nonzero axis.
        const minimum=isLine(e.type)?0:20;
        if (w < minimum) { if (mode.includes('w')) x -= minimum - w; w = minimum; }
        if (h < minimum) { if (mode.includes('n')) y -= minimum - h; h = minimum; }
        w=Math.round(w);h=Math.round(h);
        if (isLine(e.type) && !w && !h) {
          if (mode.includes('e')||mode.includes('w')) {w=1;if(mode.includes('w'))x--;}
          else {h=1;if(mode.includes('n'))y--;}
        }
        if(angle){
          const cx=o.x+o.w/2,cy=o.y+o.h/2,lx=x+w/2-cx,ly=y+h/2-cy;
          x=cx+c*lx-q*ly-w/2;y=cy+q*lx+c*ly-h/2;
        }
        Object.assign(e, { x: Math.round(x), y: Math.round(y), w, h });
      }
      const d = Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(node => node.dataset.id === e.id);
      if (d) Object.assign(d.style, { left: e.x + 'px', top: e.y + 'px', width: e.w + 'px', height: e.h + 'px' });
      for (const { l } of tied) { followLine(l, slide().els); redraw(l); }
      drawHandles();
    };
    const cleanup=()=>{
      window.removeEventListener('pointermove',mv);window.removeEventListener('pointerup',up);
      window.removeEventListener('pointercancel',cancelPointer);window.removeEventListener('blur',cancel);
      window.removeEventListener('paker:leave',cancel);
      if(cancelPointerDrag===cancel)cancelPointerDrag=undefined;
    };
    const cancel=()=>{
      cleanup();hideSites();
      if(!moved)return;
      if(endName)putBack(e,lineNow);else Object.assign(e,o);
      for(const { l, was } of tied)putBack(l,was);
      for(const mate of mates){mate.x.x=mate.ox;mate.x.y=mate.oy;}
      if(current()){renderStage();renderThumbs();}
    };
    const cancelPointer=(m:PointerEvent)=>{if(matching(m))cancel();};
    const up = (m:PointerEvent) => {
      if(!matching(m))return;
      if(!current()){cancel();return;}
      cleanup();hideSites();
      if (moved) { commit(before); if(mode!=='move'||slide().els.some(l=>l.ends))renderStage(); renderThumbs(); }
      else if (wasSel && !hnd && isPhone() && !editing) startEdit(e.id); // drugie dotknięcie = pisanie
    };
    cancelPointerDrag=cancel;
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
    window.addEventListener('pointercancel',cancelPointer);window.addEventListener('blur',cancel);
    window.addEventListener('paker:leave',cancel,{once:true});
    ev.preventDefault();
  });
  frame.addEventListener('focusin', (ev) => {
    const td = (ev.target as HTMLElement).closest?.('td[contenteditable]') as HTMLElement | null;
    if (!td) return;
    setTimeout(() => {
      if (disposed || !td.isConnected || document.activeElement!==td || !stage.contains(td)) return;
      const r = document.createRange(); r.selectNodeContents(td); const g = getSelection(); g?.removeAllRanges(); g?.addRange(r);
    }, 0);
  });
  frame.addEventListener('dblclick', (ev) => {
    const d = (ev.target as HTMLElement).closest<HTMLElement>('.sel-el:not(.mst)');
    if (d && !editing) startEdit(d.dataset.id!);
    else if (!d && !editing) { /* dwuklik w tło: nic */ }
  });
  // upuszczanie obrazów
  wrap.addEventListener('dragover', (e) => e.preventDefault());
  wrap.addEventListener('drop', async (e) => {
    const files=Array.from(e.dataTransfer?.files??[]).filter(f=>f.type.startsWith('image/'));
    if(files.length){e.preventDefault();await addImages(files);}
  });

  // ---------- wyszukiwanie i zamiana w prezentacji ----------
  let searchingSlides=false,lastSlideQuery='',lastSlideScope:SlideSearchScope='all',lastSlideReplacement='';
  const scopeLabels:Record<SlideSearchScope,string>={all:'Cała prezentacja',text:'Tekst obiektów',table:'Komórki tabel',notes:'Notatki prelegenta',name:'Nazwy slajdów',metadata:'Nazwy i opisy obiektów',chart:'Tytuły i etykiety wykresów',master:'Slajd wzorcowy'};
  const hitKind=(h:SlideSearchHit)=>{
    if(h.kind==='table')return 'Tabela, wiersz '+(h.row!+1)+', kolumna '+(h.col!+1);
    if(h.kind==='text')return 'Tekst obiektu, akapit '+(h.paragraph!+1);
    if(h.kind==='metadata')return h.field==='objectName'?'Nazwa obiektu':'Tekst alternatywny';
    if(h.kind==='chart')return h.field==='title'?'Tytuł wykresu':h.field==='category'?'Kategoria wykresu '+(h.fieldIndex!+1):'Seria wykresu '+(h.fieldIndex!+1);
    return scopeLabels[h.kind];
  };
  const hitLocation=(owner:Deck,h:SlideSearchHit)=>h.slide===owner.master?'Slajd wzorcowy':'Slajd '+(owner.slides.indexOf(h.slide)+1);
  // Paint only the matching characters, across formatting spans. These
  // markers are display-only and are removed whenever selection changes.
  function markSearchRange(container:HTMLElement,h:SlideSearchHit,slideNumber:number){
    if(h.length<1)return;
    const walker=document.createTreeWalker(container,NodeFilter.SHOW_TEXT),nodes:Text[]=[];
    for(let n=walker.nextNode();n;n=walker.nextNode())if(!n.parentElement?.closest('[data-paker-empty-run="1"]'))nodes.push(n as Text);
    const visible=nodes.map(n=>n.data).join('');
    let start=h.offset;
    if(visible!==h.text){
      if(h.kind!=='text'||!slideNumber||visible!==h.text.split(NUM_FIELD).join(String(slideNumber)))return;
      start=h.text.slice(0,start).split(NUM_FIELD).join(String(slideNumber)).length;
    }
    const end=start+h.length;let pos=0;
    for(const node of nodes){
      const size=node.length,a=Math.max(0,start-pos),b=Math.min(size,end-pos);
      if(a<b){
        const range=document.createRange();range.setStart(node,a);range.setEnd(node,b);
        const mark=document.createElement('mark');mark.dataset.slideSearchText='true';mark.style.cssText='background:#ffcb54;color:inherit;';range.surroundContents(mark);
      }
      pos+=size;if(pos>=end)break;
    }
  }
  function navigateSearchHit(owner:Deck,h:SlideSearchHit){
    const master=h.slide===owner.master,index=owner.slides.indexOf(h.slide);
    if(!master&&index<0||h.element&&!h.slide.els.includes(h.element))return;
    finishEdit();masterMode=master;if(!master)cur=index;sel=null;multi.clear();
    if(h.slide.section&&!master)collapsed.delete(h.slide.section.id);
    render();
    const thumb=master?undefined:thumbs.querySelector<HTMLElement>('.thumb[data-i="'+index+'"]');
    thumb?.scrollIntoView?.({block:'nearest'});
    if(h.kind==='notes'&&!master){
      if(isPhone()){root.querySelector('.writer')?.classList.add('m-notes');window.dispatchEvent(new Event('resize'));}
      notesEl.focus();notesEl.setSelectionRange(h.offset,h.offset+h.length);
    }else if(h.element){
      sel=h.element.id;multi.clear();drawHandles();syncTools();
      const shape=Array.from(stage.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(node=>node.dataset.id===h.element!.id);
      const found=h.kind==='table'?shape?.querySelector<HTMLElement>('td[data-r="'+h.row+'"][data-c="'+h.col+'"]'):shape;
      if(found){
        found.dataset.slideSearchHit='true';found.style.outline='3px solid #e08b00';found.style.outlineOffset='-2px';
        const text=h.kind==='table'?found:h.kind==='text'?found.querySelectorAll<HTMLElement>('.txt > p')[h.paragraph!]:undefined;
        if(text)markSearchRange(text,h,master?0:index+1);
      }
      stage.tabIndex=-1;stage.focus({preventScroll:true});
    }else thumb?.focus({preventScroll:true});
  }
  async function searchSlides(replace=false){
    if(searchingSlides||disposed||show||!root.isConnected)return;
    searchingSlides=true;
    try{
      finishEdit();const owner=deck,activeSlide=slide();
      const scopes=Object.keys(scopeLabels) as SlideSearchScope[];
      const defaultScope=scopes.includes(lastSlideScope)?lastSlideScope:'all';
      const queryFields:{label:string;value:string;options?:string[]}[]=[
        {label:'Szukany tekst',value:lastSlideQuery},
        {label:'Zakres',value:scopeLabels[defaultScope],options:scopes.map(s=>scopeLabels[s])},
        {label:'Wielkość liter',value:'Nie rozróżniaj',options:['Nie rozróżniaj','Rozróżniaj']},
        {label:'Dopasowanie',value:'Dowolny fragment',options:['Dowolny fragment','Całe słowa']},
      ];
      if(replace)queryFields.push({label:'Zamień na (puste = usuń)',value:lastSlideReplacement},{label:'Operacja',value:'Zamień jedno wystąpienie',options:['Zamień jedno wystąpienie','Zamień wszystkie wystąpienia']});
      queryFields.push({label:'Które slajdy',value:'Wszystkie slajdy',options:['Wszystkie slajdy','Bieżący slajd','Tylko widoczne slajdy (bez wzorca)']});
      const fields=await dialog(root,replace?'Znajdź i zamień w prezentacji':'Znajdź w prezentacji',queryFields);
      if(!fields||disposed||show||!root.isConnected||deck!==owner)return;
      const q=fields[0];
      if(!q||q.length>256){toast(root,'Wpisz od 1 do 256 znaków.');return;}
      const scope=scopes.find(k=>scopeLabels[k]===fields[1])??'all';
      lastSlideQuery=q;lastSlideScope=scope;
      const replacement=replace?fields[4]??'':'',all=replace&&fields[5]==='Zamień wszystkie wystąpienia';
      if(replace&&replacement.length>1024){toast(root,'Tekst zastępczy może mieć maksymalnie 1024 znaki.');return;}
      if(replace)lastSlideReplacement=replacement;
      const slideFilter=fields[replace?6:4],editableLabels=replace&&(scope==='metadata'||scope==='chart');
      if(slideFilter==='Bieżący slajd'&&slide()!==activeSlide)return;
      const {hits,truncated}=findSlideMatches(owner,q,scope,fields[2]==='Rozróżniaj',all?REPLACE_SLIDE_LIMIT:200,fields[3]==='Całe słowa',replace,{
        slide:slideFilter==='Bieżący slajd'?activeSlide:undefined,
        visibleOnly:slideFilter==='Tylko widoczne slajdy (bez wzorca)',editableLabels,
      });
      if(!hits.length){toast(root,'Nie znaleziono pasujących elementów.');return;}
      const before=state(),current=()=>!disposed&&!show&&root.isConnected&&deck===owner&&state()===before;
      if(all){
        if(truncated){toast(root,'Ponad 10 000 dopasowań. Zawęź wyszukiwanie — nic nie zmieniono.');return;}
        const masterCount=hits.filter(h=>h.slide===owner.master).length;
        const confirm=await dialog(root,'Zamienić '+hits.length+' wystąpień'+(masterCount?' (w tym '+masterCount+' we wzorcu)':'')+'? Całość można cofnąć jedną operacją.',[]);
        if(!confirm||!current())return;
        let count:number|null=0;act(()=>{count=replaceSlideMatches(owner,hits,replacement,editableLabels);});
        toast(root,count===null?'Zamiana odrzucona — nic nie zmieniono.':'Zmieniono '+count+' wystąpień.');return;
      }
      const options=hits.map((h,n)=>{
        const from=Math.max(0,h.offset-24),end=Math.min(h.text.length,h.offset+h.length+48);
        const excerpt=(from?'…':'')+h.text.slice(from,end).replace(/\s+/g,' ')+(end<h.text.length?'…':'');
        return (n+1)+'. '+hitLocation(owner,h)+' — '+hitKind(h)+' (znak '+(h.offset+1)+'): '+excerpt;
      });
      const selected=await dialog(root,truncated?'Wyniki — pierwsze 200 dopasowań':'Wyniki wyszukiwania: '+hits.length,[{label:replace?'Wybierz wystąpienie do zamiany':'Wybierz element, do którego chcesz przejść',value:options[0],options}]);
      if(!selected||!current())return;
      const h=hits[options.indexOf(selected[0])];if(!h)return;
      if(replace){
        let count:number|null=0;act(()=>{count=replaceSlideMatches(owner,[h],replacement,editableLabels);});
        if(count===null){toast(root,'Zamiana odrzucona — nic nie zmieniono.');return;}
        toast(root,'Zmieniono '+count+' wystąpień.');
        navigateSearchHit(owner,{...h,text:h.text.slice(0,h.offset)+replacement+h.text.slice(h.offset+h.length),length:replacement.length});
      }else navigateSearchHit(owner,h);
    }finally{searchingSlides=false;}
  }

  // ---------- klawiatura ----------
  const onKey = (e: KeyboardEvent) => {
    if (!root.isConnected) { document.removeEventListener('keydown', onKey); return; }
    if (show || e.defaultPrevented || e.isComposing) return;
    // Modal/wizard buttons are not text fields but must not trigger the
    // background editor's delete/duplicate/navigation shortcuts.
    if (e.target instanceof Element && e.target.closest('.modal-bg, .wiz, .ai-panel')) return;
    const tag = (e.target as HTMLElement).tagName;
    if(['Enter',' '].includes(e.key)&&e.target instanceof Element&&e.target.closest('button,[role="button"],[role="menuitem"],[role="menuitemcheckbox"]'))return;
    const inField = tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA';
    // AltGr is represented as Ctrl+Alt on Windows; it is not an editor shortcut.
    if(e.altKey||e.getModifierState('AltGraph'))return;
    const mod = e.ctrlKey || e.metaKey;
    if(mod&&['f','h'].includes(e.key.toLowerCase())){e.preventDefault();if(!e.repeat)void searchSlides(e.key.toLowerCase()==='h');return;}
    if (mod && !e.altKey && e.key.toLowerCase() === 's') {
      e.preventDefault();
      if (!e.repeat) void save(lastFmt, download, !e.shiftKey);
      return;
    }
    if (editing) {
      if(e.key==='Tab'&&!mod&&e.target instanceof Element){
        const td=e.target.closest<HTMLElement>('td[contenteditable="true"]');
        const table=td?.closest('table.editing'),shape=td?.closest<HTMLElement>('.sel-el');
        const el=slide().els.find(x=>x.id===editing&&x.type==='table');
        if(td&&table&&shape?.dataset.id===editing&&stage.contains(table)&&el){
          const cells=Array.from(table.querySelectorAll<HTMLElement>('td[contenteditable="true"]'));
          const at=cells.indexOf(td),next=at+(e.shiftKey?-1:1);
          if(at>=0&&next>=0&&next<cells.length){e.preventDefault();cells[next].focus();return;}
          if(at===cells.length-1&&!e.shiftKey){
            const rows=el.cells?.length??0,cols=el.cells?.reduce((max,row)=>Math.max(max,row.length),0)??0;
            if(rows&&cols&&rows<4096&&(rows+1)*cols<=1000000){
              e.preventDefault();if(e.repeat)return;
              const id=el.id;let added=false;
              act(()=>{const n=el.cells?.length??0;tableEdit(el,'addRow');added=(el.cells?.length??0)>n;});
              if(added)startEdit(id,{r:rows,c:0});
              return;
            }
          }
        }
      }
      if(e.key==='Escape'){finishEdit();drawHandles();}
      return;
    }
    if (inField) return;
    if (masterMode && ((mod && e.key.toLowerCase() === 'm') || ['PageUp','PageDown'].includes(e.key) ||
        (!sel && ['ArrowUp','ArrowDown'].includes(e.key)))) { e.preventDefault(); return; }
    if (mod && e.key.toLowerCase() === 'z') { e.preventDefault(); e.shiftKey ? doRedo() : doUndo(); }
    else if (mod && e.key.toLowerCase() === 'y') { e.preventDefault(); doRedo(); }
    else if (mod && e.key.toLowerCase() === 'a') { e.preventDefault(); multi = new Set(slide().els.map((x) => x.id)); sel = [...multi][0] ?? null; renderStage(); syncTools(); }
    else if (mod && e.key.toLowerCase() === 'd') { e.preventDefault(); dupEl(); }
    else if (mod && !e.altKey && ['c','x','v'].includes(e.key.toLowerCase()) && typeof ClipboardEvent !== 'undefined' && !(e.key.toLowerCase() === 'v' && menuFallback && clip)) {
      // Wait for copy/cut/paste to see the actual current system clipboard.
      return;
    }
    else if (mod && !e.altKey && ['c','x'].includes(e.key.toLowerCase())) {
      if (copySelection(e.key.toLowerCase() === 'x')) e.preventDefault();
    }
    else if (mod && !e.altKey && e.key.toLowerCase() === 'v' && clip) { e.preventDefault(); paste(); }
    else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); delEl(); }
    else if (e.key === 'Enter' && sel) { e.preventDefault(); startEdit(sel); }
    else if (mod && e.key.toLowerCase() === 'm') { e.preventDefault(); newSlide('content')(); }
    else if (e.key === 'F5') { e.preventDefault(); play(e.shiftKey ? cur : 0); }
    else if (sel && e.key.startsWith('Arrow')) {
      e.preventDefault();
      const st = e.shiftKey ? 10 : 1, before = snap();
      for (const s of selEls()) { if (e.key === 'ArrowLeft') s.x -= st; if (e.key === 'ArrowRight') s.x += st; if (e.key === 'ArrowUp') s.y -= st; if (e.key === 'ArrowDown') s.y += st; }
      commit(before); refreshStageAndThumb();
    } else if (e.key === 'PageDown' || (!sel && e.key === 'ArrowDown')) { if (cur < deck.slides.length - 1) { cur++; sel = null; render(); } }
    else if (e.key === 'PageUp' || (!sel && e.key === 'ArrowUp')) { if (cur > 0) { cur--; sel = null; render(); } }
  };
  document.addEventListener('keydown', onKey);
  const objectEvent = (e: ClipboardEvent) => root.isConnected && !editing && !show && !e.defaultPrevented &&
    !(e.target instanceof Element && e.target.closest('input, textarea, select, [contenteditable="true"], .modal-bg, .wiz, .ai-panel'));
  const onPaste = async (e: ClipboardEvent) => {
    const data = e.clipboardData;
    if (!objectEvent(e) || !data) return;
    menuFallback = false;
    const token = data.getData?.(slideMime);
    if (sharedClip && ((token && sharedClip.token === token) ||
        (!token && sharedClip.fallbackText && sharedClip.fallbackText === data.getData?.('text/plain') && !data.files?.length))) {
      e.preventDefault();
      if (clip?.token !== sharedClip.token) clip = sharedClip;
      paste();
      return;
    }
    const files=Array.from(data.files??[]).filter(f=>f.type.startsWith('image/'));
    if(files.length){e.preventDefault();clip=null;await addImages(files);return;}
    const text = data.getData?.('text/plain');
    if (!text?.trim()) return;
    e.preventDefault();
    clip = null;
    if (text.includes('\t')) {
      let rows: string[][];
      try { rows = parseSeparated(text,'\t'); }
      catch { rows = []; toast(root,'Niepoprawny TSV — wklejono jako zwykły tekst.'); }
      const cols = rows.reduce((max,row)=>Math.max(max,row.length),0);
      if (cols > 1 && rows.length <= 20 && cols <= 10) {
        const w = Math.min(600,deck.w), h = Math.min(rows.length*40,deck.h);
        const table = makeTable(rows.length,cols,(deck.w-w)/2,(deck.h-h)/2,w);
        table.h = h;
        table.cells = rows.map(row=>Array.from({length:cols},(_,i)=>row[i] ?? ''));
        addEl('table',table);
        return;
      }
    }
    const lines = text.split(/\r\n?|\n/);
    const w = Math.min(deck.w,600), h = Math.min(deck.h,Math.max(80,lines.length*32));
    addEl('text',{ x:(deck.w-w)/2, y:(deck.h-h)/2, w,h,
      paras:lines.map(t=>({runs:[{t,size:24}]})) });
  };
  const nativeCopy = (e: ClipboardEvent) => {
    if (!objectEvent(e)) { clip = null; sharedClip = null; return; }
    if (e.clipboardData && copySelection(e.type === 'cut', e.clipboardData)) e.preventDefault();
  };
  document.addEventListener('copy', nativeCopy);
  document.addEventListener('cut', nativeCopy);
  document.addEventListener('paste', onPaste);
  const onResize = () => { if (root.isConnected) { fit(); drawHandles(); } };
  window.addEventListener('resize', onResize);

  const mpress = (id: string) => () => $(id).click();
  const newSlide = (layout: string) => () => {
    if (masterMode) return;
    const s = $<HTMLSelectElement>('layout'); s.value = layout; s.dispatchEvent(new Event('change'));
  };
  mountMobile(root, {
    save: () => void save(lastFmt, download, true),
    find: () => void searchSlides(),
    bar: [
      { run: newSlide('content'), label: '＋▭', title: 'Nowy slajd' }, { id: 'add-text', label: 'T', title: 'Pole tekstowe' }, { id: 'add-img', label: '🖼', title: 'Obraz' },
      { id: 'bold', label: '<b>B</b>', title: 'Pogrubienie' }, { id: 'italic', label: '<i>I</i>', title: 'Pochylenie' },
      { step: 'size', dir: -1, label: 'A−', title: 'Mniejsza czcionka' }, { step: 'size', dir: 1, label: 'A+', title: 'Większa czcionka' },
      { color: 'color', label: 'A', title: 'Kolor tekstu' },
      { run: () => { const a = selEl()?.paras?.[0]?.align; mpress(a === 'center' ? 'al-right' : a === 'right' ? 'al-justify' : a==='justify'?'al-left':'al-center')(); }, label: '≡', title: 'Wyrównanie' },
      { id: 'bullet', label: '•≡', title: 'Punktory' },
      { run: mpress('el-del'), label: '🗑', title: 'Usuń obiekt', when: () => !!selEl() },
    ],
    extra: [{ id: 'play', label: '▶', title: 'Pokaz slajdów' }],
    insert: [['Wstaw', null], ['Slajd: tytuł i punkty', newSlide('content'), undefined, '☰'], ['Slajd tytułowy', newSlide('title'), undefined, '▭'], ['Pusty slajd', newSlide('blank'), undefined, '□'], ['T Pole tekstowe', mpress('add-text')], ['🖼 Obraz', mpress('add-img')], ['🎬 Film lub dźwięk', mpress('add-av')], ['⬟ Kształt', () => moreShapes()], ['🔗 Połącz kształty…', () => void connectShapes()], ['▦ Tabela', mpress('add-table')], ['📊 Wykres', mpress('add-chart')]],
    more: [['Plik', null], ['📄 Nowa prezentacja', mpress('new')], ['📂 Otwórz…', mpress('open')], ['✏️ Zmień nazwę', () => $<HTMLInputElement>('title').select()], ['Slajd', null], ['Duplikuj slajd', mpress('sl-dup')], ['Usuń slajd', mpress('sl-del')], ['Przesuń w górę', mpress('sl-up')], ['Przesuń w dół', mpress('sl-down')], ['▭ Zmień układ slajdu…', () => void changeLayout(), () => !!deck.tpl && !masterMode], ['Obiekt', null, () => !!selEls().length], ['▦ Scal komórki…', () => void mergeCells(), () => !!oneSelected((e) => e.type === 'table')], ['▦ Rozdziel komórki', () => void splitCells(), () => { const e = oneSelected((x) => x.type === 'table'); return !!e && !!tableSpans(e).of.size; }], ['🔗 Kształt łącznika…', () => void lineKind(), () => !!allSelected((e) => isLine(e.type)).length], ['💫 Ustawienia animacji…', () => void animSettings(), () => !!selEls().length], ['🎬 Ustawienia odtwarzania…', () => void avSettings(), () => !!oneSelected((e) => !!e.av)], ['Prezentacja', null], ['Notatki prelegenta', () => { root.querySelector('.writer')!.classList.toggle('m-notes'); window.dispatchEvent(new Event('resize')); }], ['Narzędzia', null], ['Znajdź w prezentacji…',()=>void searchSlides()],['Znajdź i zamień…',()=>void searchSlides(true)], ['🎙 Polecenia głosowe', mpress('voice')], ['🎞 Kreator prezentacji', mpress('slwiz')], ['✨ Asystent AI', mpress('ai')]],
  });

  // ---------- notatki i przejścia ----------
  const notesEl = $<HTMLTextAreaElement>('notes'), transEl = $<HTMLSelectElement>('trans');
  const syncMeta = () => {
    notesEl.value = slide()?.notes ?? ''; transEl.value = slide()?.transition ?? '';
    for (const id of ['layout', 'sl-dup', 'sl-del', 'sl-up', 'sl-down', 'trans', 'trans-all']) ($(id) as HTMLButtonElement).disabled = masterMode;
    notesEl.disabled = masterMode;
    notesEl.closest<HTMLElement>('.notes-pane')!.hidden = masterMode;
    $('masterbar').hidden = !masterMode; $('master').classList.toggle('active', masterMode);
  };
  function setMaster(on: boolean) {
    if (on === masterMode) return;
    finishEdit(); sel = null; masterMode = on;
    if (!on && deck.master && !deck.master.els.length && !deck.master.bg) delete deck.master;
    render();
  }
  tool('master', () => setMaster(!masterMode)); tool('master-close', () => setMaster(false));
  const insertNum = () => addEl('text', { x: deck.w - 100, y: deck.h - 50, w: 80, h: 34, paras: [{ runs: [{ t: NUM_FIELD, size: 16, color: '#718096' }], align: 'right' }] });
  const newSection = () => {
    if (masterMode) return;
    const owner=deck, source=slide(), previous=source.section;
    void askSectionName('Nowa sekcja').then(n => {
      if (n && !disposed && root.isConnected && !masterMode && deck===owner && slide()===source && source.section===previous)
        act(()=>{addSection(owner,owner.slides.indexOf(source),n);});
    });
  };
  const curSection = () => (masterMode ? undefined : deck.slides[cur].section);
  const inMaster = { disabled: () => masterMode };
  let notesBefore: Snapshot | undefined;
  function commitNotes() {
    if (!notesBefore) return;
    commit(notesBefore);
    notesBefore = undefined;
  }
  notesEl.addEventListener('focus', finishEdit);
  notesEl.addEventListener('input', () => {
    if(masterMode||disposed||!root.isConnected)return;
    if(!validSlideText(notesEl.value)){notesEl.value=slide().notes??'';toast(root,'Notatki zawierają znaki niedozwolone w pliku prezentacji.');return;}
    if (!notesBefore) notesBefore = snap();
    slide().notes = notesEl.value || undefined;
    drafts.schedule();
  });
  notesEl.addEventListener('blur', commitNotes);
  const slideSetting=async(predicate:(s:Slide)=>boolean,title:string,fields:(s:Slide)=>ObjectField[],build:(s:Slide,values:string[])=>Partial<Slide>|undefined,error:string)=>{
    if(masterMode||disposed||!root.isConnected)return;
    finishEdit();const owner=deck,target=slide(),before=JSON.stringify(target);
    if(!predicate(target))return;
    const r=await dialog(root,title,fields(target));
    if(!r||disposed||!root.isConnected||masterMode||deck!==owner||slide()!==target||JSON.stringify(target)!==before||!predicate(target))return;
    const patch=build(target,r);if(!patch){toast(root,error);return;}act(()=>Object.assign(target,patch));
  };
  const speedModes:Record<string,TransitionSpeed>={'Szybkie':'fast','Normalne':'med','Wolne':'slow'};
  const transitionSpeedDialog=()=>slideSetting(s=>!!s.transition,'Szybkość przejścia slajdu',s=>[{label:'Szybkość',value:Object.keys(speedModes).find(k=>speedModes[k]===(s.transitionSpeed??'med'))??'Normalne',options:Object.keys(speedModes)}],(_s,[mode])=>{
    const speed=Object.prototype.hasOwnProperty.call(speedModes,mode)?speedModes[mode]:undefined;
    return validTransitionSpeed(speed)?{transitionSpeed:speed==='med'?undefined:speed}:undefined;
  },'Wybierz prawidłową szybkość przejścia.');
  const directionModes:Record<string,TransitionDirection>={'Z prawej do lewej':'left','Z lewej do prawej':'right','Z dołu do góry':'up','Z góry do dołu':'down'};
  const directional=(s:Slide)=>s.transition==='push'||s.transition==='wipe';
  const transitionDirectionDialog=()=>slideSetting(directional,'Kierunek przejścia slajdu',s=>[{label:'Kierunek',value:Object.keys(directionModes).find(k=>directionModes[k]===(s.transitionDirection??'left'))??'Z prawej do lewej',options:Object.keys(directionModes)}],(_s,[mode])=>{
    const d=Object.prototype.hasOwnProperty.call(directionModes,mode)?directionModes[mode]:undefined;
    return validTransitionDirection(d)?{transitionDirection:d==='left'?undefined:d}:undefined;
  },'Wybierz prawidłowy kierunek przejścia.');
  const zoomDirectionDialog=()=>slideSetting(s=>s.transition==='zoom','Kierunek powiększenia',s=>[{label:'Kierunek',value:s.zoomDirection==='out'?'Pomniejszenie':'Powiększenie',options:['Powiększenie','Pomniejszenie']}],(_s,[mode])=>mode==='Powiększenie'?{zoomDirection:undefined}:mode==='Pomniejszenie'?{zoomDirection:'out'}:undefined,'Wybierz prawidłowy kierunek.');
  const splitOrientationDialog=()=>slideSetting(s=>s.transition==='split','Oś rozsunięcia',s=>[{label:'Oś',value:s.splitOrientation==='horizontal'?'Pozioma (góra i dół)':'Pionowa (lewo i prawo)',options:['Pionowa (lewo i prawo)','Pozioma (góra i dół)']}],(_s,[axis])=>{
    const v=axis==='Pozioma (góra i dół)'?'horizontal':axis==='Pionowa (lewo i prawo)'?'vertical':undefined;
    return validSplitOrientation(v)?{splitOrientation:v==='vertical'?undefined:v}:undefined;
  },'Wybierz prawidłową oś rozsunięcia.');
  const splitDirectionDialog=()=>slideSetting(s=>s.transition==='split','Kierunek rozsunięcia',s=>[{label:'Kierunek',value:s.splitDirection==='in'?'Od krawędzi do środka':'Od środka do krawędzi',options:['Od środka do krawędzi','Od krawędzi do środka']}],(_s,[mode])=>{
    const v=mode==='Od krawędzi do środka'?'in':mode==='Od środka do krawędzi'?'out':undefined;
    return validSplitDirection(v)?{splitDirection:v==='out'?undefined:v}:undefined;
  },'Wybierz prawidłowy kierunek rozsunięcia.');
  const patternOrientationDialog=()=>slideSetting(s=>isPatternTransition(s.transition),'Orientacja wzoru',s=>[{label:'Orientacja',value:s.patternOrientation==='vertical'?'Pionowa':'Pozioma',options:['Pozioma','Pionowa']}],(_s,[v])=>{
    const axis=v==='Pozioma'?'horizontal':v==='Pionowa'?'vertical':undefined;
    return validPatternOrientation(axis)?{patternOrientation:axis==='horizontal'?undefined:axis}:undefined;
  },'Wybierz prawidłową orientację.');
  const wheelSpokesDialog=()=>slideSetting(s=>s.transition==='wheel','Liczba sektorów',s=>[{label:'Sektory',value:String(validWheelSpokes(s.wheelSpokes)?s.wheelSpokes:4),options:['1','2','3','4','8']}],(_s,[v])=>{
    const n=Number(v);return validWheelSpokes(n)?{wheelSpokes:n===4?undefined:n}:undefined;
  },'Wybierz 1, 2, 3, 4 lub 8 sektorów.');
  const coverModes:Record<string,CoverDirection>={...directionModes,'W lewo i w górę':'up-left','W prawo i w górę':'up-right','W lewo i w dół':'down-left','W prawo i w dół':'down-right'};
  const coverDirectionDialog=()=>slideSetting(s=>s.transition==='cover','Kierunek nasuwania',s=>[{label:'Kierunek',value:Object.keys(coverModes).find(k=>coverModes[k]===(s.coverDirection??'left'))??'Z prawej do lewej',options:Object.keys(coverModes)}],(_s,[mode])=>{
    const v=Object.prototype.hasOwnProperty.call(coverModes,mode)?coverModes[mode]:undefined;
    return validCoverDirection(v)?{coverDirection:v==='left'?undefined:v}:undefined;
  },'Wybierz prawidłowy kierunek nasuwania.');
  const advanceDialog=()=>slideSetting(()=>true,'Automatyczne przejście do następnego slajdu',s=>[{label:'Sekundy (od 0,1 do 3600; 0 = ręcznie)',value:String(s.advanceAfter??0)}],(_s,[raw])=>{
    const seconds=decimal(raw);if(seconds===0)return {advanceAfter:undefined};if(!validAdvanceAfter(seconds))return;
    return {advanceAfter:Math.round(seconds*1000)/1000};
  },'Podaj czas od 0,1 do 3600 sekund albo 0 dla ręcznego przejścia.');
  const applyTransition=(s:Slide,v:Slide['transition'])=>{
    s.transition=v;
    if(v!=='push'&&v!=='wipe')delete s.transitionDirection;
    if(v!=='zoom')delete s.zoomDirection;
    if(v!=='split'){delete s.splitOrientation;delete s.splitDirection;}
    if(!isPatternTransition(v))delete s.patternOrientation;
    if(v!=='wheel')delete s.wheelSpokes;
    if(v!=='cover')delete s.coverDirection;
    if(!v)delete s.transitionSpeed;
  };
  transEl.addEventListener('change', () => { if(masterMode||disposed||!root.isConnected)return; const v = (transEl.value || undefined) as Slide['transition']; act(() => applyTransition(slide(),v)); });
  const setAnim = (e: El, v: El['anim']) => {
    if (v) {
      const def = animDef(v); e.anim = v;
      if (!def?.dir) delete e.animDirection;
      if (isInstant(v)) delete e.animDuration; else if (def?.ms) e.animDuration ??= def.ms;
    } else { delete e.anim; delete e.animOrder; delete e.animDuration; delete e.animDirection; delete e.animStart; delete e.animDelay; }
  };
  $('anim').addEventListener('change', () => { const v = ($('anim') as HTMLSelectElement).value as El['anim'] || undefined; act(() => { for (const e of selEls()) setAnim(e, v); }); });
  $('trans-all').addEventListener('click', () => { if(masterMode||disposed||!root.isConnected)return; const v = (transEl.value || undefined) as Slide['transition']; const source=slide(),speed=source.transitionSpeed,direction=source.transitionDirection,zoom=source.zoomDirection,axis=source.splitOrientation,split=source.splitDirection,pattern=source.patternOrientation,spokes=source.wheelSpokes,cover=source.coverDirection;act(()=>{deck.slides.forEach(s=>{applyTransition(s,v);if(v)s.transitionSpeed=speed;if(v==='push'||v==='wipe')s.transitionDirection=direction;if(v==='zoom')s.zoomDirection=zoom;if(v==='split'){s.splitOrientation=axis;s.splitDirection=split;}if(isPatternTransition(v))s.patternOrientation=pattern;if(v==='wheel')s.wheelSpokes=spokes;if(v==='cover')s.coverDirection=cover;});}); toast(root, v ? 'Przejście zastosowane do wszystkich slajdów' : 'Usunięto przejścia ze wszystkich slajdów'); });
  syncMetaFn = () => { syncMeta(); syncLayouts(); }; syncMetaFn();

  // ---------- pokaz slajdów ----------
  let show: HTMLElement | null = null;
  function play(from = cur, presenter = false, fullscreen = true) {
    if (show || disposed || !root.isConnected || !deck.slides.length) return;
    finishEdit(); setMaster(false);
    let i = Number.isInteger(from) ? Math.max(0,Math.min(deck.slides.length-1,from)) : cur;
    const visible=(start:number,dir:1|-1)=>{
      for(let j=start;j>=0&&j<deck.slides.length;j+=dir)if(!deck.slides[j].hidden)return j;
      return -1;
    };
    if(deck.slides[i].hidden){const next=visible(i,1);i=next>=0?next:visible(i,-1);}
    if(i<0){toast(root,'Wszystkie slajdy są pomijane w pokazie.');return;}
    const returnFocus=document.activeElement instanceof HTMLElement?document.activeElement:null;
    const overlay = document.createElement('div'); overlay.className = 'show' + (presenter ? ' presenter' : '');
    show = overlay;
    overlay.setAttribute('role','dialog');
    overlay.setAttribute('aria-modal','true');
    overlay.setAttribute('aria-label',presenter?'Widok prowadzącego':'Pokaz slajdów');
    overlay.tabIndex=-1;
    const box = document.createElement('div'); box.className = 'stage showstage';
    let nextBox: HTMLElement | null = null, notesBox: HTMLElement | null = null, countEl: HTMLElement | null = null, timerEl: HTMLElement | null = null, mainEl: HTMLElement | null = null, nextWrap: HTMLElement | null = null;
    let timer=0,clockStarted=Date.now(),clockElapsed=0,clockRunning=true;
    const updateClock=()=>{if(timerEl){const seconds=Math.floor((clockElapsed+(clockRunning?Date.now()-clockStarted:0))/1000);timerEl.textContent=`${String(Math.floor(seconds/60)).padStart(2,'0')}:${String(seconds%60).padStart(2,'0')}`;}};
    let transitionAnimation:Animation|undefined,underlay:HTMLElement|undefined,underlayTimer=0;
    const effectStyle=document.createElement('style');
    const clearUnderlay=()=>{
      if(underlayTimer)window.clearTimeout(underlayTimer);underlayTimer=0;underlay?.remove();underlay=undefined;
      effectStyle.textContent='';
    };
    if (presenter) {
      show.innerHTML = '<div class="pv-main"></div><aside class="pv-side" style="overflow:auto"><div class="pv-label">Następny slajd</div><div class="pv-next"><div class="stage pv-nstage"></div></div><div class="pv-info"><span class="pv-count"></span><span class="pv-timer" aria-label="Czas prezentacji">00:00</span></div><div class="row"><label for="show-progress" data-role="visible-progress-label">Postęp pokazu</label><progress id="show-progress" data-role="visible-progress" max="1" value="0" style="width:7em"></progress><span data-role="visible-progress-count"></span></div><div class="row"><button type="button" class="btn" data-show="clock-pause" aria-keyshortcuts="T">Wstrzymaj zegar</button><button type="button" class="btn" data-show="clock-reset" aria-keyshortcuts="R">Wyzeruj zegar</button></div><div class="row"><button type="button" class="btn" data-show="prev">Wstecz</button><button type="button" class="btn" data-show="next">Dalej</button><button type="button" class="btn" data-show="close">Zakończ pokaz</button></div><div class="row"><button type="button" class="btn" data-show="slide-prev">Poprzedni slajd</button><button type="button" class="btn" data-show="slide-next">Następny slajd</button></div><div class="row"><button type="button" class="btn" data-show="slide-first">Pierwszy slajd</button><button type="button" class="btn" data-show="slide-last">Ostatni slajd</button></div><form class="row" data-role="show-jump"><label for="show-slide-number">Numer slajdu</label><input id="show-slide-number" data-show="slide-number" type="number" min="1" step="1" required style="width:5em"><button type="submit" class="btn" data-show="jump">Przejdź</button></form><div data-role="show-jump-status" role="status"></div><div class="row"><button type="button" class="btn" data-show="black" aria-pressed="false">Czarny ekran</button><button type="button" class="btn" data-show="white" aria-pressed="false">Biały ekran</button></div><div class="row"><button type="button" class="btn" data-show="auto-pause" aria-keyshortcuts="P" aria-pressed="false">Wstrzymaj auto-przejścia</button><span data-role="auto-remaining" aria-label="Czas do następnego slajdu"></span></div><div class="row"><div class="pv-label">Notatki</div><button type="button" class="btn" data-show="notes-toggle" aria-pressed="false" aria-controls="show-notes">Ukryj notatki</button></div><div class="row" data-role="notes-font"><label for="show-notes-size">Rozmiar notatek</label><input id="show-notes-size" type="range" data-show="notes-size" min="14" max="36" step="2" value="20"></div><div id="show-notes" class="pv-notes" style="min-height:80px;font-size:20px"></div><div class="pv-help">← → krok · Home/End pierwszy/ostatni · P auto-przejścia · T zegar · R wyzeruj · Esc koniec</div></aside>';
      mainEl = show.querySelector('.pv-main'); mainEl!.append(box);
      nextBox = show.querySelector('.pv-nstage'); nextWrap = show.querySelector('.pv-next'); notesBox = show.querySelector('.pv-notes'); countEl = show.querySelector('.pv-count'); timerEl = show.querySelector('.pv-timer');
      clockStarted=Date.now();
      timer=window.setInterval(()=>{updateClock();updateAdvanceInfo();},250);
      const pause=overlay.querySelector<HTMLButtonElement>('[data-show=clock-pause]')!;
      pause.addEventListener('click',()=>{if(clockRunning){clockElapsed+=Date.now()-clockStarted;clockRunning=false;pause.textContent='Wznów zegar';}else{clockStarted=Date.now();clockRunning=true;pause.textContent='Wstrzymaj zegar';}updateClock();});
      overlay.querySelector('[data-show=clock-reset]')?.addEventListener('click',()=>{clockElapsed=0;clockStarted=Date.now();updateClock();});
      const notesToggle=overlay.querySelector<HTMLButtonElement>('[data-show=notes-toggle]')!,notesSize=overlay.querySelector<HTMLInputElement>('[data-show=notes-size]')!,fontRow=overlay.querySelector<HTMLElement>('[data-role=notes-font]')!;
      notesSize.addEventListener('input',()=>{
        const size=notesSize.valueAsNumber;if(Number.isFinite(size)&&size>=14&&size<=36)notesBox!.style.fontSize=size+'px';
      });
      notesToggle.addEventListener('click',()=>{
        const hidden=!notesBox!.hidden;notesBox!.hidden=hidden;fontRow.hidden=hidden;
        fontRow.style.display=hidden?'none':'';notesSize.disabled=hidden;
        notesToggle.textContent=hidden?'Pokaż notatki':'Ukryj notatki';notesToggle.setAttribute('aria-pressed',String(hidden));
      });
    } else show.append(box);
    overlay.append(effectStyle);document.body.appendChild(show);
    let first = true;
    let step = 0; // ile animowanych obiektów już się pojawiło na bieżącym slajdzie
    const animEls = () => animationSteps(deck.slides[i].els);
    const autoFirst = () => (animEls()[0]?.auto ? 1 : 0);
    const reduced=()=>typeof matchMedia==='function'&&matchMedia('(prefers-reduced-motion: reduce)').matches;
    const clipFrom=(direction:AnimationDirection)=>direction==='right'?'inset(0 0 0 100%)':direction==='top'?'inset(0 0 100% 0)':direction==='bottom'?'inset(100% 0 0 0)':'inset(0 100% 0 0)';
    let advanceTimer=0,advanceDeadline=0,advanceRemaining:number|undefined,transitionDeadline=0;
    let manualPause=false,visibilityPause=false;
    const autoInfo=overlay.querySelector<HTMLElement>('[data-role=auto-remaining]');
    const autoPause=overlay.querySelector<HTMLButtonElement>('[data-show=auto-pause]');
    const jumpInput=overlay.querySelector<HTMLInputElement>('[data-show=slide-number]');
    const jumpStatus=overlay.querySelector<HTMLElement>('[data-role=show-jump-status]');
    if(jumpInput)jumpInput.max=String(deck.slides.length);
    const updateAdvanceInfo=()=>{
      if(!autoInfo)return;
      if(!validAdvanceAfter(deck.slides[i].advanceAfter)){
        autoInfo.textContent='Ręczne przejście';return;
      }
      if(step<animEls().length){autoInfo.textContent='Oczekuje na animacje';return;}
      const remaining=advanceTimer?Math.max(0,advanceDeadline-Date.now()):advanceRemaining;
      if(remaining===undefined){autoInfo.textContent='Ręczne przejście';return;}
      const secs=Math.ceil(remaining/1000);
      autoInfo.textContent=(manualPause||visibilityPause||blank?'Wstrzymano: ':'Za ')+String(Math.floor(secs/60)).padStart(2,'0')+':'+String(secs%60).padStart(2,'0');
    };
    const splitStyle=document.createElement('style');
    splitStyle.textContent=(['vertical','horizontal'] as const).flatMap(axis=>(['out','in'] as const).map(direction=>{
      const [from,to]=splitClipFrames(axis,direction);
      return `@keyframes paker-split-${axis}-${direction}{from{clip-path:${from}}to{clip-path:${to}}}`;
    })).join('');
    overlay.append(splitStyle);
    const clearAdvance=()=>{if(advanceTimer)window.clearTimeout(advanceTimer);advanceTimer=0;};
    const pauseAdvance=()=>{if(advanceTimer){advanceRemaining=Math.max(0,advanceDeadline-Date.now());clearAdvance();}updateAdvanceInfo();};
    const resumeAdvance=()=>{
      if(advanceTimer||advanceRemaining===undefined||step<animEls().length||blank||manualPause||visibilityPause||show!==overlay){updateAdvanceInfo();return;}
      advanceDeadline=Date.now()+advanceRemaining;
      advanceTimer=window.setTimeout(()=>{
        advanceTimer=0;
        if(show!==overlay)return;
        if(blank||manualPause||visibilityPause){advanceRemaining=0;updateAdvanceInfo();return;}
        advanceRemaining=undefined;next();
      },advanceRemaining);
      updateAdvanceInfo();
    };
    const resetAdvance=(effectDelay=0)=>{
      clearAdvance();const seconds=deck.slides[i].advanceAfter;
      const delay=Math.max(effectDelay, Math.max(0,transitionDeadline-Date.now()));
      advanceRemaining=validAdvanceAfter(seconds)?Math.round(seconds*1000)+delay:undefined;resumeAdvance();
    };
    const visibilityChanged=()=>{
      if(show!==overlay)return;
      visibilityPause=document.visibilityState==='hidden';
      if(visibilityPause)pauseAdvance();else resumeAdvance();
    };
    if(autoPause)autoPause.addEventListener('click',()=>{
      manualPause=!manualPause;autoPause.setAttribute('aria-pressed',String(manualPause));
      autoPause.textContent=manualPause?'Wznów auto-przejścia':'Wstrzymaj auto-przejścia';
      if(manualPause)pauseAdvance();else resumeAdvance();
    });
    const applyAnim = (animate: boolean) => {
      const nodes = Array.from(box.querySelectorAll<HTMLElement>('.sel-el:not(.mst)'));
      animEls().forEach((group, k) => group.items.forEach(({ el: e, at }) => {
        const d = nodes.find(node => node.dataset.id === e.id), cls = animDef(e.anim)?.cls; if (!d) return;
        if (k >= step) { if (cls === 'entr') d.style.visibility = 'hidden'; return; }
        const playing = animate && k === step - 1 && !reduced(), base = d.style.transform;
        if (!playing) { if (cls === 'exit') d.style.visibility = 'hidden'; else if (e.anim === 'grow') d.style.transform = `scale(1.5) ${base}`.trim(); if (!animate || k !== step - 1) return; }
        if (isInstant(e.anim)) {
          if (playing && at) { d.style.visibility = cls === 'entr' ? 'hidden' : ''; window.setTimeout(() => { if (d.isConnected) d.style.visibility = cls === 'entr' ? '' : 'hidden'; }, at); }
          else if (cls === 'exit') d.style.visibility = 'hidden';
          return;
        }
        d.classList.add('an-' + e.anim);
        const duration = animMs(e);
        d.style.animationDuration = duration + 'ms';
        if (e.anim === 'wipe') d.dataset.animDirection = validAnimationDirection(e.animDirection) ? e.animDirection : 'left';
        if (!playing) d.style.animation = 'none';
        else if (typeof d.animate === 'function') {
          d.style.animation = 'none';
          d.animate(keyframes(e, deck, base), { duration, ...(at ? { delay: at } : {}), easing: cls === 'emph' ? 'ease-in-out' : 'ease-out', ...(cls === 'exit' || e.anim === 'grow' ? { fill: 'both' as const } : at ? { fill: 'backwards' as const } : {}) });
        } else if (cls === 'exit') d.style.visibility = 'hidden';
      }));
    };
    const autoplay = () => { if (typeof HTMLMediaElement !== 'undefined') for (const m of Array.from(box.querySelectorAll<HTMLMediaElement>('[data-auto="1"]'))) void Promise.resolve(m.play?.()).catch(() => 0); };
    // Animations and resizing rebuild the slide DOM. Retain the same visible
    // focused hyperlink on this slide, or restore focus to the show shell on
    // a navigation/hidden target rather than dropping it to the document.
    const repaint=(animate:boolean, preserveLink:boolean)=>{
      const active=document.activeElement;
      const focused=active instanceof HTMLElement&&box.contains(active);
      const links=Array.from(box.querySelectorAll<HTMLAnchorElement>('a[href]'));
      const index=links.indexOf(active as HTMLAnchorElement),href=index>=0?links[index].getAttribute('href'):null;
      // Odtwarzany film lub dźwięk gra dalej, gdy kolejny krok animacji przerysowuje slajd.
      const live=preserveLink?Array.from(box.querySelectorAll<HTMLMediaElement>('.sel-el>video,.sel-el>audio')).map(m=>({id:m.closest<HTMLElement>('.sel-el')!.dataset.id,m,run:!m.paused})):[];
      paintSlide(box,deck,deck.slides[i],undefined,true);applyAnim(animate);
      for(const {id,m,run} of live){const slot=Array.from(box.querySelectorAll<HTMLElement>('.sel-el:not(.mst)')).find(n=>n.dataset.id===id)?.querySelector('video,audio');if(slot){slot.replaceWith(m);if(run)void Promise.resolve(m.play?.()).catch(()=>0);}}
      if(focused){
        const candidate=preserveLink&&index>=0?box.querySelectorAll<HTMLAnchorElement>('a[href]')[index]:undefined;
        if(candidate&&candidate.getAttribute('href')===href&&candidate.closest<HTMLElement>('.sel-el')?.style.visibility!=='hidden')candidate.focus({preventScroll:true});
        else overlay.focus({preventScroll:true});
      }
    };
    const draw = (fromPrev = false, resizing = false) => {
      const source=deck.slides[i],tr=source.transition;
      if(!resizing){
        clearUnderlay();
        if(!first&&!reduced()&&(tr==='cover'||isMaskTransition(tr))){
          // Preserve the actual last presented frame under the incoming
          // masked/covered slide. It cannot participate in focus or clicks.
          underlay=box.cloneNode(true) as HTMLElement;underlay.className='stage transition-underlay';
          Object.assign(underlay.style,{position:'absolute',left:'50%',top:'50%',transformOrigin:'center',animation:'none',clipPath:'none',pointerEvents:'none'});
          underlay.setAttribute('aria-hidden','true');underlay.setAttribute('inert','');
          for(const node of underlay.querySelectorAll<HTMLElement>('.an-appear,.an-fade,.an-wipe'))node.style.animation='none';
          box.before(underlay);
        }
        step = fromPrev ? animEls().length : autoFirst();
      }
      if (presenter && mainEl) {
        const k = Math.min(mainEl.clientWidth / deck.w, mainEl.clientHeight / deck.h) * 0.96;
        box.style.transform = `translate(-50%,-50%) scale(${k})`;
        const nk = nextWrap!.clientWidth / deck.w; nextBox!.style.transform = `scale(${nk})`; nextWrap!.style.height = deck.h * nk + 'px';
        nextBox!.style.width = deck.w + 'px'; nextBox!.style.height = deck.h + 'px';
        const following=visible(i+1,1);
        if (following >= 0) paintSlide(nextBox!, deck, deck.slides[following]); else nextBox!.innerHTML = '<div class="pv-end">Koniec pokazu</div>';
        notesBox!.textContent = deck.slides[i].notes || '(brak notatek do tego slajdu)';
        countEl!.textContent = `Slajd ${i + 1} z ${deck.slides.length}`;
        const shown=deck.slides.filter(s=>!s.hidden).length,position=deck.slides.slice(0,i+1).filter(s=>!s.hidden).length;
        const progress=overlay.querySelector<HTMLProgressElement>('[data-role=visible-progress]'),progressCount=overlay.querySelector<HTMLElement>('[data-role=visible-progress-count]');
        if(progress){progress.max=shown;progress.value=position;progress.setAttribute('aria-valuetext',`${position} z ${shown} widocznych slajdów`);}
        if(progressCount)progressCount.textContent=`${position}/${shown}`;
        for(const [which,target] of [['slide-first',visible(0,1)],['slide-last',visible(deck.slides.length-1,-1)]] as const){
          const button=overlay.querySelector<HTMLButtonElement>('[data-show='+which+']');if(button)button.disabled=target===i;
        }
        if(jumpInput&&!resizing){jumpInput.value=String(i+1);if(jumpStatus)jumpStatus.textContent='';}
      } else {
        const k = Math.min(innerWidth / deck.w, innerHeight / deck.h);
        box.style.transform = `translate(-50%,-50%) scale(${k})`;
      }
      if(underlay)underlay.style.transform=box.style.transform;
      repaint(!resizing&&!fromPrev&&step===1&&autoFirst()===1,resizing);
      if(!resizing){
        autoplay();
        transitionAnimation?.cancel();transitionAnimation=undefined;
        for(const c of Array.from(box.classList))if(c.startsWith('tr-'))box.classList.remove(c);
        box.style.animation='';box.style.animationDuration='';box.style.animationName='';box.style.animationTimingFunction='';
        transitionDeadline=0;
        delete box.dataset.transitionDirection;delete box.dataset.transitionSpeed;delete box.dataset.zoomDirection;
        delete box.dataset.splitOrientation;delete box.dataset.splitDirection;delete box.dataset.patternOrientation;delete box.dataset.wheelSpokes;delete box.dataset.coverDirection;
        void box.offsetWidth;
        if(tr&&!first){
          box.classList.add('tr-'+tr);
          const speed=validTransitionSpeed(source.transitionSpeed)?source.transitionSpeed:'med';
          const duration=transitionDurationMs(speed),direction=validTransitionDirection(source.transitionDirection)?source.transitionDirection:'left';
          box.dataset.transitionSpeed=speed;box.style.animationDuration=duration+'ms';
          if(tr==='push'||tr==='wipe')box.dataset.transitionDirection=direction;
          if(tr==='zoom')box.dataset.zoomDirection=source.zoomDirection??'in';
          const axis=validSplitOrientation(source.splitOrientation)?source.splitOrientation:'vertical',split=validSplitDirection(source.splitDirection)?source.splitDirection:'out';
          if(tr==='split'){
            box.dataset.splitOrientation=axis;box.dataset.splitDirection=split;
            box.style.animationName=`paker-split-${axis}-${split}`;
          }
          const mask=isMaskTransition(tr)?maskTransitionFrames(tr,validPatternOrientation(source.patternOrientation)?source.patternOrientation:'horizontal',validWheelSpokes(source.wheelSpokes)?source.wheelSpokes:4):undefined;
          const cover=tr==='cover'?(validCoverDirection(source.coverDirection)?source.coverDirection:'left'):undefined;
          if(isPatternTransition(tr))box.dataset.patternOrientation=validPatternOrientation(source.patternOrientation)?source.patternOrientation:'horizontal';
          if(tr==='wheel')box.dataset.wheelSpokes=String(validWheelSpokes(source.wheelSpokes)?source.wheelSpokes:4);
          if(cover)box.dataset.coverDirection=cover;
          if(!reduced())transitionDeadline=Date.now()+duration;
          if(reduced())box.style.animation='none';
          else if(mask||cover){
            const base=box.style.transform,frames:Keyframe[]=mask?mask.map(clipPath=>({clipPath})):[{transform:base+' '+coverOffset(cover!)},{transform:base}];
            if(typeof box.animate==='function'){
              box.style.animation='none';transitionAnimation=box.animate(frames,{duration,easing:'linear'});
            }else{
              const css=frames.map((f,k)=>`${100*k/(frames.length-1)}%{${f.clipPath?'clip-path:'+f.clipPath:'transform:'+f.transform}}`).join('');
              effectStyle.textContent=`@keyframes paker-mask-transition{${css}}`;
              box.style.animationName='paker-mask-transition';box.style.animationTimingFunction='linear';
            }
            underlayTimer=window.setTimeout(clearUnderlay,duration+50);
          }else if(typeof box.animate==='function'){
            const base=box.style.transform;
            const offset=direction==='left'?'translateX(100%)':direction==='right'?'translateX(-100%)':direction==='up'?'translateY(100%)':'translateY(-100%)';
            const fromDir:AnimationDirection=direction==='left'?'right':direction==='right'?'left':direction==='up'?'bottom':'top';
            const frames:Keyframe[]=tr==='fade'?[{opacity:0},{opacity:1}]:tr==='push'?[{transform:base+' '+offset},{transform:base}]:tr==='zoom'?[{transform:base+` scale(${source.zoomDirection==='out'?1.3:.7})`,opacity:0},{transform:base,opacity:1}]:tr==='wipe'?[{clipPath:clipFrom(fromDir)},{clipPath:'inset(0)'}]:splitClipFrames(axis,split).map(clipPath=>({clipPath}));
            box.style.animation='none';transitionAnimation=box.animate(frames,{duration,easing:'ease-out'});
          }
        }
        resetAdvance();
      }
      first = false;
    };
    let enteredFullscreen=false;
    const fullscreenChanged = () => {
      if (document.fullscreenElement===overlay) enteredFullscreen=true;
      else if (enteredFullscreen) close();
    };
    const close = () => {
      if (show!==overlay) return;
      window.removeEventListener('paker:leave', close); clearInterval(timer);clearAdvance();clearUnderlay();transitionAnimation?.cancel();
      document.removeEventListener('keydown', key, true); window.removeEventListener('resize', resizeH);
      document.removeEventListener('fullscreenchange', fullscreenChanged);
      document.removeEventListener('visibilitychange',visibilityChanged);
      show = null;
      if (document.fullscreenElement===overlay) document.exitFullscreen?.().catch(() => 0);
      overlay.remove();
      if (disposed || !root.isConnected) return;
      if (cur!==i) {sel=null;multi.clear();}
      cur = i; render();
      if (returnFocus?.isConnected) returnFocus.focus();
    };
    const next = () => {
      if(step<animEls().length){
        const effect=animEls()[step];step++;repaint(true,true);
        if(step>=animEls().length)resetAdvance(reduced()?0:effect.ms);
        return;
      }
      nextSlide();
    };
    const nextSlide=()=>{
      const following=visible(i+1,1);
      if(following>=0){i=following;draw();}else close();
    };
    const previousSlide=()=>{
      const previous=visible(i-1,-1);
      if(previous>=0){i=previous;draw(true);}
    };
    const prev = () => {
      if (step > autoFirst() && animEls().length) { step--; clearAdvance();advanceRemaining=undefined;repaint(false,true);updateAdvanceInfo();return; }
      previousSlide();
    };
    let digits = '', lastDigit = 0, blank = '';
    const screen = (color: string) => {
      blank = color;
      const area = mainEl ?? show!;
      area.style.backgroundColor = color;
      box.style.visibility = color ? 'hidden' : '';if(underlay)underlay.style.visibility=color?'hidden':'';
      if(color){pauseAdvance();overlay.focus();}else resumeAdvance();
      overlay.querySelector('[data-show=black]')?.setAttribute('aria-pressed',String(color==='black'));
      overlay.querySelector('[data-show=white]')?.setAttribute('aria-pressed',String(color==='white'));
    };
    const key = (e: KeyboardEvent) => {
      if (e.defaultPrevented || e.isComposing || e.ctrlKey || e.altKey || e.metaKey) return;
      if (e.key==='Tab') {
        e.preventDefault(); e.stopPropagation();
        const buttons=[...Array.from(overlay.querySelectorAll<HTMLElement>('button[data-show]:not(:disabled),input[data-show]:not(:disabled)')),...(blank?[]:Array.from(box.querySelectorAll<HTMLElement>('a[href]')).filter(a=>a.closest<HTMLElement>('.sel-el')?.style.visibility!=='hidden'))];
        if (!buttons.length) return;
        const index=buttons.indexOf(document.activeElement as HTMLElement);
        const nextIndex=index<0?(e.shiftKey?buttons.length-1:0):(index+(e.shiftKey?-1:1)+buttons.length)%buttons.length;
        buttons[nextIndex].focus();
        return;
      }
      if(e.key!=='Escape'&&e.target instanceof Element&&e.target.closest('input[data-show]')){e.stopPropagation();return;}
      if(presenter&&!e.repeat&&/^[ptr]$/i.test(e.key)){
        const control=({'p':'auto-pause','t':'clock-pause','r':'clock-reset'} as const)[e.key.toLowerCase() as 'p'|'t'|'r'];
        e.preventDefault();e.stopPropagation();overlay.querySelector<HTMLButtonElement>('[data-show='+control+']')?.click();return;
      }
      if (['Enter',' '].includes(e.key) && e.target instanceof Element && e.target.closest('button[data-show],a[href]')) return;
      if (!/^[bw0-9]$/i.test(e.key) && !['Escape','Home','End','ArrowRight','ArrowDown','PageDown',' ','Enter','ArrowLeft','ArrowUp','PageUp','Backspace'].includes(e.key)) return;
      e.preventDefault(); e.stopPropagation();
      if (e.key === 'Escape') { close(); return; }
      if (/^[bw]$/i.test(e.key)) {
        const color = e.key.toLowerCase() === 'b' ? 'black' : 'white';
        screen(blank === color ? '' : color); digits = ''; return;
      }
      if (blank) { screen(''); return; }
      if (Date.now() - lastDigit > 4000) digits = '';
      if (/^[0-9]$/.test(e.key)) {
        digits = (digits + e.key).slice(-8); lastDigit = Date.now(); return;
      }
      if (digits && e.key === 'Enter') {
        const target = Number(digits) - 1; digits = '';
        if (deck.slides[target] && !deck.slides[target].hidden) { i = target; draw(); }
        return;
      }
      digits = '';
      if (e.key === 'Home') { const first=visible(0,1);if(first>=0){i=first;draw();} }
      else if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(e.key)) next();
      else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(e.key)) prev();
      else if (e.key === 'End') {const last=visible(deck.slides.length-1,-1);if(last>=0){i=last;draw();}}
    };
    overlay.querySelector('[data-show=prev]')?.addEventListener('click',()=>{if(blank)screen('');else prev();});
    overlay.querySelector('[data-show=next]')?.addEventListener('click',()=>{if(blank)screen('');else next();});
    overlay.querySelector('[data-show=close]')?.addEventListener('click',close);
    overlay.querySelector('[data-show=slide-prev]')?.addEventListener('click',()=>{if(blank)screen('');previousSlide();});
    overlay.querySelector('[data-show=slide-next]')?.addEventListener('click',()=>{if(blank)screen('');nextSlide();});
    const goBoundary=(dir:1|-1)=>{
      const target=visible(dir===1?0:deck.slides.length-1,dir);
      if(target<0||target===i)return;
      if(blank)screen('');i=target;draw();overlay.focus({preventScroll:true});
    };
    overlay.querySelector('[data-show=slide-first]')?.addEventListener('click',()=>goBoundary(1));
    overlay.querySelector('[data-show=slide-last]')?.addEventListener('click',()=>goBoundary(-1));
    overlay.querySelector('[data-show=black]')?.addEventListener('click',()=>screen(blank==='black'?'':'black'));
    overlay.querySelector('[data-show=white]')?.addEventListener('click',()=>screen(blank==='white'?'':'white'));
    overlay.querySelector('[data-role=show-jump]')?.addEventListener('submit',e=>{
      e.preventDefault();if(!jumpInput)return;
      const n=jumpInput.valueAsNumber,index=n-1;
      if(!Number.isSafeInteger(n)||!deck.slides[index]||deck.slides[index].hidden){
        if(jumpStatus)jumpStatus.textContent='Wpisz numer widocznego slajdu.';return;
      }
      if(blank)screen('');
      digits='';i=index;draw();overlay.focus({preventScroll:true});
    });
    window.addEventListener('paker:leave', close, { once: true });
    document.addEventListener('keydown', key, true);
    document.addEventListener('fullscreenchange', fullscreenChanged);
    document.addEventListener('visibilitychange',visibilityChanged);
    const resizeH = () => draw(false, true);
    window.addEventListener('resize', resizeH);
    const surface = mainEl ?? show;
    let touch: Touch | undefined, suppressClick = 0;
    surface.addEventListener('touchstart', e => { touch = e.touches.length === 1 ? e.touches[0] : undefined; }, {passive:true});
    surface.addEventListener('touchcancel', () => { touch = undefined; });
    surface.addEventListener('touchend', e => {
      const start = touch, end = e.changedTouches[0]; touch = undefined;
      if (!start || !end || e.touches.length) return;
      const dx = end.clientX - start.clientX;
      if (Math.abs(dx) < 50 || Math.abs(dx) < Math.abs(end.clientY - start.clientY) * 1.5) return;
      suppressClick = Date.now() + 400;
      if (blank) screen(''); else if (dx < 0) next(); else prev();
    });
    surface.addEventListener('click', e => {
      if(Date.now()<suppressClick){e.preventDefault();return;}
      if(e.target instanceof Element&&e.target.closest('a[href]'))return;
      if (blank) { screen(''); return; }
      const rect = surface.getBoundingClientRect();
      if (e.clientX < rect.left + rect.width / 4) prev(); else next();
    });
    if (fullscreen&&!document.fullscreenElement) overlay.requestFullscreen?.().then(()=>{
      if (document.fullscreenElement!==overlay) return;
      if (show===overlay) enteredFullscreen=true;
      else document.exitFullscreen?.().catch(()=>0);
    }).catch(()=>0);
    draw();
    overlay.focus();
  }
  $('presenter').addEventListener('click', () => play(cur, true));
  tool('play', () => play());

  // ---------- pliki ----------
  const fileOpens = fileImportGate(() => state() + JSON.stringify(editing), () => !disposed && root.isConnected, () => toast(root, 'Przerwano otwieranie: prezentacja została zmieniona. Spróbuj ponownie.'));
  window.addEventListener('paker:leave', fileOpens.close, {once:true});
  async function loadFile(f: File) {
    finishEdit();
    if (baseline && state() !== baseline && !confirm('Otworzyć inny plik i porzucić niezapisane zmiany?')) return;
    const current = fileOpens.begin();
    const ext = f.name.split('.').pop()?.toLowerCase();
    try {
      const buf = await readMaybeEncrypted(root, f, current);
      if (!buf || !current()) return;
      const d = ext === 'odp' ? await (await import('./odp')).importOdp(buf) : await (await import('./pptx')).importPptx(buf);
      if (!d.slides.length) d.slides.push(blankSlide());
      await ensureChartPreviews(d);
      if (!current()) return;
      if (ext === 'pptm' || ext === 'potx' || ext === 'ppsx' || ext === 'ppsm') toast(root, ext === 'pptm' || ext === 'ppsm' ? 'Plik z makrami: makra są pomijane, a zapis będzie zwykłym PPTX.' : 'Plik otwarty jako prezentacja.');
      lastFmt = ext === 'odp' ? 'odp' : 'pptx';
      deck = d; cur = 0; sel = null; masterMode = false; collapsed.clear(); undo.length = 0; redo.length = 0;
      title.value = f.name.replace(/\.[^.]+$/, '');
      saves.reset(); render(); baseline = state(); draftSave(); void addRecent(f, 'prezentacje'); toast(root, `Otwarto: ${f.name}`);
      const unsure = ext === 'odp' ? undefined : (await import('./pptx')).approximatedSlides.get(d);
      if (unsure) { const list = unsure.slice(0, 10).join(', ') + (unsure.length > 10 ? '…' : ''); setTimeout(() => { if (root.isConnected && deck === d) toast(root, `Część obiektów pokazano w przybliżeniu. Sprawdź slajdy: ${list}`); }, 3600); }
    } catch (e) { if (current()) { console.error(e); toast(root, 'Nie udało się otworzyć pliku: ' + (e as Error).message); } }
  }
  function slidesJob(): PrintJob {
    const paper = slidePrintSize(deck.w, deck.h, false);
    const digital = slidePrintSize(deck.w, deck.h, true);
    const pages = (pdf: boolean) => deck.slides.map((sl) => {
      const {width,height,scale,left,top} = pdf ? digital : paper;
      const frame = document.createElement('div');
      frame.className = 'pslide';
      frame.style.left = left + 'px';
      frame.style.top = top + 'px';
      frame.style.width = width + 'px';
      frame.style.height = height + 'px';
      const box = frame.appendChild(document.createElement('div'));
      paintSlide(box, deck, sl);
      box.style.position = 'relative';
      box.style.transformOrigin = '0 0';
      box.style.transform = 'scale(' + scale + ')';
      return frame.outerHTML;
    }).join('');
    return { name: (title.value.trim() || 'Prezentacja').replace(/[\\/:*?"<>|]+/g, '_'), paper: { width: 210, height: 297 }, landscape: paper.landscape,
      html: pages(false), css: paper.landscape ? 'size:A4 landscape; margin:8mm' : 'size:A4 portrait; margin:8mm',
      pdfHtml: pages(true), pdfCss: `size:${deck.w}pt ${deck.h}pt; margin:0` };
  }

  async function save(fmt: 'pptx' | 'odp' | 'pdf', deliver = download, reuse = false) {
    finishEdit();
    const capturing = deliver !== download;
    if (!capturing) deliver = saves.writer(reuse);
    const savingState = state();
    try {
      if (fmt === 'pdf') { await printJob(slidesJob()); return; }
      const name = (title.value.trim() || 'Prezentacja').replace(/[\\/:*?"<>|]/g, '_');
      const snapshot: Deck = JSON.parse(savingState).deck;
      if (fmt === 'odp') { await ensureChartPreviews(snapshot); if (snapshot.slides.some((sl) => sl.els.some((e) => e.raw && e.type !== 'chart'))) toast(root, 'Uwaga: schematy i inne zachowane obiekty z PowerPointa zapisują się tylko w PPTX.'); }
      const data = fmt === 'odp' ? await (await import('./odp')).exportOdp(snapshot) : await (await import('./pptx')).exportPptx(snapshot);
      if (!(await deliver(`${name}.${fmt}`, data as BlobPart, fmt === 'odp' ? 'application/vnd.oasis.opendocument.presentation' : 'application/vnd.openxmlformats-officedocument.presentationml.presentation'))) return;
      if (capturing) return;
      if (state() !== savingState) return;
      lastFmt = fmt; baseline = state(); draftSave();
      toast(root, `Zapisano ${name}.${fmt}`);
      return true;
    } catch (error) {
      if (capturing) throw error;
      toast(root, 'Błąd zapisu lub drukowania: ' + (error as Error).message);
    }
  }
  mountShare(root, slidesJob, (fmt, deliver) => save(fmt as 'pptx' | 'odp', deliver));
  const menu = $('savemenu');
  mountSaveMenu($('save'), menu);
  menu.querySelectorAll<HTMLButtonElement>('button').forEach((b) => b.addEventListener('click', () => save(b.dataset.fmt as 'pptx' | 'odp' | 'pdf')));
  // ---------- pasek menu
  const press = (id: string) => () => $(id).click();
  const choose = (id: string, v: string) => () => { const s = $<HTMLSelectElement>(id); s.value = v; s.dispatchEvent(new Event('change')); };
  const picked = { disabled: () => !selEl() };
  const changeCanvas=(w:number,h:number)=>act(()=>{if(!resizeDeckCanvas(deck,w,h))toast(root,'Niepoprawny rozmiar slajdu.');});
  async function customCanvas(){
    const owner=deck,before=state();
    const values=await dialog(root,'Rozmiar slajdów (punkty)',[{label:'Szerokość (72–4032 pt)',value:String(deck.w),type:'number'},{label:'Wysokość (72–4032 pt)',value:String(deck.h),type:'number'}]);
    if(!values||disposed||!root.isConnected||deck!==owner||state()!==before)return;
    const [w,h]=values.map(Number);
    if(![w,h].every(n=>Number.isFinite(n)&&n>=72&&n<=4032)){toast(root,'Podaj rozmiar od 72 do 4032 pt.');return;}
    changeCanvas(w,h);
  }

  // Object-level formatting dialogs deliberately target one selected object.
  // Never apply a delayed response to a different slide, selection or edit.
  const textObject=(e:El)=>e.type==='text'||e.type==='rect'||e.type==='roundRect'||e.type==='ellipse'||isPolygon(e.type);
  const imageObject=(e:El)=>e.type==='image';
  const outlineObject=(e:El)=>isLine(e.type)?(e.lineW??3)>0:(imageObject(e)||textObject(e))&&!!e.line&&(e.lineW??1)>0;
  const oneSelected=(predicate:(e:El)=>boolean)=>{
    const selected=selEls();
    return selected.length===1&&predicate(selected[0])?selected[0]:null;
  };
  const decimal=(raw:string):number|undefined=>{
    const value=raw.trim();
    if(!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)$/.test(value))return;
    const n=Number(value.replace(',','.'));
    return Number.isFinite(n)?n:undefined;
  };
  const sameValue=<T>(values:T[]):T|undefined=>values.length&&values.every(x=>x===values[0])?values[0]:undefined;
  type ObjectField={label:string;value:string;type?:string;options?:string[]};
  async function objectSettings(predicate:(e:El)=>boolean,caption:string,fields:(e:El)=>ObjectField[],build:(e:El,values:string[])=>Partial<El>|undefined,error:string){
    finishEdit();
    const target=oneSelected(predicate);if(!target||disposed||!root.isConnected)return;
    const owner=slide(),ownerDeck=deck,mode=masterMode,before=JSON.stringify(target);
    const values=await dialog(root,caption,fields(target));
    if(!values||disposed||!root.isConnected||deck!==ownerDeck||masterMode!==mode||slide()!==owner||oneSelected(predicate)!==target||editing!==null||JSON.stringify(target)!==before)return;
    const patch=build(target,values);
    if(!patch){toast(root,error);return;}
    act(()=>Object.assign(target,patch));
  }
  const allSelected=(predicate:(e:El)=>boolean)=>{
    const selected=selEls();
    return selected.length&&selected.every(predicate)?selected:[];
  };
  async function groupSettings(predicate:(e:El)=>boolean,caption:string,fields:(els:El[])=>ObjectField[],build:(e:El,values:string[])=>Partial<El>|undefined,error:string){
    finishEdit();
    const targets=allSelected(predicate);if(!targets.length||disposed||!root.isConnected)return;
    const owner=slide(),ownerDeck=deck,mode=masterMode,before=targets.map(e=>JSON.stringify(e));
    const values=await dialog(root,caption,fields(targets));
    if(!values||disposed||!root.isConnected||deck!==ownerDeck||masterMode!==mode||slide()!==owner||editing!==null)return;
    const now=allSelected(predicate);
    if(now.length!==targets.length||targets.some((e,i)=>now[i]!==e||JSON.stringify(e)!==before[i]))return;
    const patches=targets.map(e=>build(e,values));
    if(patches.some(p=>p===undefined)){toast(root,error);return;}
    if(patches.every(p=>!Object.keys(p!).length))return;
    act(()=>targets.forEach((e,i)=>Object.assign(e,patches[i]!)));
  }
  const opacityGroup=(kind:'opacity'|'fillOpacity'|'lineOpacity',test:(e:El)=>boolean,label:string)=>()=>groupSettings(test,label,els=>{
    const same=sameValue(els.map(e=>e[kind]??1));
    return [{label:'Krycie 0–100% (puste = bez zmian)',value:same===undefined?'':String(Math.round(same*100000)/1000)}];
  },(_e,[raw])=>{
    if(!raw.trim())return {};
    const value=decimal(raw);if(value===undefined||!validImageOpacity(value/100))return;
    return {[kind]:value===100?undefined:value/100};
  },'Podaj krycie od 0 do 100 procent.');
  const reorderTable=(axis:'row'|'col',at?:{r:number;c:number})=>objectSettings(e=>e.type==='table',axis==='row'?'Przenieś wiersz tabeli':'Przenieś kolumnę tabeli',e=>{
    const first=at?String((axis==='row'?at.r:at.c)+1):axis==='row'&&e.hdr?'2':'1';
    const count=axis==='row'?(e.cells?.length??0):(e.cells??[]).reduce((max,row)=>Math.max(max,row.length),0);
    return [{label:'Z pozycji (1–'+count+')',value:first},{label:'Na pozycję (1–'+count+')',value:String(count)}];
  },(e,values)=>{
    if(values.some(v=>!/^\d+$/.test(v.trim())))return;
    return tableReorder(e,axis,Number(values[0])-1,Number(values[1])-1);
  },'Nieprawidłowe pozycje lub chroniony wiersz nagłówka.');
  const trackChange=(axis:'row'|'col',duplicate:boolean,at?:{r:number;c:number})=>objectSettings(e=>e.type==='table',
    duplicate?(axis==='row'?'Powiel wiersz tabeli':'Powiel kolumnę tabeli'):(axis==='row'?'Wysokość wiersza tabeli':'Szerokość kolumny tabeli'),e=>{
    const count=axis==='row'?(e.cells?.length??0):(e.cells??[]).reduce((max,row)=>Math.max(max,row.length),0);
    const first=at?(axis==='row'?at.r:at.c)+1:duplicate&&axis==='row'&&e.hdr&&count>1?2:1;
    const value=tableShares(axis==='row'?e.rowH:e.colW,count)[first-1]*(axis==='row'?e.h:e.w);
    return [{label:'Pozycja (1–'+count+')',value:String(first)},...(!duplicate?[{label:'Rozmiar w jednostkach slajdu',value:String(Math.round(value*100)/100)}]:[])];
  },(e,values)=>{
    if(!/^\d+$/.test(values[0].trim()))return;
    const index=Number(values[0])-1;
    if(duplicate)return tableTrackChange(e,axis,index,{duplicate:true});
    const size=decimal(values[1]);return size===undefined?undefined:tableTrackChange(e,axis,index,{size});
  },'Nieprawidłowa pozycja lub rozmiar tabeli.');
  function selectedTableSession(){
    const active=document.activeElement instanceof HTMLElement?document.activeElement.closest<HTMLElement>('td[data-r][data-c]'):null;
    const at=active&&stage.contains(active)&&active.closest<HTMLElement>('.sel-el')?.dataset.id===editing?{r:Number(active.dataset.r),c:Number(active.dataset.c)}:undefined;
    finishEdit();
    const target=oneSelected(e=>e.type==='table');if(!target||disposed||!root.isConnected)return;
    const owner=slide(),ownerDeck=deck,mode=masterMode,before=JSON.stringify(target);
    const current=()=>!disposed&&root.isConnected&&deck===ownerDeck&&masterMode===mode&&slide()===owner&&oneSelected(e=>e.type==='table')===target&&editing===null&&JSON.stringify(target)===before;
    const rows=target.cells?.length??0,cols=(target.cells??[]).reduce((max,row)=>Math.max(max,row.length),0);
    if(!rows||!cols)return;
    return {target,current,rows,cols,at};
  }
  type TableSession=NonNullable<ReturnType<typeof selectedTableSession>>;
  function rangeFields(session:TableSession,at?:{r:number;c:number}):ObjectField[]{
    const {rows,cols}=session;
    return [{label:`Pierwszy wiersz (1–${rows})`,value:String((at?.r??0)+1)},{label:`Pierwsza kolumna (1–${cols})`,value:String((at?.c??0)+1)},
      {label:`Ostatni wiersz (1–${rows})`,value:String(at?at.r+1:rows)},{label:`Ostatnia kolumna (1–${cols})`,value:String(at?at.c+1:cols)}];
  }
  function readTableRange(target:El,values:string[]):TableRange|undefined{
    if(values.length<4||values.slice(0,4).some(v=>!/^\d+$/.test(v.trim())))return;
    const [r1,c1,r2,c2]=values.slice(0,4).map(v=>Number(v)-1),range={r1,c1,r2,c2};return validTableRange(target,range)?range:undefined;
  }
  async function chooseTableRange(session:TableSession,caption:string,at?:{r:number;c:number}):Promise<TableRange|undefined>{
    const values=await dialog(root,caption,rangeFields(session,at));if(!values||!session.current())return;
    const range=readTableRange(session.target,values);if(!range)toast(root,'Nieprawidłowy zakres tabeli.');return range;
  }
  async function cellFormatDialog(at?:{r:number;c:number},bulk=false){
    const session=selectedTableSession();if(!session)return;
    const {target,current,rows,cols}=session;at??=session.at;
    let range:TableRange|undefined;
    if(bulk)range=await chooseTableRange(session,'Wybierz zakres do formatowania',at);
    else{
      if(!at){const values=await dialog(root,'Wybierz komórkę tabeli',[{label:`Wiersz (1–${rows})`,value:'1'},{label:`Kolumna (1–${cols})`,value:'1'}]);
        if(!values||!current())return;if(values.some(v=>!/^\d+$/.test(v.trim()))){toast(root,'Nieprawidłowa komórka.');return;}at={r:Number(values[0])-1,c:Number(values[1])-1};}
      if(at)range={r1:at.r,r2:at.r,c1:at.c,c2:at.c};
    }
    if(!range||!current()||!validTableRange(target,range))return;
    const {r1:r,c1:c}=range;
    const st=tableCellStyle(target,r,c),yn=(v?:boolean)=>v?'Tak':'Nie',flags=['Tak','Nie'];
    const alignments=['Do lewej','Wyśrodkuj','Do prawej','Wyjustuj'],horizontal=['left','center','right','justify'] as const;
    const anchors=['Do góry','Do środka','Do dołu'],vertical=['top','middle','bottom'] as const;
    // A range can contain different styles. Do not copy the first cell's
    // unrelated properties into every other cell on submit.
    const keep='Bez zmian',initial=(v:string)=>bulk?keep:v,options=(v:string[])=>bulk?[keep,...v]:v;
    const values=await dialog(root,bulk?`Format zakresu ${r+1}:${c+1} – ${range.r2+1}:${range.c2+1}`:`Format komórki ${r+1}:${c+1}`,[
      {label:'Wypełnienie (#RRGGBB lub transparent)',value:initial(st.fill??'#ffffff')},
      {label:'Kolor tekstu (#RRGGBB)',value:initial(st.color??'#222222')},
      {label:'Rozmiar czcionki (pt)',value:initial(String(st.size??18))},
      {label:'Czcionka (puste = domyślna)',value:initial(st.font??'')},
      {label:'Pogrubienie',value:initial(yn(st.b)),options:options(flags)},{label:'Pochylenie',value:initial(yn(st.i)),options:options(flags)},
      {label:'Podkreślenie',value:initial(yn(st.u)),options:options(flags)},{label:'Przekreślenie',value:initial(yn(st.strike)),options:options(flags)},
      {label:'Wyrównanie poziome',value:initial(alignments[horizontal.indexOf(st.align??'left')]),options:options(alignments)},
      {label:'Wyrównanie pionowe',value:initial(anchors[vertical.indexOf(st.anchor??'middle')]),options:options(anchors)}
    ]);
    if(!values||!current())return;
    const unchanged=(i:number)=>bulk&&values[i].trim()===keep;
    const fill=values[0].trim().toLowerCase(),color=values[1].trim().toLowerCase(),size=decimal(values[2]),font=safeFontFamily(values[3]);
    const align=horizontal[alignments.indexOf(values[8])],anchor=vertical[anchors.indexOf(values[9])];
    const hex=(v:string)=>/^#[0-9a-f]{6}$/.test(v);
    if((!unchanged(0)&&!(hex(fill)||fill==='transparent'))||(!unchanged(1)&&!hex(color))||(!unchanged(2)&&!validFontSize(size))||(!unchanged(3)&&!!values[3].trim()&&!font)||values.slice(4,8).some((v,i)=>!unchanged(i+4)&&!flags.includes(v))||(!unchanged(8)&&!align)||(!unchanged(9)&&!anchor)){toast(root,'Nieprawidłowy format komórki. Nic nie zmieniono.');return;}
    const style:TableCellStyle={};
    if(!unchanged(0))style.fill=fill;if(!unchanged(1))style.color=color;
    if(!unchanged(2)&&validFontSize(size))style.size=size;
    if(!unchanged(3))style.font=font;
    const keys=['b','i','u','strike'] as const;
    keys.forEach((key,i)=>{if(!unchanged(i+4))style[key]=values[i+4]==='Tak';});
    if(!unchanged(8))style.align=align;if(!unchanged(9))style.anchor=anchor;
    if(!Object.keys(style).length)return;
    const patch=formatTableRange(target,range,style,true);if(patch)act(()=>Object.assign(target,patch));
  }
  async function cellGeometryDialog(at?:{r:number;c:number}){
    const session=selectedTableSession();if(!session)return;const {target,current}=session;
    const range=await chooseTableRange(session,'Krawędzie i marginesy komórek — zakres',at??session.at);if(!range||!current())return;
    const labels=['Lewa','Górna','Prawa','Dolna'],keep='Bez zmian';
    const fields:ObjectField[]=[];for(const [i] of TABLE_SIDES.entries()){
      fields.push({label:`${labels[i]} krawędź — grubość (pt; 0 = brak, puste = domyślna)`,value:keep},
        {label:`${labels[i]} krawędź — kolor (#RRGGBB; puste = domyślny)`,value:keep});
    }
    for(const [i] of TABLE_SIDES.entries())fields.push({label:`Margines ${labels[i].toLowerCase()} (pt; puste = domyślny)`,value:keep});
    const values=await dialog(root,'Krawędzie i marginesy komórek',fields);if(!values||!current())return;
    const update:TableGeometryUpdate={borders:{},padding:{}};
    for(const [i,side] of TABLE_SIDES.entries()){
      const raw=values[2*i].trim(),color=values[2*i+1].trim(),padRaw=values[8+i].trim();
      const width=raw===keep?undefined:raw===''?null:decimal(raw);
      const pad=padRaw===keep?undefined:padRaw===''?null:decimal(padRaw);
      if((raw!==keep&&raw!==''&&(width===undefined||width===null||width<0||width>1584))||(color!==keep&&color!==''&&!/^#[0-9a-f]{6}$/i.test(color))){toast(root,'Nieprawidłowa krawędź. Nic nie zmieniono.');return;}
      if(padRaw!==keep&&padRaw!==''&&(pad===undefined||pad===null||pad<0||pad>2147483647/12700)){toast(root,'Nieprawidłowy margines. Nic nie zmieniono.');return;}
      if(raw!==keep||color!==keep)update.borders![side]={width,color:color===keep?undefined:color===''?null:color.toLowerCase()};
      if(pad!==undefined)update.padding![side]=pad;
    }
    const patch=formatTableGeometryRange(target,range,update);if(patch)act(()=>Object.assign(target,patch));
  }
  async function tableRangeAction(kind:'copy-style'|'clear-style'|'clear-content'|'fill'|'tsv'|'csv',at?:{r:number;c:number}){
    const session=selectedTableSession();if(!session)return;const {target,current,rows,cols}=session;at??=session.at;
    const title=kind==='copy-style'?'Kopiuj format komórki na zakres':kind==='clear-style'?'Wyczyść formatowanie zakresu':kind==='clear-content'?'Wyczyść zawartość zakresu':kind==='fill'?'Wypełnij zakres tekstem':kind==='csv'?'Kopiuj zakres tabeli jako CSV':'Kopiuj zakres tabeli jako TSV';
    const fields=rangeFields(session,kind==='copy-style'?undefined:at);
    if(kind==='copy-style')fields.push({label:`Wiersz komórki źródłowej (1–${rows})`,value:String((at?.r??0)+1)},{label:`Kolumna komórki źródłowej (1–${cols})`,value:String((at?.c??0)+1)});
    if(kind==='fill')fields.push({label:'Tekst dla wszystkich komórek',value:'',type:'textarea'});
    const values=await dialog(root,title,fields);if(!values||!current())return;
    const range=readTableRange(target,values);if(!range){toast(root,'Nieprawidłowy zakres tabeli.');return;}
    if(kind==='tsv'||kind==='csv'){
      const format=kind.toUpperCase(),text=kind==='csv'?tableRangeCsv(target,range):tableRangeTsv(target,range);if(text===undefined){toast(root,'Zakres jest za duży do skopiowania.');return;}
      try{if(!navigator.clipboard?.writeText)throw new Error('clipboard unavailable');await navigator.clipboard.writeText(text);toast(root,'Skopiowano zakres jako '+format+'.');}
      catch{if(current())await dialog(root,'Skopiuj zaznaczony tekst '+format+' ręcznie',[{label:'Dane '+format,value:text,type:'textarea'}]);}return;
    }
    let patch:Partial<El>|undefined;
    if(kind==='copy-style'){
      if(values.slice(4,6).some(v=>!/^\d+$/.test(v.trim()))){toast(root,'Nieprawidłowa komórka źródłowa.');return;}
      patch=copyTableCellFormat(target,Number(values[4])-1,Number(values[5])-1,range);
    }else if(kind==='clear-style')patch=clearTableRangeFormat(target,range);
    else patch=fillTableRange(target,range,kind==='fill'?values[4]:'');
    if(!patch){toast(root,'Nieprawidłowy lub zbyt duży zakres. Nic nie zmieniono.');return;}
    act(()=>Object.assign(target,patch));
  }
  async function extraTableRange(kind:'series'|'edge'|'borders'|'trim'|'transpose'|'split',at?:{r:number;c:number}){
    const session=selectedTableSession();if(!session)return;const {target,current}=session;at??=session.at;
    const caption=kind==='series'?'Wypełnij serią liczbową':kind==='edge'?'Powiel pierwszy wiersz lub kolumnę':kind==='borders'?'Ustaw układ obramowania':kind==='transpose'?'Transponuj kwadratowy zakres':kind==='split'?'Rozdziel tekst na sąsiednie kolumny':'Usuń zbędne spacje z zakresu';
    const fields=rangeFields(session,at),directions=['Wierszami','Kolumnami'],edges=['Pierwszy wiersz','Pierwsza kolumna'],presets=['Tylko zewnętrzne','Tylko wewnętrzne','Wszystkie','Bez obramowania'],delimiters=['Przecinek','Średnik','Tabulator'];
    if(kind==='series')fields.push({label:'Początek (liczba dziesiętna)',value:'1'},{label:'Krok',value:'1'},{label:'Kolejność',value:directions[0],options:directions});
    if(kind==='edge')fields.push({label:'Źródło danych i formatowania',value:edges[0],options:edges});
    if(kind==='split')fields.push({label:'Separator',value:delimiters[0],options:delimiters},{label:'Istniejące wartości',value:'Chroń dane',options:['Chroń dane','Zastąp istniejące wartości']});
    if(kind==='borders')fields.push({label:'Układ',value:presets[0],options:presets},{label:'Szerokość',value:'1'},{label:'Kolor (#RRGGBB)',value:'#999999'});
    const values=await dialog(root,caption,fields);if(!values||!current())return;
    const range=readTableRange(target,values);if(!range){toast(root,'Nieprawidłowy zakres.');return;}
    let patch:Partial<El>|undefined;
    if(kind==='series'&&directions.includes(values[6]))patch=tableNumberSeries(target,range,values[4],values[5],values[6]===directions[0]?'row':'col');
    else if(kind==='edge'&&edges.includes(values[4]))patch=tableFillFromEdge(target,range,values[4]===edges[0]?'row':'col');
    else if(kind==='borders'&&presets.includes(values[4])){
      const width=decimal(values[5]);if(width!==undefined)patch=tableRangeBorderPreset(target,range,(['outside','inside','all','none'] as const)[presets.indexOf(values[4])],width,values[6].trim());
    }else if(kind==='trim')patch=tableTrimRange(target,range);
    else if(kind==='transpose')patch=tableTransposeSquare(target,range);
    else if(kind==='split'&&delimiters.includes(values[4])&&['Chroń dane','Zastąp istniejące wartości'].includes(values[5]))patch=tableTextToColumns(target,range,([',',';','\t'] as const)[delimiters.indexOf(values[4])],values[5]==='Zastąp istniejące wartości');
    if(!patch){toast(root,'Nieprawidłowe dane lub zbyt duży zakres. Nic nie zmieniono.');return;}
    if(Object.keys(patch).length)act(()=>Object.assign(target,patch));
  }
  const extraTrackDialog=(reverse:boolean,at?:{r:number;c:number})=>objectSettings(e=>e.type==='table',reverse?'Odwróć kolejność zakresu wierszy/kolumn':'Zamień miejscami dwa wiersze lub kolumny',e=>[
    {label:'Rodzaj',value:'Wiersze',options:['Wiersze','Kolumny']},
    {label:'Pierwsza pozycja (od 1)',value:String(Math.max(e.hdr?2:1,(at?.r??0)+1))},
    {label:'Druga pozycja (od 1)',value:String(e.cells?.length??1)}
  ],(e,[axis,a,b])=>{
    if(!['Wiersze','Kolumny'].includes(axis)||!/^\d+$/.test(a.trim())||!/^\d+$/.test(b.trim()))return;
    return (reverse?tableReverseTracks:tableSwapTracks)(e,axis==='Wiersze'?'row':'col',Number(a)-1,Number(b)-1);
  },'Nieprawidłowe pozycje lub chroniony nagłówek.');
  const removeDuplicates=(at?:{r:number;c:number})=>objectSettings(e=>e.type==='table','Usuń powtórzone wiersze według wybranej kolumny',e=>[
    {label:'Pierwszy wiersz (od 1)',value:String(Math.max(e.hdr?2:1,(at?.r??0)+1))},
    {label:'Ostatni wiersz (od 1)',value:String(e.cells?.length??1)},
    {label:'Kolumna klucza (identyczny tekst, także puste)',value:String((at?.c??0)+1)}
  ],(e,[a,b,c])=>{
    if([a,b,c].some(v=>!/^\d+$/.test(v.trim())))return;
    return tableRemoveDuplicateRows(e,Number(c)-1,Number(a)-1,Number(b)-1);
  },'Nieprawidłowy zakres lub chroniony nagłówek.');
  async function pasteTableDataDialog(transpose=false,at?:{r:number;c:number}){
    const session=selectedTableSession();if(!session)return;const {target,current,rows,cols}=session;at??=session.at;
    const kinds=['TSV (tabulatory)','CSV (przecinki lub średniki)'];
    const values=await dialog(root,transpose?'Wklej dane z transpozycją':'Wklej dane CSV/TSV do tabeli',[
      {label:'Wiersz początkowy (1–'+rows+')',value:String((at?.r??0)+1)},
      {label:'Kolumna początkowa (1–'+cols+')',value:String((at?.c??0)+1)},
      {label:'Format danych',value:kinds[0],options:kinds},
      {label:'Wklej dane z arkusza lub pliku tekstowego',value:'',type:'textarea'}
    ]);
    if(!values||!current())return;
    if(values.slice(0,2).some(v=>!/^\d+$/.test(v.trim()))||!kinds.includes(values[2])){toast(root,'Nieprawidłowa komórka początkowa lub format.');return;}
    const patch=pasteTableData(target,Number(values[0])-1,Number(values[1])-1,values[3],values[2]===kinds[0]?'tsv':'csv',transpose);
    if(!patch){toast(root,'Dane są uszkodzone, zbyt duże lub nie mieszczą się w tabeli. Nic nie zmieniono.');return;}
    act(()=>Object.assign(target,patch));
  }
  async function transferTableRangeDialog(move=false,at?:{r:number;c:number}){
    const session=selectedTableSession();if(!session)return;const {target,current,rows,cols}=session;at??=session.at;
    const values=await dialog(root,move?'Przenieś komórki tabeli':'Kopiuj komórki tabeli wraz z formatem',[
      ...rangeFields(session,at),
      {label:'Wiersz docelowy (1–'+rows+')',value:String((at?.r??0)+1)},
      {label:'Kolumna docelowa (1–'+cols+')',value:String((at?.c??0)+1)}
    ]);
    if(!values||!current())return;
    const range=readTableRange(target,values);
    if(!range||values.slice(4,6).some(v=>!/^\d+$/.test(v.trim()))){toast(root,'Nieprawidłowy zakres lub komórka docelowa.');return;}
    const patch=transferTableRange(target,range,Number(values[4])-1,Number(values[5])-1,move);
    if(!patch){toast(root,'Zakres nie mieści się w tabeli. Nic nie zmieniono.');return;}
    act(()=>Object.assign(target,patch));
  }
  async function crossTableDialog(at?:{r:number;c:number}){
    const session=selectedTableSession();if(!session)return;const {target,current}=session;at??=session.at;
    const owner=slide(),choices=owner.els.filter(e=>e.type==='table'&&e!==target);
    if(!choices.length)return;
    const snapshots=choices.map(e=>JSON.stringify(e));
    const labels=choices.map((e,i)=>(i+1)+'. '+(safeObjectName(e.name)??'Tabela')+' ('+(e.cells?.length??0)+'×'+(e.cells??[]).reduce((n,r)=>Math.max(n,r.length),0)+')');
    const operations=['Kopiuj z formatem','Przenieś z formatem'];
    const values=await dialog(root,'Przenieś lub kopiuj komórki do innej tabeli',[
      ...rangeFields(session,at),
      {label:'Tabela docelowa',value:labels[0],options:labels},
      {label:'Wiersz docelowy',value:'1'},{label:'Kolumna docelowa',value:'1'},
      {label:'Operacja',value:operations[0],options:operations}
    ]);
    if(!values||!current())return;
    const range=readTableRange(target,values),index=labels.indexOf(values[4]),dest=choices[index];
    if(!range||!dest||!owner.els.includes(dest)||JSON.stringify(dest)!==snapshots[index]||values.slice(5,7).some(v=>!/^\d+$/.test(v.trim()))||!operations.includes(values[7])){toast(root,'Nieprawidłowy zakres lub tabela docelowa.');return;}
    const result=transferBetweenSlideTables(target,dest,range,Number(values[5])-1,Number(values[6])-1,values[7]===operations[1]);
    if(!result){toast(root,'Zakres nie mieści się w tabeli docelowej. Nic nie zmieniono.');return;}
    act(()=>{Object.assign(target,result.source);Object.assign(dest,result.dest);});
  }
  const bulkTrackDialog=(add:boolean,at?:{r:number;c:number})=>objectSettings(e=>e.type==='table',
    add?'Wstaw wiele wierszy lub kolumn':'Usuń wiele wierszy lub kolumn',e=>{
    return [{label:'Rodzaj',value:'Wiersze',options:['Wiersze','Kolumny']},
      {label:add?'Wstaw przed pozycją (od 1)':'Pierwsza pozycja (od 1)',value:String(Math.max(e.hdr?2:1,(at?.r??0)+1))},
      {label:'Liczba pozycji',value:'1'}];
  },(e,[axis,index,count])=>{
    if(!['Wiersze','Kolumny'].includes(axis)||!/^\d+$/.test(index.trim())||!/^\d+$/.test(count.trim()))return;
    return tableEditTracks(e,axis==='Wiersze'?'row':'col',Number(index)-1,Number(count),add);
  },'Nieprawidłowy zakres lub chroniony nagłówek tabeli.');
  const sortRangeTable=(at?:{r:number;c:number})=>objectSettings(e=>e.type==='table','Sortuj wybrane wiersze tabeli',e=>{
    const rows=e.cells?.length??0,cols=(e.cells??[]).reduce((max,row)=>Math.max(max,row.length),0);
    return [{label:'Pierwszy wiersz (od 1)',value:String(Math.max(e.hdr?2:1,(at?.r??0)+1))},{label:'Ostatni wiersz (od 1)',value:String(rows)},{label:'Kolumna (1–'+cols+')',value:String((at?.c??0)+1)},
      {label:'Kolejność',value:'Rosnąco',options:['Rosnąco','Malejąco']},{label:'Porównanie',value:'Tekst',options:['Tekst','Liczby']}];
  },(e,[first,last,col,order,kind])=>{
    if([first,last,col].some(v=>!/^\d+$/.test(v.trim()))||!['Rosnąco','Malejąco'].includes(order)||!['Tekst','Liczby'].includes(kind))return;
    return sortSlideTable(e,Number(col)-1,order==='Rosnąco'?'asc':'desc',kind==='Liczby'?'number':'text',Number(first)-1,Number(last)-1);
  },'Nieprawidłowy zakres sortowania lub chroniony nagłówek.');
  const transposeTable=()=>objectSettings(e=>e.type==='table','Transponuj tabelę (zamień wiersze z kolumnami)',()=>[],e=>transposeSlideTable(e),'Nie można transponować tej tabeli.');
  const sortTable=(at?:{r:number;c:number})=>objectSettings(e=>e.type==='table','Sortuj wiersze tabeli',e=>{
    const cols=(e.cells??[]).reduce((max,row)=>Math.max(max,row.length),0);
    return [{label:`Kolumna (1–${cols})`,value:String((at?.c??0)+1)},{label:'Kolejność',value:'Rosnąco',options:['Rosnąco','Malejąco']},{label:'Porównanie',value:'Tekst',options:['Tekst','Liczby']}];
  },(e,[col,order,kind])=>{if(!/^\d+$/.test(col.trim())||!['Rosnąco','Malejąco'].includes(order)||!['Tekst','Liczby'].includes(kind))return;
    return sortSlideTable(e,Number(col)-1,order==='Rosnąco'?'asc':'desc',kind==='Liczby'?'number':'text');},'Nieprawidłowe sortowanie tabeli.');
  const imageOptions={disabled:()=>!oneSelected(imageObject)};
  const textOptions={disabled:()=>!oneSelected(textObject)};
  const outlineOptions={disabled:()=>!allSelected(outlineObject).length};
  const altText=()=>objectSettings(()=>true,'Tekst alternatywny',e=>[{label:'Opis dla czytników ekranu',value:e.alt??'',type:'textarea'}],(_e,[value])=>{
    if(!validSlideText(value)||value.length>32767)return;
    return {alt:value.trim()||undefined};
  },'Nieprawidłowy lub zbyt długi opis.');
  const linkObject=()=>objectSettings(()=>true,'Odnośnik obiektu',e=>[{label:'Adres https:// lub mailto: (puste = usuń)',value:e.href??''}],(_e,[value])=>{
    if(!value.trim())return {href:undefined};
    const href=safeSlideHref(value);return href?{href}:undefined;
  },'Podaj bezpieczny adres internetowy lub e-mail.');
  const sides=[['left','Od lewej'],['top','Od góry'],['right','Od prawej'],['bottom','Od dołu']] as const;
  const cropImage=()=>groupSettings(imageObject,'Kadrowanie obrazu (%)',els=>sides.map(([key,label])=>({label:label+' (0–99,9%; puste = bez zmian)',value:sameValue(els.map(e=>String(Math.round((e.crop?.[key]??0)*100000)/1000)))??''})),(e,values)=>{
    if(values.every(v=>!v.trim()))return {};
    const [left,top,right,bottom]=values.map((raw,i)=>raw.trim()?decimal(raw):(e.crop?.[sides[i][0]]??0)*100);
    if(left===undefined||top===undefined||right===undefined||bottom===undefined)return;
    const crop={left:left/100,top:top/100,right:right/100,bottom:bottom/100};
    if(!validImageCrop(crop))return;
    // Ujemny margines z pliku może zostać, ale nowego nie przyjmujemy.
    if(sides.some(([key])=>crop[key]<0&&Math.abs(crop[key]-(e.crop?.[key]??0))>1e-5))return;
    return {crop:Object.values(crop).some(Boolean)?crop:undefined};
  },'Podaj nieujemne marginesy; suma przeciwległych marginesów musi być mniejsza niż 100%.');
  const opacityImage=opacityGroup('opacity',imageObject,'Krycie obrazu (%)');
  const textMargins=()=>groupSettings(textObject,'Marginesy wewnętrzne pola (pt)',els=>sides.map(([key,label])=>({label:label+' (puste = bez zmian)',value:sameValue(els.map(e=>String(e.insets?.[key]??DEFAULT_TEXT_INSETS[key])))??''})),(e,values)=>{
    if(values.every(v=>!v.trim()))return {};
    const [left,top,right,bottom]=values.map((raw,i)=>raw.trim()?decimal(raw):(e.insets?.[sides[i][0]]??DEFAULT_TEXT_INSETS[sides[i][0]]));
    if(left===undefined||top===undefined||right===undefined||bottom===undefined)return;
    const insets={left,top,right,bottom};
    if(!validTextInsets(insets)||left+right>e.w||top+bottom>e.h)return;
    return {insets:customTextInsets(insets)};
  },'Marginesy muszą być nieujemne i mieścić się wewnątrz pola.');
  const toggleWrapping=()=>{
    finishEdit();const e=oneSelected(textObject);if(!e)return;
    act(()=>{e.noWrap=e.noWrap?undefined:true;});
  };
  const outlinePattern=()=>groupSettings(outlineObject,'Rodzaj obrysu',els=>{
    const patterns=els.map(e=>e.dash==='dash'?'Kreskowany':e.dash==='dot'?'Kropkowany':'Ciągły');
    return [{label:'Wzór linii',value:sameValue(patterns)??'Bez zmian',options:['Bez zmian','Ciągły','Kreskowany','Kropkowany']}];
  },(_e,[value])=>{
    if(value==='Bez zmian')return {};
    if(!['Ciągły','Kreskowany','Kropkowany'].includes(value))return;
    return {dash:value==='Kreskowany'?'dash':value==='Kropkowany'?'dot':undefined};
  },'Nieznany rodzaj obrysu.');
  const editableParas=(e:El):Para[]=>e.paras?.length?e.paras:[{runs:[{t:''}]}];
  const textLanguage=()=>groupSettings(textObject,'Język tekstu obiektu',els=>{
    const values=els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>r.lang??'domyślny')));
    return [{label:'Kod języka (np. pl-PL, en-US; domyślny = reset; puste = bez zmian)',value:sameValue(values)??''}];
  },(e,[value])=>{
    const raw=value.trim();if(!raw)return {};
    const lang=raw.toLowerCase()==='domyślny'?undefined:safeTextLanguage(raw);
    if(raw.toLowerCase()!=='domyślny'&&!lang)return;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,lang}))}))};
  },'Podaj poprawny kod języka, np. pl-PL lub en-US.');
  const paragraphSpacing=()=>objectSettings(textObject,'Odstępy akapitów obiektu',e=>{
    const paras=e.paras??[];
    const mode=sameValue(paras.map(p=>p.lineSpacingPt!==undefined?'Stała (pt)':p.lineSpacing!==undefined?'Procentowa':'Domyślna'))??'Bez zmian';
    const line=sameValue(paras.map(p=>p.lineSpacingPt!==undefined?String(p.lineSpacingPt):p.lineSpacing!==undefined?String(p.lineSpacing*100):''));
    return [{label:'Interlinia',value:mode,options:['Bez zmian','Domyślna','Procentowa','Stała (pt)']},
      {label:'Wartość interlinii (% lub pt)',value:line??''},
      {label:'Przed akapitem (pt; puste = bez zmian)',value:sameValue(paras.map(p=>p.spaceBefore===undefined?'':String(p.spaceBefore)))??''},
      {label:'Po akapicie (pt; puste = bez zmian)',value:sameValue(paras.map(p=>p.spaceAfter===undefined?'':String(p.spaceAfter)))??''}];
  },(e,[mode,raw,beforeRaw,afterRaw])=>{
    if(!['Bez zmian','Domyślna','Procentowa','Stała (pt)'].includes(mode))return;
    const n=decimal(raw),before=decimal(beforeRaw),after=decimal(afterRaw);
    if(mode==='Procentowa'&&(n===undefined||!validLineSpacing(n/100))||mode==='Stała (pt)'&&!validFixedLineSpacing(n))return;
    if(beforeRaw.trim()&&!validParagraphSpace(before)||afterRaw.trim()&&!validParagraphSpace(after))return;
    return {paras:editableParas(e).map(p=>{
      const next={...p};
      if(mode!=='Bez zmian'){
        next.lineSpacing=mode==='Procentowa'?n!/100:undefined;
        next.lineSpacingPt=mode==='Stała (pt)'?n:undefined;
      }
      if(beforeRaw.trim())next.spaceBefore=before;
      if(afterRaw.trim())next.spaceAfter=after;
      return next;
    })};
  },'Podaj dodatnią interlinię i nieujemne odstępy akapitu.');
  const characterTracking=()=>groupSettings(textObject,'Odstępy między znakami obiektu',els=>{
    const values=els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>r.tracking===undefined?'domyślny':String(r.tracking))));
    return [{label:'Odstęp w pt (−40 do 40; domyślny = reset; puste = bez zmian)',value:sameValue(values)??''}];
  },(e,[value])=>{
    const raw=value.trim();if(!raw)return {};
    const tracking=raw.toLowerCase()==='domyślny'?undefined:decimal(raw);
    if(raw.toLowerCase()!=='domyślny'&&!validTracking(tracking))return;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,tracking}))}))};
  },'Podaj odstęp znaków od −40 do 40 punktów.');

  const bulletObject=(e:El)=>textObject(e)&&!!e.paras?.some(p=>p.bullet);
  const bulletOptions={disabled:()=>!allSelected(bulletObject).length};
  const objectOptions={disabled:()=>selEls().length!==1};
  const fillObject=(e:El)=>textObject(e)&&!!e.fill;
  const lineObject=(e:El)=>isLine(e.type)&&(e.lineW??3)>0;
  const polygonOutline=(e:El)=>isPolygon(e.type)&&outlineObject(e);
  const fillOpacity=opacityGroup('fillOpacity',fillObject,'Krycie wypełnienia obiektu');
  const outlineOpacity=opacityGroup('lineOpacity',outlineObject,'Krycie obrysu obiektu');
  const capModes:Record<string,LineCap>={'Płaskie':'flat','Okrągłe':'round','Kwadratowe':'square'};
  const lineCap=()=>groupSettings(lineObject,'Zakończenia linii',els=>[{label:'Kształt zakończenia kreski',value:sameValue(els.map(e=>Object.keys(capModes).find(k=>capModes[k]===e.lineCap)??'Płaskie'))??'Bez zmian',options:['Bez zmian',...Object.keys(capModes)]}],(_e,[mode])=>{
    if(mode==='Bez zmian')return {};
    const value=Object.prototype.hasOwnProperty.call(capModes,mode)?capModes[mode]:undefined;
    return validLineCap(value)?{lineCap:value}:undefined;
  },'Wybierz prawidłowe zakończenie linii.');
  const joinModes:Record<string,LineJoin>={'Ostre':'miter','Zaokrąglone':'round','Ścięte':'bevel'};
  const lineJoin=()=>groupSettings(polygonOutline,'Połączenia narożników obrysu',els=>[{label:'Rodzaj narożnika',value:sameValue(els.map(e=>Object.keys(joinModes).find(k=>joinModes[k]===e.lineJoin)??'Ostre'))??'Bez zmian',options:['Bez zmian',...Object.keys(joinModes)]}],(_e,[mode])=>{
    if(mode==='Bez zmian')return {};
    const value=Object.prototype.hasOwnProperty.call(joinModes,mode)?joinModes[mode]:undefined;
    return validLineJoin(value)?{lineJoin:value}:undefined;
  },'Wybierz prawidłowy rodzaj narożnika.');
  const rotateObject=()=>groupSettings(e=>canRotate(e.type),'Obrót obiektu',els=>[{label:'Kąt każdego obiektu w stopniach (−360 do 360; puste = bez zmian)',value:sameValue(els.map(e=>String(e.rotation??0)))??''}],(_e,[raw])=>{
    if(!raw.trim())return {};
    const n=decimal(raw);if(n===undefined||Math.abs(n)>360)return;
    return {rotation:normalizeRotation(n)};
  },'Podaj kąt obrotu od −360 do 360 stopni.');
  const verticalText=()=>{const e=oneSelected(textObject);if(e)act(()=>{e.verticalText=!e.verticalText||undefined;});};
  const textAnchor=()=>groupSettings(textObject,'Wyrównanie pionowe tekstu',els=>[{label:'Położenie treści w obiekcie',value:sameValue(els.map(e=>e.anchor==='middle'?'Środek':e.anchor==='bottom'?'Dół':'Góra'))??'Bez zmian',options:['Bez zmian','Góra','Środek','Dół']}],(_e,[mode])=>{
    if(mode==='Bez zmian')return {};
    const anchor:El['anchor']=mode==='Góra'?'top':mode==='Środek'?'middle':mode==='Dół'?'bottom':undefined;
    return anchor?{anchor}:undefined;
  },'Wybierz prawidłowe wyrównanie pionowe tekstu.');
  const fontSizeObject=(e:El)=>textObject(e)||e.type==='table';
  const exactFontSize=()=>groupSettings(fontSizeObject,'Dokładny rozmiar czcionki (pt)',els=>[{label:'Rozmiar od 1 do 4000 pt (puste = bez zmian)',value:sameValue(els.flatMap(e=>e.type==='table'?[String(e.fs??18)]:editableParas(e).flatMap(p=>p.runs.map(r=>String(r.size??18)))))??''}],(e,[raw])=>{
    if(!raw.trim())return {};
    const n=decimal(raw);if(!validFontSize(n))return;
    const size=Math.round(n*100)/100;
    if(e.type==='table')return {fs:size};
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,size}))}))};
  },'Podaj rozmiar od 1 do 4000 punktów.');
  const customFont=()=>objectSettings(textObject,'Własna rodzina czcionki',e=>[{label:'Nazwa zainstalowanej czcionki; puste = domyślna',value:sameValue(editableParas(e).flatMap(p=>p.runs.map(r=>r.font??DEF_FONT)))??''}],(e,[raw])=>{
    const font=safeFontFamily(raw);if(raw.trim()&&(!font||font.includes(',')))return;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,font:font===DEF_FONT?undefined:font}))}))};
  },'Podaj pojedynczą nazwę czcionki bez znaków sterujących i przecinka.');
  const preciseOutline=()=>groupSettings(e=>e.type!=='chart','Dokładna grubość obrysu (pt)',els=>[{label:'Grubość od 0 do 1584 pt (0 = brak; puste = bez zmian)',value:sameValue(els.map(e=>String(isLine(e.type)?e.lineW??3:e.type==='table'?e.lineW??1:e.line?e.lineW??1:0)))??''}],(e,[raw])=>{
    if(!raw.trim())return {};
    const lineW=decimal(raw);if(lineW===undefined||lineW<0||lineW>1584)return;
    return {lineW,...(lineW>0&&!e.line?{line:e.type==='table'?'#999999':'#333333'}:{})};
  },'Podaj grubość od 0 do 1584 punktów.');
  const toggleFill=()=>{const e=oneSelected(textObject);if(e)act(()=>{if(e.fill){delete e.fill;delete e.fillOpacity;}else e.fill=ACCENT;});};
  const underlineColor=()=>groupSettings(textObject,'Kolor podkreślenia',els=>[{label:'Kolor #RRGGBB; domyślny = kolor tekstu; puste = bez zmian',value:sameValue(els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>r.underlineColor??'domyślny'))))??''}],(e,[raw])=>{
    const v=raw.trim().toLowerCase();if(!v)return {};
    if(v!=='domyślny'&&!/^#[0-9a-f]{6}$/.test(v))return;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,u:v==='domyślny'?r.u:true,underlineColor:v==='domyślny'?undefined:v}))}))};
  },'Podaj kolor #RRGGBB lub wpisz domyślny.');
  const arrowModes:Record<string,ArrowStyle>={'Trójkątny':'triangle','Wcięty':'stealth','Romb':'diamond','Owal':'oval','Otwarty':'open'};
  const arrowObject=(e:El)=>e.type==='arrow';
  const LINE_KINDS = { 'Prosty': 'straight', 'Łamany': 'bent', 'Zaokrąglony': 'curved' } as const, kindNames = Object.keys(LINE_KINDS) as (keyof typeof LINE_KINDS)[];
  const kindOf = (e: El) => { const c = connectorOf(e); return !c ? 'Prosty' : c.curved ? 'Zaokrąglony' : 'Łamany'; };
  async function connectShapes() {
    finishEdit();
    const owner = slide(), ownerDeck = deck, shapes = owner.els.filter(canAttach);
    if (shapes.length < 2) { toast(root, 'Na slajdzie muszą być co najmniej dwa kształty.'); return; }
    const words = (e: El) => (e.paras ?? []).flatMap((p) => p.runs.map((r) => r.t)).join(' ').trim().slice(0, 30) || safeObjectName(e.name)?.slice(0, 30) || T(e.type === 'table' ? 'Tabela' : e.type === 'chart' ? 'Wykres' : e.type === 'image' ? 'Obraz' : e.type === 'text' ? 'Pole tekstowe' : 'Kształt');
    const labels = shapes.map((e, i) => `${i + 1}. ${words(e)}`), ids = selIds(), picked = ids.map((id) => shapes.findIndex((e) => e.id === id)).filter((i) => i >= 0);
    const first = picked[0] ?? 0, second = picked.length > 1 ? picked[1] : first ? 0 : 1, heads = ['Na końcu', 'Na obu końcach', 'Bez grotów'];
    const values = await dialog(root, 'Połącz kształty', [
      { label: 'Od kształtu', value: labels[first], options: labels }, { label: 'Do kształtu', value: labels[second], options: labels },
      { label: 'Kształt łącznika', value: kindNames[0], options: [...kindNames] }, { label: 'Groty', value: heads[0], options: heads }]);
    if (!values || disposed || !root.isConnected || deck !== ownerDeck || slide() !== owner) return;
    const a = shapes[labels.indexOf(values[0])], b = shapes[labels.indexOf(values[1])], kind = LINE_KINDS[values[2] as keyof typeof LINE_KINDS];
    if (!a || !b || !kind || !owner.els.includes(a) || !owner.els.includes(b)) return;
    if (a === b) { toast(root, 'Wybierz dwa różne kształty.'); return; }
    const line: El = { id: newId(), type: values[3] === heads[2] ? 'line' : 'arrow', x: 0, y: 0, w: 1, h: 1, line: '#333333', lineW: 3, ...(values[3] === heads[1] ? { doubleArrow: true } : {}) };
    if (kind !== 'straight') reshapeLine(line, kind, owner.els);
    joinShapes(line, a, b);
    act(() => { owner.els.push(line); sel = line.id; multi.clear(); });
  }
  const lineKind = () => groupSettings((e) => isLine(e.type), 'Kształt łącznika', (els) => [{ label: 'Kształt łącznika', value: sameValue(els.map(kindOf)) ?? kindNames[0], options: [...kindNames] }], (e, [name]) => {
    const kind = LINE_KINDS[name as keyof typeof LINE_KINDS]; if (!kind) return;
    if (kindOf(e) === name) return {};
    const next = clone(e); reshapeLine(next, kind, slide().els);
    return { conn: next.conn, x: next.x, y: next.y, w: next.w, h: next.h, fh: next.fh, fv: next.fv };
  }, 'Nieprawidłowy kształt łącznika.');
  const tiedLines = () => selEls().filter((e) => e.ends);
  const untieLines = () => act(() => { for (const e of tiedLines()) delete e.ends; });
  async function mergeCells(at?: { r: number; c: number }, by?: 'row' | 'col') {
    const session = selectedTableSession(); if (!session) return; const { target, current } = session; at ??= session.at;
    let range: TableRange | undefined;
    if (at && by) { const [rs, cs] = tableSpans(target).of.get(`${at.r}:${at.c}`) ?? [1, 1]; range = { r1: at.r, c1: at.c, r2: at.r + rs - 1 + (by === 'row' ? 1 : 0), c2: at.c + cs - 1 + (by === 'col' ? 1 : 0) }; }
    else range = await chooseTableRange(session, 'Scal komórki', at);
    if (!range || !current()) return;
    const patch = mergeTableCells(target, range); if (!patch) { toast(root, 'Wybierz co najmniej dwie komórki.'); return; }
    act(() => Object.assign(target, patch));
  }
  async function splitCells(at?: { r: number; c: number }) {
    const session = selectedTableSession(); if (!session) return; const { target, current } = session; at ??= session.at;
    const range = at ? { r1: at.r, c1: at.c, r2: at.r, c2: at.c } : await chooseTableRange(session, 'Rozdziel komórki');
    if (!range || !current()) return;
    const patch = splitTableCells(target, range); if (!patch) { toast(root, 'Tu nie ma scalonych komórek.'); return; }
    act(() => Object.assign(target, patch));
  }
  const arrowHeads=()=>objectSettings(arrowObject,'Groty strzałki',e=>[{label:'Grot końcowy',value:Object.keys(arrowModes).find(k=>arrowModes[k]===(e.arrowStyle??'triangle'))??'Trójkątny',options:Object.keys(arrowModes)},{label:'Grot początkowy',value:e.doubleArrow?Object.keys(arrowModes).find(k=>arrowModes[k]===(e.arrowStartStyle??e.arrowStyle??'triangle'))??'Trójkątny':'Brak',options:['Brak',...Object.keys(arrowModes)]}],(_e,[tail,head])=>{
    const arrowStyle=Object.prototype.hasOwnProperty.call(arrowModes,tail)?arrowModes[tail]:undefined,start=Object.prototype.hasOwnProperty.call(arrowModes,head)?arrowModes[head]:undefined;
    if(!validArrowStyle(arrowStyle)||(head!=='Brak'&&!validArrowStyle(start)))return;
    return {arrowStyle,arrowStartStyle:head==='Brak'?undefined:start,doubleArrow:head==='Brak'?undefined:true};
  },'Wybierz prawidłowe groty strzałki.');
  const baselineShift=()=>groupSettings(textObject,'Przesunięcie linii bazowej tekstu',els=>[{label:'Przesunięcie w % wysokości czcionki (−100 do 100; 0 = reset; puste = bez zmian)',value:sameValue(els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>String(r.baseline??(r.script==='super'?30:r.script==='sub'?-25:0))))))??''}],(e,[raw])=>{
    if(!raw.trim())return {};
    const n=decimal(raw);if(!validScriptBaseline(n))return;
    const script:Run['script']=n>0?'super':n<0?'sub':undefined;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,script,baseline:n||undefined}))}))};
  },'Podaj przesunięcie od −100% do 100%.');
  const animObject=(e:El)=>!!e.anim;
  const timedAnim=(e:El)=>!!e.anim&&!isInstant(e.anim);
  const dirAnim=(e:El)=>!!animDef(e.anim)?.dir;
  const START:Record<string,El['animStart']|'click'>={'Po kliknięciu':'click','Razem z poprzednim':'with','Po poprzednim':'after'};
  const moreShapes = () => sheet(root, 'Kształty', `<div class="shape-pick">${EXTRA_SHAPES.map(([k, l]) => `<button type="button" data-v="${k}" title="${esc(l)}" aria-label="${esc(l)}"><svg viewBox="-6 -6 112 118" width="38" height="38" aria-hidden="true"><path d="${shapePath({ prst: k })}"/></svg></button>`).join('')}</div>`, (k) => addEl('rect', { geom: { prst: k }, ...(/^(cloud|heart|sun|donut|smiley|star|irregular|moon|plus|teardrop|cube|math)/.test(k) && !/Callout$/.test(k) ? { w: 190, h: 190 } : {}) }));
  const animSettings=()=>groupSettings(()=>true,'Ustawienia animacji',els=>{
    const pick=(f:(e:El)=>string)=>sameValue(els.map(f))??'Bez zmian',names=ANIMS.map(a=>`${T(CLASS_LABEL[a.cls])}: ${T(a.label)}`);
    return [
      {label:'Efekt',value:pick(e=>names[ANIMS.findIndex(a=>a.id===e.anim)]??'Brak'),options:['Bez zmian','Brak',...names]},
      {label:'Początek',value:pick(e=>Object.keys(START).find(k=>START[k]===(e.animStart??'click'))!),options:['Bez zmian',...Object.keys(START)]},
      {label:'Opóźnienie (s)',value:sameValue(els.map(e=>String((e.animDelay??0)/1000).replace('.',',')))??''},
    ];
  },(e,[effect,start,delay])=>{
    const names=ANIMS.map(a=>`${T(CLASS_LABEL[a.cls])}: ${T(a.label)}`),k=names.indexOf(effect),next:El={...e};
    if(effect==='Brak'||(k<0&&!e.anim))return {anim:undefined,animStart:undefined,animDelay:undefined,animDuration:undefined,animDirection:undefined};
    if(k>=0&&ANIMS[k].id!==e.anim){delete next.animDuration;setAnim(next,ANIMS[k].id);}
    if(Object.prototype.hasOwnProperty.call(START,start))next.animStart=START[start]==='click'?undefined:START[start] as El['animStart'];
    if(delay.trim()){const s=Number(delay.replace(',','.'));if(!Number.isFinite(s)||s<0||s>60)return;next.animDelay=s?Math.round(s*1000):undefined;}
    return {anim:next.anim,animStart:next.animStart,animDelay:next.animDelay,animDuration:next.animDuration,animDirection:next.animDirection};
  },'Opóźnienie musi być liczbą od 0 do 60 sekund.');
  const animDurationDialog=()=>groupSettings(timedAnim,'Czas trwania animacji',els=>[{label:'Czas od 0,05 do 60 sekund (puste = bez zmian)',value:sameValue(els.map(e=>String((e.animDuration??500)/1000)))??''}],(_e,[raw])=>{
    if(!raw.trim())return {};
    const seconds=decimal(raw),ms=seconds===undefined?undefined:Math.round(seconds*1000);
    if(!validAnimationDuration(ms))return;
    return {animDuration:ms===500?undefined:ms};
  },'Podaj czas od 0,05 do 60 sekund.');
  const animDirectionModes:Record<string,AnimationDirection>={'Od lewej':'left','Od prawej':'right','Od góry':'top','Od dołu':'bottom'};
  const animDirectionDialog=()=>groupSettings(dirAnim,'Kierunek animacji',els=>[{label:'Kierunek',value:sameValue(els.map(e=>Object.keys(animDirectionModes).find(k=>animDirectionModes[k]===(e.animDirection??'left'))??'Od lewej'))??'Bez zmian',options:['Bez zmian',...Object.keys(animDirectionModes)]}],(_e,[mode])=>{
    if(mode==='Bez zmian')return {};
    const d=Object.prototype.hasOwnProperty.call(animDirectionModes,mode)?animDirectionModes[mode]:undefined;
    return validAnimationDirection(d)?{animDirection:d==='left'?undefined:d}:undefined;
  },'Wybierz prawidłowy kierunek animacji.');
  const animOrderDialog=async()=>{
    finishEdit();const target=oneSelected(animObject);if(!target||disposed||!root.isConnected)return;
    const owner=slide(),ownerDeck=deck,mode=masterMode,ordered=animationElements(owner.els),initial=ordered.map(e=>e.id).join('|'),index=ordered.indexOf(target);
    const r=await dialog(root,'Kolejność animacji obiektu',[{label:'Numer efektu w kolejności kliknięć (1–'+ordered.length+')',value:String(index+1)}]);
    if(!r||disposed||!root.isConnected||deck!==ownerDeck||slide()!==owner||masterMode!==mode||oneSelected(animObject)!==target||animationElements(owner.els).map(e=>e.id).join('|')!==initial)return;
    const n=decimal(r[0]);if(n===undefined||!Number.isInteger(n)||n<1||n>ordered.length){toast(root,'Podaj numer istniejącego efektu.');return;}
    if(n===index+1)return;act(()=>{moveAnimationStep(owner.els,target,n-1);});
  };
  const objectName=()=>objectSettings(()=>true,'Nazwa obiektu',e=>[{label:'Nazwa robocza obiektu (puste = usuń)',value:e.name??''}],(_e,[raw])=>{
    if(!raw.trim())return {name:undefined};
    const name=safeObjectName(raw);return name?{name}:undefined;
  },'Nazwa obiektu musi mieć do 1024 znaków i nie może zawierać znaków sterujących.');
  const bulletDepth=()=>groupSettings(bulletObject,'Poziom punktorów obiektu',els=>[{label:'Poziom od 1 do 9 (puste = bez zmian)',value:sameValue(els.flatMap(e=>(e.paras??[]).filter(p=>p.bullet).map(p=>String((p.bulletLevel??0)+1))))??''}],(e,[raw])=>{
    if(!raw.trim())return {};
    const n=decimal(raw);if(n===undefined||!validBulletLevel(n-1))return;
    return {paras:e.paras?.map(p=>p.bullet?{...p,bulletLevel:n>1?n-1:undefined}:p)};
  },'Podaj całkowity poziom od 1 do 9.');
  const bulletSymbol=()=>groupSettings(bulletObject,'Znak punktora obiektu',els=>[{label:'Pojedynczy znak, np. •, ✓, → (puste = bez zmian)',value:sameValue(els.flatMap(e=>(e.paras??[]).filter(p=>p.bullet).map(p=>p.bulletChar??'•')))??''}],(e,[raw])=>{
    if(!raw.trim())return {};
    const char=safeBulletChar(raw.trim());if(!char)return;
    return {paras:e.paras?.map(p=>p.bullet?{...p,bulletChar:char==='•'?undefined:char,numberFormat:undefined,numberStart:undefined}:p)};
  },'Podaj jeden widoczny znak punktora.');
  let mixedInk=false; // różne kolory w zaznaczeniu: puste pole niczego nie zmienia
  const bulletLook=()=>groupSettings(bulletObject,'Kolor i rozmiar punktora',els=>{
    const ps=els.flatMap(e=>(e.paras??[]).filter(p=>p.bullet));
    const ink=sameValue(ps.map(p=>p.markColor??''));mixedInk=ink===undefined;
    return [{label:'Kolor, np. #c00000 (puste = kolor tekstu)',value:ink??''},{label:'Rozmiar w % tekstu (25–400)',value:sameValue(ps.map(p=>String(Math.round((p.markSize??1)*100))))??''}];
  },(e,[ink,raw])=>{
    const hex=ink.trim()?/^#?([0-9a-f]{6})$/i.exec(ink.trim()):null,size=raw.trim()?decimal(raw):undefined;
    if(ink.trim()&&!hex||raw.trim()&&!validMarkSize((size??0)/100))return;
    return {paras:e.paras?.map(p=>p.bullet?{...p,...(hex||!mixedInk?{markColor:hex?'#'+hex[1].toLowerCase():undefined}:{}),...(size!==undefined?{markSize:size===100?undefined:size/100}:{})}:p)};
  },'Podaj kolor w postaci #rrggbb i rozmiar od 25 do 400.');
  const numberModes:Record<string,NumberFormat>={'1. 2. 3.':'arabicPeriod','1) 2) 3)':'arabicParenR','a. b. c.':'alphaLcPeriod','a) b) c)':'alphaLcParenR','A. B. C.':'alphaUcPeriod','A) B) C)':'alphaUcParenR','i. ii. iii.':'romanLcPeriod','i) ii) iii)':'romanLcParenR','I. II. III.':'romanUcPeriod','I) II) III)':'romanUcParenR'};
  const numberedList=()=>groupSettings(textObject,'Numerowanie akapitów obiektu',els=>{
    const ps=els.flatMap(editableParas),mode=sameValue(ps.map(p=>Object.keys(numberModes).find(k=>numberModes[k]===p.numberFormat)??'Brak numerowania'));
    return [{label:'Rodzaj numerowania',value:mode??'Bez zmian',options:['Bez zmian','Brak numerowania',...Object.keys(numberModes)]},{label:'Numer początkowy (1–32767; puste = zachowaj)',value:sameValue(els.map(e=>String(editableParas(e)[0]?.numberStart??1)))??''}];
  },(e,[mode,raw])=>{
    if(mode==='Bez zmian')return {};
    const ps=editableParas(e);
    if(mode==='Brak numerowania')return {paras:ps.map(p=>p.numberFormat?{...p,bullet:undefined,numberFormat:undefined,numberStart:undefined}:p)};
    const format=Object.prototype.hasOwnProperty.call(numberModes,mode)?numberModes[mode]:undefined,start=raw.trim()?decimal(raw):ps[0]?.numberStart??1;
    if(!validNumberFormat(format)||!validNumberStart(start))return;
    return {paras:ps.map((p,i)=>({...p,bullet:true,bulletChar:undefined,numberFormat:format,numberStart:i===0?start:undefined}))};
  },'Wybierz rodzaj numerowania i podaj całkowity numer początkowy od 1 do 32767.');
  const paragraphIndent=()=>groupSettings(textObject,'Wcięcia akapitów obiektu (pt)',els=>{
    const ps=els.flatMap(editableParas);
    return ([['indentLeft','Z lewej'],['indentRight','Z prawej'],['firstLineIndent','Pierwszy wiersz (ujemne = wcięcie wiszące)']] as const).map(([key,label])=>({label:label+'; puste = bez zmian; domyślny = reset',value:sameValue(ps.map(p=>p[key]===undefined?'domyślny':String(p[key])))??''}));
  },(e,raw)=>{
    const entries=['indentLeft','indentRight','firstLineIndent'] as const,patch:Partial<Para>={};
    for(const [i,key] of entries.entries()){
      const text=raw[i].trim();if(!text)continue;
      if(text.toLowerCase()==='domyślny'){patch[key]=undefined;continue;}
      const val=decimal(text);if(!validIndent(val)||(key!=='firstLineIndent'&&val<0))return;patch[key]=val;
    }
    return {paras:editableParas(e).map(p=>({...p,...patch}))};
  },'Podaj nieujemne marginesy akapitu; pierwszy wiersz może być ujemny.');
  const capitalStyle=()=>groupSettings(textObject,'Wielkość liter tekstu obiektu',els=>{
    const values=els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>r.caps==='all'?'WIELKIE LITERY':r.caps==='small'?'Kapitaliki':'Zwykła')));
    return [{label:'Wielkość liter',value:sameValue(values)??'Bez zmian',options:['Bez zmian','Zwykła','WIELKIE LITERY','Kapitaliki']}];
  },(e,[mode])=>{
    if(mode==='Bez zmian')return {};
    if(!['Zwykła','WIELKIE LITERY','Kapitaliki'].includes(mode))return;
    const caps:Run['caps']=mode==='WIELKIE LITERY'?'all':mode==='Kapitaliki'?'small':undefined;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,caps}))}))};
  },'Nieznany sposób zapisu wielkości liter.');
  const textHighlight=()=>groupSettings(textObject,'Wyróżnienie tekstu obiektu',els=>[{label:'Kolor #RRGGBB; brak = usuń; puste = bez zmian',value:sameValue(els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>r.highlight??'brak'))))??''}],(e,[raw])=>{
    const v=raw.trim().toLowerCase();if(!v)return {};
    if(v!=='brak'&&!/^#[0-9a-f]{6}$/.test(v))return;
    const highlight=v==='brak'?undefined:v;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,highlight}))}))};
  },'Podaj kolor w formacie #RRGGBB albo wpisz brak.');
  const underlineVariant=()=>groupSettings(textObject,'Rodzaj podkreślenia tekstu obiektu',els=>{
    const values=els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>!r.u?'Brak':r.underlineStyle==='double'?'Podwójne':r.underlineStyle==='wave'?'Faliste':'Pojedyncze')));
    return [{label:'Podkreślenie',value:sameValue(values)??'Bez zmian',options:['Bez zmian','Brak','Pojedyncze','Podwójne','Faliste']}];
  },(e,[mode])=>{
    if(mode==='Bez zmian')return {};
    if(!['Brak','Pojedyncze','Podwójne','Faliste'].includes(mode))return;
    const underlineStyle:Run['underlineStyle']=mode==='Podwójne'?'double':mode==='Faliste'?'wave':undefined;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,u:mode==='Brak'?undefined:true,underlineStyle}))}))};
  },'Nieznany rodzaj podkreślenia.');
  const strikeVariant=()=>groupSettings(textObject,'Rodzaj przekreślenia tekstu obiektu',els=>{
    const values=els.flatMap(e=>editableParas(e).flatMap(p=>p.runs.map(r=>!r.strike?'Brak':r.strikeStyle==='double'?'Podwójne':'Pojedyncze')));
    return [{label:'Przekreślenie',value:sameValue(values)??'Bez zmian',options:['Bez zmian','Brak','Pojedyncze','Podwójne']}];
  },(e,[mode])=>{
    if(mode==='Bez zmian')return {};
    if(!['Brak','Pojedyncze','Podwójne'].includes(mode))return;
    const strikeStyle:Run['strikeStyle']=mode==='Podwójne'?'double':undefined;
    return {paras:editableParas(e).map(p=>({...p,runs:p.runs.map(r=>({...r,strike:mode==='Brak'?undefined:true,strikeStyle}))}))};
  },'Nieznany rodzaj przekreślenia.');
  const objectPosition=()=>objectSettings(()=>true,'Pozycja obiektu (pt)',e=>[{label:'X od lewej krawędzi',value:String(e.x)},{label:'Y od górnej krawędzi',value:String(e.y)}],(e,values)=>{
    const [x,y]=values.map(decimal);
    if(!validIndent(x)||!validIndent(y)||!validIndent(x+e.w)||!validIndent(y+e.h))return;
    return {x,y};
  },'Podaj skończone współrzędne w zakresie slajdu i obszaru roboczego.');
  const objectSize=()=>objectSettings(()=>true,'Rozmiar obiektu (pt)',e=>[{label:'Szerokość',value:String(e.w)},{label:'Wysokość',value:String(e.h)},{label:'Proporcje',value:e.type==='image'?'Zachowaj wg szerokości':'Niezależne wymiary',options:['Zachowaj wg szerokości','Niezależne wymiary']}],(e,[wRaw,hRaw,mode])=>{
    const w=decimal(wRaw);let h=decimal(hRaw);
    if(w===undefined||!validIndent(w)||w<0)return;
    if(mode==='Zachowaj wg szerokości'){if(e.w<=0)return;h=w*e.h/e.w;}else if(mode!=='Niezależne wymiary')return;
    if(h===undefined||!validIndent(h)||h<0||(!isLine(e.type)&&(w===0||h===0))||(w===0&&h===0)||!validIndent(e.x+w)||!validIndent(e.y+h))return;
    return {w,h};
  },'Podaj prawidłowe dodatnie wymiary (dopuszczalne zero jednego wymiaru linii).');
  // ---- menu kontekstowe obszaru slajdu
  frame.addEventListener('contextmenu', (ev) => {
    const target = ev.target as HTMLElement;
    if (editing && target.closest('.editing')) return; // zwykłe menu przeglądarki przy edycji tekstu
    ev.preventDefault();
    const hit = target.closest<HTMLElement>('.sel-el:not(.mst)');
    if (hit && !selIds().includes(hit.dataset.id!)) {
      sel = hit.dataset.id!;
      const group = selEl()?.grp;
      multi = new Set(group ? slide().els.filter(el => el.grp === group).map(el => el.id) : []);
      drawHandles(); syncTools();
    }
    const e = hit ? selEl() : null;
    const move = (d: -1 | 1) => act(() => { moveSlideLayer(slide(), selIds(), d); });
    if (!e) {
      return scopedSlideMenu(ev.clientX, ev.clientY, [
        ['Wklej', paste], '-',
        ['Pole tekstowe', () => $('add-text').click()], ['Obraz…', () => $('add-img').click()], ['Film lub dźwięk…', () => $('add-av').click()], ['Tabela…', () => $('add-table').click()], ['Wykres…', () => $('add-chart').click()], '-',
        ['Prostokąt', () => $('add-rect').click()], ['Elipsa', () => $('add-ellipse').click()], ['Strzałka', () => $('add-arrow').click()], '-',
        ['Tło slajdu…', () => $('bg').click()], ['Duplikuj slajd', () => $('sl-dup').click()], ['Usuń slajd', () => $('sl-del').click()],
      ]);
    }
    const items: CtxEntry[] = [
      ['Wytnij', () => copyFromMenu(true)], ['Kopiuj', () => copyFromMenu(false)], ['Wklej', paste], ['Duplikuj', () => $('el-dup').click()], '-',
    ];
    if (e.type === 'text' || e.type === 'rect' || e.type === 'roundRect' || e.type === 'ellipse' || isPolygon(e.type)) items.push(['Pogrubienie', () => $('bold').click()], ['Pochylenie', () => $('italic').click()], ['Podkreślenie', () => $('underline').click()], ['Przekreślenie',()=> $('strike').click()], ['Indeks górny',()=> $('super').click()], ['Indeks dolny',()=> $('sub').click()], '-');
    items.push(
      ['Na wierzch', () => $('front').click()], ['Na spód', () => $('back').click()], ['O jeden do przodu', () => move(1)], ['O jeden do tyłu', () => move(-1)], '-',
      ['Wyrównaj do lewej', () => $('al-l').click()], ['Wyśrodkuj w poziomie', () => $('al-c').click()], ['Wyrównaj do prawej', () => $('al-r').click()],
      ['Wyrównaj do góry', () => $('al-t').click()], ['Wyśrodkuj w pionie', () => $('al-m').click()], ['Wyrównaj do dołu', () => $('al-b').click()], '-',
    );
    if (multi.size > 1) items.push(['Grupuj', () => $('grp').click()]);
    if (e.grp) items.push(['Rozgrupuj', () => $('ungrp').click()]);
    if(e.type==='arrow')items.push([e.doubleArrow?'Jeden grot strzałki':'Groty na obu końcach',()=>act(()=>{e.doubleArrow=e.doubleArrow?undefined:true;})]);
    if(selEls().length>1||canFlip(e.type))items.push(['Odwróć w pionie', () => $('flip').click()],['Odwróć w poziomie',()=> $('flip-h').click()],'-');
    items.push(
      ['Animacja: brak', () => act(() => { for (const x of selEls()) setAnim(x, undefined); })], ['Animacja: pojawienie się', () => act(() => { for (const x of selEls()) setAnim(x, 'appear'); })],
      ['Animacja: zanik', () => act(() => { for (const x of selEls()) setAnim(x, 'fade'); })], ['Animacja: wycieranie', () => act(() => { for (const x of selEls()) setAnim(x, 'wipe'); })], '-',
    );
    if(selEls().length===1)items.push(['Tekst alternatywny…',altText]);
    if(allSelected(imageObject).length)items.push(['Kadruj obraz…',cropImage]);
    if(oneSelected(imageObject)){
      if(e.crop)items.push(['Przywróć pełny obraz',()=>act(()=>{delete e.crop;})]);
    }
    if(allSelected(textObject).length)items.push(['Marginesy pola…',textMargins],['Język tekstu obiektu…',textLanguage],['Odstępy między znakami…',characterTracking]);
    if(oneSelected(textObject))items.push([e.noWrap?'Włącz zawijanie tekstu':'Wyłącz zawijanie tekstu',toggleWrapping],['Odstępy akapitów…',paragraphSpacing]);
    if(allSelected(imageObject).length)items.push(['Krycie obrazu…',opacityImage]);
    if(allSelected(outlineObject).length)items.push(['Rodzaj obrysu…',outlinePattern],['Krycie obrysu…',outlineOpacity]);
    if(allSelected(fillObject).length)items.push(['Krycie wypełnienia…',fillOpacity]);
    if(allSelected(lineObject).length)items.push(['Zakończenia linii…',lineCap]);
    if(allSelected(polygonOutline).length)items.push(['Połączenia narożników…',lineJoin]);
    if(selEls().length===1)items.push(['Nazwa obiektu…',objectName]);
    if(allSelected(e=>canRotate(e.type)).length)items.push(['Obrót obiektu…',rotateObject]);
    if(allSelected(textObject).length)items.push(['Wyrównanie pionowe tekstu…',textAnchor],['Kolor podkreślenia…',underlineColor],['Przesunięcie linii bazowej…',baselineShift]);
    if(oneSelected(textObject))items.push([e.verticalText?'Tekst poziomy':'Tekst pionowy',verticalText],['Własna czcionka…',customFont],[e.fill?'Usuń wypełnienie':'Dodaj wypełnienie',toggleFill]);
    if(allSelected(fontSizeObject).length)items.push(['Dokładny rozmiar czcionki…',exactFontSize]);
    if(allSelected(e=>e.type!=='chart').length)items.push(['Dokładna grubość obrysu…',preciseOutline]);
    if(oneSelected(arrowObject))items.push(['Groty strzałki…',arrowHeads]);
    if(allSelected(x=>isLine(x.type)).length)items.push(['Kształt łącznika…',lineKind]);
    if(tiedLines().length)items.push(['Odczep od kształtów',untieLines]);
    if(selEls().filter(canAttach).length===2)items.push(['Połącz kształty…',()=>void connectShapes()]);
    if(oneSelected(e=>!!e.av))items.push(['Ustawienia odtwarzania…',avSettings]);
    if(allSelected(animObject).length)items.push(['Ustawienia animacji…',animSettings]);
    if(oneSelected(animObject))items.push(['Kolejność animacji…',animOrderDialog]);
    if(allSelected(timedAnim).length)items.push(['Czas trwania animacji…',animDurationDialog]);
    if(allSelected(dirAnim).length)items.push(['Kierunek animacji…',animDirectionDialog]);
    if(selEls().length===1)items.push(['Odnośnik obiektu…',linkObject]);
    if(allSelected(bulletObject).length)items.push(['Poziom punktorów…',bulletDepth],['Znak punktora…',bulletSymbol],['Kolor i rozmiar punktora…',bulletLook]);
    if(allSelected(textObject).length)items.push(['Numerowanie akapitów…',numberedList],['Wcięcia akapitów…',paragraphIndent],['Wielkość liter…',capitalStyle],['Wyróżnienie tekstu…',textHighlight],['Rodzaj podkreślenia…',underlineVariant],['Rodzaj przekreślenia…',strikeVariant]);
    if(selEls().length===1)items.push(['Pozycja obiektu…',objectPosition],['Rozmiar obiektu…',objectSize]);
    const tableCell=e.type==='table'&&selEls().length===1?target.closest<HTMLElement>('td[data-r][data-c]'):null;
    const at=tableCell&&hit?.contains(tableCell)?{r:Number(tableCell.dataset.r),c:Number(tableCell.dataset.c)}:undefined;
    if(e.type==='table'&&selEls().length===1){
      const spans=tableSpans(e),[rs,cs]=at&&spans.of.get(`${at.r}:${at.c}`)||[1,1],rows=e.cells?.length??0,cols=(e.cells??[]).reduce((n,r)=>Math.max(n,r.length),0);
      if(at&&at.c+cs<cols)items.push(['Scal z komórką po prawej',()=>void mergeCells(at,'col')]);
      if(at&&at.r+rs<rows)items.push(['Scal z komórką poniżej',()=>void mergeCells(at,'row')]);
      items.push(['Scal komórki…',()=>void mergeCells(at)]);
      if(at?rs*cs>1:spans.of.size)items.push(['Rozdziel komórki',()=>void splitCells(at)]);
      items.push(['Formatuj komórkę…',()=>void cellFormatDialog(at)],['Formatuj zakres komórek…',()=>void cellFormatDialog(at,true)],['Krawędzie i marginesy komórek…',()=>void cellGeometryDialog(at)],
        ['Kopiuj format komórki na zakres…',()=>void tableRangeAction('copy-style',at)],['Wyczyść formatowanie zakresu…',()=>void tableRangeAction('clear-style',at)],
        ['Wklej dane CSV/TSV…',()=>void pasteTableDataDialog(false,at)],['Wklej dane z transpozycją…',()=>void pasteTableDataDialog(true,at)],
        ['Kopiuj komórki z formatem…',()=>void transferTableRangeDialog(false,at)],['Przenieś komórki…',()=>void transferTableRangeDialog(true,at)],
        ['Wyczyść zawartość zakresu…',()=>void tableRangeAction('clear-content',at)],['Wypełnij zakres tekstem…',()=>void tableRangeAction('fill',at)],['Kopiuj zakres jako TSV…',()=>void tableRangeAction('tsv',at)],['Sortuj wiersze tabeli…',()=>sortTable(at)],['Sortuj wybrane wiersze…',()=>sortRangeTable(at)],['Transponuj tabelę…',transposeTable],
        ['Wstaw wiele wierszy/kolumn…',()=>bulkTrackDialog(true,at)],['Usuń wiele wierszy/kolumn…',()=>bulkTrackDialog(false,at)],
        ['Kopiuj zakres jako CSV…',()=>void tableRangeAction('csv',at)],['Wypełnij serią liczbową…',()=>void extraTableRange('series',at)],
        ['Powiel pierwszy wiersz/kolumnę…',()=>void extraTableRange('edge',at)],['Zamień miejscami dwa wiersze/kolumny…',()=>extraTrackDialog(false,at)],
        ['Odwróć kolejność zakresu…',()=>extraTrackDialog(true,at)],['Ustaw układ obramowania…',()=>void extraTableRange('borders',at)],
        ['Usuń zbędne spacje…',()=>void extraTableRange('trim',at)],['Usuń powtórzone wiersze…',()=>removeDuplicates(at)],['Transponuj wybrane komórki…',()=>void extraTableRange('transpose',at)],['Rozdziel tekst na kolumny…',()=>void extraTableRange('split',at)]);
      if(slide().els.some(other=>other!==e&&other.type==='table'))items.push(['Kopiuj lub przenieś do innej tabeli…',()=>void crossTableDialog(at)]);}

    if(e.type==='table'&&selEls().length===1)items.push(['Przenieś wiersz tabeli…',()=>reorderTable('row',at)],['Przenieś kolumnę tabeli…',()=>reorderTable('col',at)],['Wysokość wiersza tabeli…',()=>trackChange('row',false,at)],['Szerokość kolumny tabeli…',()=>trackChange('col',false,at)],['Powiel wiersz tabeli…',()=>trackChange('row',true,at)],['Powiel kolumnę tabeli…',()=>trackChange('col',true,at)]);
    const atCell=(op:'addRow'|'delRow'|'addCol'|'delCol',before=false)=>at
      ?()=>act(()=>{if(!editTableAtCell(e,at.r,at.c,op,before))toast(root,'Nie można zmienić tej pozycji tabeli.');})
      :()=>$(op==='addRow'?'tb-rowp':op==='delRow'?'tb-rowm':op==='addCol'?'tb-colp':'tb-colm').click();
    if(e.type==='table'&&at){if(!e.hdr||at.r>0)items.push(['Wstaw wiersz powyżej',atCell('addRow',true)]);items.push(['Wstaw kolumnę z lewej',atCell('addCol',true)]);}
    if (e.type === 'table') items.push(['Dodaj wiersz', atCell('addRow')], ['Usuń wiersz', atCell('delRow')], ['Dodaj kolumnę', atCell('addCol')], ['Usuń kolumnę', atCell('delCol')], ['Rozłóż równomiernie kolumny', () => $('tb-even-cols').click()], ['Rozłóż równomiernie wiersze', () => $('tb-even-rows').click()], [e.hdr ? 'Wyłącz nagłówek tabeli' : 'Włącz nagłówek tabeli', () => $('tb-header').click()], '-');
    items.push(['Usuń', delEl]);
    scopedSlideMenu(ev.clientX, ev.clientY, items,true);
  });
  mountMenuBar(root.querySelector('.toolbar')!, [
    ['Plik', [
      item('Nowa', press('new')), item('Otwórz…', press('open'), 'Ctrl+O'), '-',
      item('Zapisz jako PowerPoint (.pptx)', () => void save('pptx')), item('Zapisz jako OpenDocument (.odp)', () => void save('odp')), '-',
      item('Drukuj…', () => void save('pdf')), item('Udostępnij…', press('share')),
    ]],
    ['Edycja', [
      item('Cofnij', press('undo'), 'Ctrl+Z'), item('Ponów', press('redo'), 'Ctrl+Y'), '-',
      item('Znajdź w prezentacji…',()=>void searchSlides(),'Ctrl+F'),item('Znajdź i zamień…',()=>void searchSlides(true),'Ctrl+H'),'-',
      item('Duplikuj obiekt', press('el-dup'), 'Ctrl+D', picked), item('Usuń obiekt', press('el-del'), 'Del', picked),
    ]],
    ['Widok', [allToolsItem(root)]],
    ['Wstaw', [
      item('Pole tekstowe', press('add-text')), item('Obraz…', press('add-img')), item('Film lub dźwięk…', press('add-av')), item('Tabela…', press('add-table')), item('Wykres…', press('add-chart')), '-',
      item('Prostokąt', press('add-rect')), item('Zaokrąglony prostokąt', press('add-round')), item('Elipsa', press('add-ellipse')), item('Trójkąt', press('add-tri')), item('Trójkąt prostokątny',()=>addEl('rightTriangle')),item('Sześciokąt',()=>addEl('hexagon')),item('Pięciokąt',()=>addEl('pentagon')),item('Trapez',()=>addEl('trapezoid')),item('Gwiazda pięcioramienna',()=>addEl('star5')),item('Ośmiokąt',()=>addEl('octagon')),item('Szewron',()=>addEl('chevron')),item('Równoległobok',()=>addEl('parallelogram')), item('Romb', press('add-dia')),
      item('Więcej kształtów…', moreShapes),
      item('Strzałka blokowa', press('add-rarr')), item('Strzałka blokowa w dół',press('add-darr')),item('Strzałka blokowa w górę',press('add-uarr')), item('Linia', press('add-line')), item('Strzałka', press('add-arrow')), item('Połącz kształty…', () => void connectShapes()), '-',
      item('Numer slajdu', () => void insertNum()),
    ]],
    ['Slajd', [
      item('Nowy: tytuł i punkty', choose('layout', 'content')), item('Nowy: tytułowy', choose('layout', 'title')), item('Nowy: dwie kolumny', choose('layout', 'two')),
      item('Nowy: obraz i opis', choose('layout', 'picture')), item('Nowy: nagłówek sekcji', choose('layout', 'section')), item('Nowy: pusty', choose('layout', 'blank')), item('Zmień układ slajdu…', () => void changeLayout(), '', { disabled: () => !deck.tpl || masterMode }), '-',
      item('Duplikuj slajd', press('sl-dup')), item('Usuń slajd', press('sl-del')), item('Przesuń w górę', press('sl-up')), item('Przesuń w dół', press('sl-down')), '-',
      item('Rozmiar slajdów: 16:9',()=>changeCanvas(960,540)), item('Rozmiar slajdów: 4:3',()=>changeCanvas(720,540)), item('Rozmiar slajdów: pionowy',()=>changeCanvas(540,960)), item('Własny rozmiar slajdów…',customCanvas), '-',
      item('Slajd wzorcowy', press('master'), '', { checked: () => masterMode }),
      item('Ukryj wzorzec na tym slajdzie', () => act(() => { const s = slide(); if (s.hideMaster) delete s.hideMaster; else s.hideMaster = true; }), '', { checked: () => !!slide().hideMaster, disabled: () => masterMode }), '-',
      item('Pomiń slajd w pokazie',()=>act(()=>{slide().hidden=slide().hidden?undefined:true;}),'',{checked:()=>!!slide().hidden,disabled:()=>masterMode}), '-',
      item('Nowa sekcja od tego slajdu…', newSection, '', inMaster),
      item('Zmień nazwę sekcji…', () => { const s = curSection(); if (s) void renameSectionDialog(s.id); }, '', { disabled: () => !curSection() }),
      item('Usuń sekcję', () => { const s = curSection(); if (s) act(() => removeSection(deck, s.id)); }, '', { disabled: () => !curSection() }),
    ]],
    ['Format', [
      item('Pogrubienie', press('bold'), 'Ctrl+B', picked), item('Pochylenie', press('italic'), 'Ctrl+I', picked), item('Podkreślenie', press('underline'), 'Ctrl+U', picked), item('Przekreślenie',press('strike'),'',picked),item('Indeks górny',press('super'),'',picked),item('Indeks dolny',press('sub'),'',picked),item('Hiperłącze',press('link'),'',picked), item('Wyjustuj',press('al-justify'),'',picked), item('Kierunek tekstu od lewej do prawej',press('dir-ltr'),'',picked),item('Kierunek tekstu od prawej do lewej',press('dir-rtl'),'',picked), item('Punktory', press('bullet'), '', picked), '-',
      item('Marginesy pola…',textMargins,'',{disabled:()=>!allSelected(textObject).length}),item('Zawijanie tekstu',toggleWrapping,'',{...textOptions,checked:()=>{const e=oneSelected(textObject);return !!e&&!e.noWrap;}}),
      item('Język tekstu obiektu…',textLanguage,'',{disabled:()=>!allSelected(textObject).length}),item('Odstępy akapitów…',paragraphSpacing,'',textOptions),item('Odstępy między znakami…',characterTracking,'',{disabled:()=>!allSelected(textObject).length}),'-',
      item('Kadruj obraz…',cropImage,'',{disabled:()=>!allSelected(imageObject).length}),item('Krycie obrazu…',opacityImage,'',{disabled:()=>!allSelected(imageObject).length}),item('Rodzaj obrysu…',outlinePattern,'',outlineOptions),item('Krycie obrysu…',outlineOpacity,'',outlineOptions),item('Krycie wypełnienia…',fillOpacity,'',{disabled:()=>!allSelected(fillObject).length}),item('Zakończenia linii…',lineCap,'',{disabled:()=>!allSelected(lineObject).length}),item('Połączenia narożników…',lineJoin,'',{disabled:()=>!allSelected(polygonOutline).length}),item('Nazwa obiektu…',objectName,'',objectOptions),item('Tekst alternatywny…',altText,'',objectOptions),item('Wyrównanie pionowe tekstu…',textAnchor,'',{disabled:()=>!allSelected(textObject).length}),item('Tekst pionowy',verticalText,'',{...textOptions,checked:()=>!!oneSelected(textObject)?.verticalText}),item('Dokładny rozmiar czcionki…',exactFontSize,'',{disabled:()=>!allSelected(fontSizeObject).length}),item('Własna czcionka…',customFont,'',textOptions),item('Dokładna grubość obrysu…',preciseOutline,'',{disabled:()=>!allSelected(e=>e.type!=='chart').length}),item('Wypełnienie obiektu',toggleFill,'',{...textOptions,checked:()=>!!oneSelected(textObject)?.fill}),item('Kolor podkreślenia…',underlineColor,'',{disabled:()=>!allSelected(textObject).length}),item('Groty strzałki…',arrowHeads,'',{disabled:()=>!oneSelected(arrowObject)}),item('Kształt łącznika…',lineKind,'',{disabled:()=>!allSelected(e=>isLine(e.type)).length}),item('Odczep od kształtów',untieLines,'',{disabled:()=>!tiedLines().length}),item('Przesunięcie linii bazowej…',baselineShift,'',{disabled:()=>!allSelected(textObject).length}),item('Odnośnik obiektu…',linkObject,'',{disabled:()=>selEls().length!==1}),'-',
      item('Poziom punktorów…',bulletDepth,'',bulletOptions),item('Znak punktora…',bulletSymbol,'',bulletOptions),item('Kolor i rozmiar punktora…',bulletLook,'',bulletOptions),item('Numerowanie akapitów…',numberedList,'',{disabled:()=>!allSelected(textObject).length}),item('Wcięcia akapitów…',paragraphIndent,'',{disabled:()=>!allSelected(textObject).length}),
      item('Wielkość liter…',capitalStyle,'',{disabled:()=>!allSelected(textObject).length}),item('Wyróżnienie tekstu…',textHighlight,'',{disabled:()=>!allSelected(textObject).length}),item('Rodzaj podkreślenia…',underlineVariant,'',{disabled:()=>!allSelected(textObject).length}),item('Rodzaj przekreślenia…',strikeVariant,'',{disabled:()=>!allSelected(textObject).length}),'-',
      item('Na wierzch', press('front'), '', picked), item('Na spód', press('back'), '', picked), item('Odwróć w pionie', press('flip'), '', {disabled:()=>{const e=selEl();return selEls().length<2&&(!e||!canFlip(e.type));}}),item('Odwróć w poziomie',press('flip-h'),'',{disabled:()=>{const e=selEl();return selEls().length<2&&(!e||!canFlip(e.type));}}), '-',
      ...THEMES.map((t) => item(`Motyw: ${t.name}`, choose('theme', t.id))),
    ]],
    ['Tabela', [
      item('Tabela…', press('add-table')), '-',
      item('Scal komórki…',()=>void mergeCells(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Rozdziel komórki',()=>void splitCells(),'',{disabled:()=>{const e=oneSelected(e=>e.type==='table');return !e||!tableSpans(e).of.size;}}),
      item('Formatuj komórkę…',()=>void cellFormatDialog(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Formatuj zakres komórek…',()=>void cellFormatDialog(undefined,true),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Krawędzie i marginesy komórek…',()=>void cellGeometryDialog(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Kopiuj format komórki na zakres…',()=>void tableRangeAction('copy-style'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Wyczyść formatowanie zakresu…',()=>void tableRangeAction('clear-style'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Wklej dane CSV/TSV…',()=>void pasteTableDataDialog(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Wklej dane z transpozycją…',()=>void pasteTableDataDialog(true),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Kopiuj komórki z formatem…',()=>void transferTableRangeDialog(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Przenieś komórki…',()=>void transferTableRangeDialog(true),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Kopiuj lub przenieś do innej tabeli…',()=>void crossTableDialog(),'',{disabled:()=>!oneSelected(e=>e.type==='table')||!slide().els.some(e=>e.type==='table'&&e!==selEl())}),
      item('Wstaw wiele wierszy/kolumn…',()=>bulkTrackDialog(true),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Usuń wiele wierszy/kolumn…',()=>bulkTrackDialog(false),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Sortuj wybrane wiersze…',()=>sortRangeTable(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Wyczyść zawartość zakresu…',()=>void tableRangeAction('clear-content'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Wypełnij zakres tekstem…',()=>void tableRangeAction('fill'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Kopiuj zakres jako TSV…',()=>void tableRangeAction('tsv'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Kopiuj zakres jako CSV…',()=>void tableRangeAction('csv'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Wypełnij serią liczbową…',()=>void extraTableRange('series'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Powiel pierwszy wiersz/kolumnę…',()=>void extraTableRange('edge'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Zamień miejscami dwa wiersze/kolumny…',()=>extraTrackDialog(false),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Odwróć kolejność zakresu…',()=>extraTrackDialog(true),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Ustaw układ obramowania…',()=>void extraTableRange('borders'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Usuń zbędne spacje…',()=>void extraTableRange('trim'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Usuń powtórzone wiersze…',()=>removeDuplicates(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Transponuj wybrane komórki…',()=>void extraTableRange('transpose'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Rozdziel tekst na kolumny…',()=>void extraTableRange('split'),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Sortuj wiersze tabeli…',()=>sortTable(),'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Transponuj tabelę…',transposeTable,'',{disabled:()=>!oneSelected(e=>e.type==='table')}),
      item('Rozłóż równomiernie kolumny tabeli', press('tb-even-cols'), '', { disabled: () => selEl()?.type !== 'table' }),
      item('Rozłóż równomiernie wiersze tabeli', press('tb-even-rows'), '', { disabled: () => selEl()?.type !== 'table' }),
      item('Wiersz nagłówka tabeli', press('tb-header'), '', { disabled: () => selEl()?.type !== 'table', checked: () => !!selEl()?.hdr }),
    ]],
    ['Ułóż', [
      item('Obrót obiektu…',rotateObject,'',{disabled:()=>!allSelected(e=>canRotate(e.type)).length}),item('Pozycja obiektu…',objectPosition,'',objectOptions),item('Rozmiar obiektu…',objectSize,'',objectOptions),'-',
      item('Wyrównaj do lewej', press('al-l'), '', picked), item('Wyśrodkuj w poziomie', press('al-c'), '', picked), item('Wyrównaj do prawej', press('al-r'), '', picked),
      item('Wyrównaj do góry', press('al-t'), '', picked), item('Wyśrodkuj w pionie', press('al-m'), '', picked), item('Wyrównaj do dołu', press('al-b'), '', picked), '-',
      item('Rozmieść poziomo', press('dist-h'), '', picked), item('Rozmieść pionowo', press('dist-v'), '', picked), item('Grupuj', press('grp'), '', picked), item('Rozgrupuj', press('ungrp'), '', picked),
    ]],
    ['Animacja', [
      item('Animacja: brak', choose('anim', ''), '', picked), item('Animacja: pojawienie', choose('anim', 'appear'), '', picked), item('Animacja: zanikanie', choose('anim', 'fade'), '', picked), item('Animacja: wycieranie', choose('anim', 'wipe'), '', picked), item('Animacja: wlot', choose('anim', 'fly'), '', picked), item('Animacja: powiększenie', choose('anim', 'zoom'), '', picked), item('Animacja: puls', choose('anim', 'pulse'), '', picked), item('Animacja: wyjście (zanikanie)', choose('anim', 'xFade'), '', picked), '-',
      item('Ustawienia animacji…',animSettings,'',{disabled:()=>!allSelected(animObject).length}),
      item('Kolejność animacji…',animOrderDialog,'',{disabled:()=>!oneSelected(animObject)}),item('Czas trwania animacji…',animDurationDialog,'',{disabled:()=>!allSelected(timedAnim).length}),item('Kierunek animacji…',animDirectionDialog,'',{disabled:()=>!allSelected(dirAnim).length}),
      item('Przejście: odsłanianie',choose('trans','wipe'),'',inMaster),item('Przejście: rozsunięcie',choose('trans','split'),'',inMaster),
      item('Szybkość przejścia…',transitionSpeedDialog,'',{disabled:()=>masterMode||!slide().transition}),item('Kierunek przejścia…',transitionDirectionDialog,'',{disabled:()=>masterMode||!directional(slide())}),item('Kierunek powiększenia…',zoomDirectionDialog,'',{disabled:()=>masterMode||slide().transition!=='zoom'}),item('Oś rozsunięcia…',splitOrientationDialog,'',{disabled:()=>masterMode||slide().transition!=='split'}),item('Kierunek rozsunięcia…',splitDirectionDialog,'',{disabled:()=>masterMode||slide().transition!=='split'}),item('Orientacja wzoru…',patternOrientationDialog,'',{disabled:()=>masterMode||!isPatternTransition(slide().transition)}),item('Liczba sektorów…',wheelSpokesDialog,'',{disabled:()=>masterMode||slide().transition!=='wheel'}),item('Kierunek nasuwania…',coverDirectionDialog,'',{disabled:()=>masterMode||slide().transition!=='cover'}),item('Automatyczne przejście…',advanceDialog,'',inMaster),
      item('Przejście tego slajdu do wszystkich', press('trans-all')),
    ]],
    ['Pokaz', [
      item('Rozpocznij od bieżącego slajdu', press('play'), 'Shift+F5'), item('Rozpocznij od początku', () => play(0), 'F5'), item('Widok prowadzącego', press('presenter')),item('Widok prowadzącego w oknie',()=>play(cur,true,false)),item('Pokaz w oknie',()=>play(cur,false,false)),
    ]],
    ['Pomoc', [
      item('Skróty klawiszowe', () => sheet(root, 'Skróty klawiszowe', shortcutsTable([['F5', 'Pokaz od początku'], ['Shift+F5', 'Pokaz od bieżącego slajdu'], ['Ctrl+M', 'Nowy slajd'], ['B / W', 'Czarny lub biały ekran'], ['Numer + Enter', 'Przejdź do slajdu'], ['Ctrl+D', 'Duplikuj obiekt'], ['Ctrl+F', 'Znajdź w prezentacji'], ['Ctrl+H', 'Znajdź i zamień'], ['Del', 'Usuń obiekt'], ['Enter', 'Edytuj tekst'], ['Strzałki', 'Przesuń obiekt (z Shift szybciej)']]))),
      item('Asystent AI…', press('ai')), item('Sprawdź nową wersję', openSite),
    ]],
  ], { // podstawy widoczne od razu, reszta pod „Więcej opcji”
    Wstaw: ['Pole tekstowe', 'Obraz…', 'Film lub dźwięk…', 'Tabela…', 'Wykres…', 'Prostokąt', 'Elipsa', 'Więcej kształtów…', 'Linia', 'Strzałka', 'Połącz kształty…', 'Numer slajdu'],
    Slajd: ['Nowy: tytuł i punkty', 'Nowy: tytułowy', 'Nowy: dwie kolumny', 'Nowy: obraz i opis', 'Nowy: pusty', 'Zmień układ slajdu…', 'Duplikuj slajd', 'Usuń slajd', 'Przesuń w górę', 'Przesuń w dół', 'Rozmiar slajdów: 16:9', 'Rozmiar slajdów: 4:3', 'Slajd wzorcowy', 'Pomiń slajd w pokazie'],
    Format: ['Pogrubienie', 'Pochylenie', 'Podkreślenie', 'Hiperłącze', 'Punktory', 'Kadruj obraz…', 'Na wierzch', 'Na spód', 'Motyw: Jasny', 'Motyw: Ciemny', 'Motyw: Granat', 'Motyw: Zieleń', 'Motyw: Ciepły', 'Motyw: Mono'],
    Tabela: ['Tabela…', 'Scal komórki…', 'Rozdziel komórki', 'Formatuj komórkę…', 'Formatuj zakres komórek…', 'Krawędzie i marginesy komórek…', 'Wstaw wiele wierszy/kolumn…', 'Usuń wiele wierszy/kolumn…', 'Sortuj wiersze tabeli…', 'Rozłóż równomiernie kolumny tabeli', 'Rozłóż równomiernie wiersze tabeli', 'Wiersz nagłówka tabeli'],
    Animacja: ['Animacja: brak', 'Animacja: pojawienie', 'Animacja: zanikanie', 'Animacja: wlot', 'Animacja: powiększenie', 'Ustawienia animacji…', 'Kolejność animacji…', 'Czas trwania animacji…', 'Automatyczne przejście…', 'Przejście tego slajdu do wszystkich'],
  });

  compactToolbar(root, ['undo', 'redo', 'layout', 'theme', 'bg', 'trans', 'add-text', 'add-img', 'add-rect', 'add-ellipse', 'add-arrow', 'font', 'size', 'bold', 'italic', 'underline', 'color', 'fill', 'line', 'line-width', 'al-left', 'al-center', 'al-right', 'bullet'], ['new', 'open', 'presenter']);

  const fileInput = $<HTMLInputElement>('fileinput');
  $('open').addEventListener('click', () => fileInput.click());
  fileInput.addEventListener('change', () => { const f = fileInput.files?.[0]; if (f) loadFile(f); fileInput.value = ''; });
  $('new').addEventListener('click', async () => {
    finishEdit();
    const owner=deck, before=state();
    const r = await dialog(root, 'Nowa prezentacja? Niezapisane zmiany przepadną.', []);
    if (!r || disposed || !root.isConnected) return;
    finishEdit();
    if (deck !== owner || state() !== before) { toast(root,'Prezentacja została zmieniona — utworzenie nowej anulowane.'); return; }
    fileOpens.invalidate();
    editing = null; notesBefore = undefined; multi.clear(); draggedSlide = null;
    deck = newDeck(); wizardStarter = JSON.stringify(deck); cur = 0; sel = null; masterMode = false; collapsed.clear(); undo.length = 0; redo.length = 0; title.value = T('Prezentacja bez nazwy'); lastFmt = 'pptx'; saves.reset(); render(); baseline = state(); draftSave();
  });
  title.addEventListener('input', () => { drafts.schedule(); });

  // ---------- start ----------
  baseline = state();
  if (initial) await loadFile(initial);
  else {
    try {
      const raw = localStorage.getItem(DRAFT_KEY);
      const o = raw && JSON.parse(raw);
      if (Array.isArray(o?.deck?.slides) && o.deck.slides.length && o.deck.slides.every((s: Slide) => Array.isArray(s?.els))) {
        deck = o.deck;
        deck.media ??= {};
        if (Number.isInteger(o.cur) && deck.slides[o.cur]) cur = o.cur;
        masterMode = o.masterMode === true && Array.isArray(deck.master?.els);
        lastFmt = o.fmt === 'odp' ? 'odp' : 'pptx';
        if (typeof o.title === 'string') title.value = o.title;
      }
    } catch { /* uszkodzony szkic */ }
    render();
  }
  // ---------- kreator prezentacji i polecenia głosowe
  function buildFromSpec(d: DeckSpec) {
    act(() => {
      masterMode = false;
      // Only a genuinely untouched starter may be replaced. Text placeholders
      // alone do not prove that the slide has no objects, notes or formatting.
      const only = JSON.stringify(deck) === wizardStarter;
      const ts = titleSlide();
      ts.els[0].paras = [{ runs: [{ t: d.title, size: 54, b: true }], align: 'center' }];
      ts.els[1].paras = [{ runs: [{ t: d.subtitle || ' ', size: 28, color: '#666666' }], align: 'center' }];
      const list: Slide[] = [ts, ...d.slides.map((x) => {
        const sl = contentSlide();
        sl.els[0].paras = [{ runs: [{ t: x.title, size: 40, b: true }] }];
        sl.els[1].paras = (x.bullets.length ? x.bullets : ['']).map((b) => ({ runs: [{ t: b, size: 26 }], bullet: true }));
        if (x.notes) sl.notes = x.notes;
        return sl;
      })];
      if (only) { deck.slides.splice(0, 1, ...list); cur = 0; }
      else {
        const section = deck.slides[cur].section;
        if (section) for (const ns of list) ns.section = { ...section };
        deck.slides.splice(cur + 1, 0, ...list); cur += 1;
      }
      sel = null;
      const th = THEMES.find((t) => t.id === d.themeId); if (th) applyTheme({ ...deck, slides: list, master: undefined }, th);
      for (const ns of list) fitSlideTemplate(ns, deck.w, deck.h);
    });
    toast(root, 'Prezentacja gotowa. Popraw teksty ręcznie lub poproś asystenta o zmiany.');
  }
  function startWizard() {
    const owner = deck, target = deck.slides[cur];
    openSlideWizard(root, THEMES.map((t) => ({ id: t.id, name: t.name })), spec => {
      if (disposed || !root.isConnected || deck !== owner || deck.slides[cur] !== target) {
        toast(root, 'Prezentacja lub aktywny slajd uległy zmianie. Uruchom kreator ponownie.');
        return;
      }
      buildFromSpec(spec);
    });
  }
  const wizBtn = root.querySelector('#slwiz'); wizBtn?.addEventListener('click', startWizard);
  const setTitle = (txt: string) => act(() => { const e = slide().els.find((x) => x.paras); if (e) e.paras = [{ ...(e.paras?.[0] ?? { runs: [] }), runs: [{ ...(e.paras?.[0]?.runs[0] ?? { t: '' }), t: txt }] }]; });
  const addBullet = (txt: string) => act(() => { const e = slide().els.filter((x) => x.paras)[1] ?? slide().els.find((x) => x.paras); if (!e) return; const ps = (e.paras ?? []).filter((p) => p.runs.map((r) => r.t).join('').trim()); e.paras = [...ps, { runs: [{ t: txt, size: 26 }], bullet: true }]; });
  const slVoice = createVoice({
    root, onState: (on) => root.querySelector('#voice')?.classList.toggle('rec', on),
    hint: 'Polecenia: „następny slajd”, „poprzedni slajd”, „nowy slajd”, „tytuł …”, „punkt …”, „duplikuj slajd”, „usuń slajd”, „motyw …”, „pokaz”, „cofnij”, „koniec”.',
    command: (n, said) => {
      let m: RegExpExecArray | null;
      if (show) {
        const commands: Record<string,string> = { 'nastepny slajd':'ArrowRight', dalej:'ArrowRight', 'poprzedni slajd':'ArrowLeft', wstecz:'ArrowLeft', 'zakoncz pokaz':'Escape', 'czarny ekran':'b', 'bialy ekran':'w' };
        if (Object.prototype.hasOwnProperty.call(commands,n)) document.dispatchEvent(new KeyboardEvent('keydown',{key:commands[n]}));
        return true;
      }
      if (masterMode && (/^(nastepny slajd|dalej|nastepny|poprzedni slajd|wstecz|poprzedni|pierwszy slajd|ostatni slajd|nowy slajd|dodaj slajd|duplikuj slajd|kopiuj slajd|usun slajd|skasuj slajd)$/.test(n) ||
          /^(?:idz do |przejdz do )?slajd(?:u)? (?:numer )?\d+$/.test(n))) {
        toast(root,'Najpierw zakończ edycję wzorca.'); return true;
      }
      if (/^(nastepny slajd|dalej|nastepny)$/.test(n)) { cur = Math.min(deck.slides.length - 1, cur + 1); sel = null; render(); return true; }
      if (/^(poprzedni slajd|wstecz|poprzedni)$/.test(n)) { cur = Math.max(0, cur - 1); sel = null; render(); return true; }
      if ((m = /^(?:idz do |przejdz do )?slajd(?:u)? (?:numer )?(\d+)$/.exec(n))) {
        const target = Number(m[1]) - 1;
        if (!deck.slides[target]) toast(root, 'Nie ma slajdu o tym numerze.');
        else { cur = target; sel = null; multi.clear(); render(); }
        return true;
      }
      if (/^(pokaz od biezacego slajdu|pokaz od tego slajdu)$/.test(n)) { play(cur); return true; }
      if (/^(pierwszy slajd)$/.test(n)) { cur = 0; sel = null; render(); return true; }
      if (/^(ostatni slajd)$/.test(n)) { cur = deck.slides.length - 1; sel = null; render(); return true; }
      if (/^(nowy slajd|dodaj slajd)$/.test(n)) { newSlide('content')(); return true; }
      if (/^(duplikuj slajd|kopiuj slajd)$/.test(n)) { $('sl-dup').click(); return true; }
      if (/^(usun slajd|skasuj slajd)$/.test(n)) { if (deck.slides.length > 1) act(() => { deck.slides.splice(cur, 1); cur = Math.min(cur, deck.slides.length - 1); sel = null; }); return true; }
      if (/^(pokaz|uruchom pokaz|rozpocznij pokaz|odtworz)$/.test(n)) { play(0); return true; }
      if (/^(cofnij|anuluj)$/.test(n)) { $('undo').click(); return true; }
      if (/^(ponow|przywroc)$/.test(n)) { $('redo').click(); return true; }
      if (/^(kreator|kreator prezentacji|stworz prezentacje)$/.test(n)) { startWizard(); return true; }
      if ((m = /^motyw (.+)$/.exec(n))) { const th = THEMES.find((t) => norm2(t.name).includes(m![1]) || m![1].includes(norm2(t.name))); if (th) { act(() => applyTheme(deck, th)); return true; } }
      if ((m = /^tytul (.+)$/.exec(n))) { setTitle(said.replace(/^\S+\s+/, '')); return true; }
      if ((m = /^(?:punkt|dodaj punkt|wypunktowanie) (.+)$/.exec(n))) { addBullet(said.replace(/^(?:dodaj\s+)?\S+\s+/i, '').replace(/^punkt\s+/i, '')); return true; }
      return false;
    },
    text: (said) => addBullet(said.trim().replace(/[.!?]$/, '')),
  });
  const norm2 = (t: string) => t.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ł/g, 'l');
  root.querySelector('#voice')?.addEventListener('click', () => void slVoice.toggle());

  const slideText = (s: Slide) => s.els.filter((e) => e.paras).map((e) => (e.paras ?? []).map((p) => (p.bullet ? '- ' : '') + p.runs.map((r) => r.t).join('')).join('\n')).filter(Boolean).join('\n');
  const ai = mountAiPanel(root, {
    app: 'prezentacje',
    system: 'Jesteś asystentem w edytorze prezentacji. Odpowiadaj po polsku, zwięźle. Gdy proszą o plan lub treść slajdów, zwróć je w formacie: "## Tytuł slajdu" a pod nim punkty zaczynające się od "- " (maks. 5 krótkich punktów na slajd), bez dodatkowych komentarzy.',
    placeholder: 'Np. „Zaproponuj 5 slajdów o energii słonecznej”',
    context: () => ({ selection: slideText(slide()), document: deck.slides.map((s, i) => `Slajd ${i + 1}:\n${slideText(s)}`).join('\n\n') }),
    quick: [
      { label: 'Plan prezentacji', prompt: 'Zaproponuj plan prezentacji na temat: ' },
      { label: 'Skróć punkty', prompt: 'Skróć i uporządkuj punkty tego slajdu. Zwróć jako "## Tytuł" i listę punktów.' },
      { label: 'Notatki prelegenta', prompt: 'Napisz krótkie notatki prelegenta do tego slajdu.' },
    ],
    actions: [
      { label: 'Dodaj jako slajdy', show: (a) => extractSlides(a).length > 0, run: (a) => act(() => {
        masterMode = false;
        const list = extractSlides(a);
        list.forEach((s, i) => {
          const sl = contentSlide();
          sl.els[0].paras = [{ runs: [{ t: s.title, size: 40, b: true }] }];
          sl.els[1].paras = (s.bullets.length ? s.bullets : ['']).map((b) => ({ runs: [{ t: b, size: 26 }], bullet: true }));
          sl.section = deck.slides[cur].section;
          fitSlideTemplate(sl, deck.w, deck.h);
          deck.slides.splice(cur + 1 + i, 0, sl);
        });
        cur += 1; sel = null;
      }) },
    ],
  });
  root.querySelector('#ai')!.addEventListener('click', () => ai.toggle());
  // hooki do testów e2e
  (window as unknown as { __slides?: unknown }).__slides = { get deck() { return deck; }, get cur() { return cur; }, play, save };
  const beforeUnload = (e: BeforeUnloadEvent) => { if (editing || state() !== baseline) e.preventDefault(); };
  window.addEventListener('beforeunload', beforeUnload);
  window.addEventListener('paker:leave', () => {
    disposed = true;
    drafts.cancel();
    document.removeEventListener('copy', nativeCopy);
    document.removeEventListener('cut', nativeCopy);
    document.removeEventListener('paste', onPaste);
    window.removeEventListener('resize', onResize);
    document.removeEventListener('keydown', onKey);
    window.removeEventListener('beforeunload', beforeUnload);
  }, { once: true });
  return documentGuard(root, {
    discardFile: () => { baseline = state(); },
    saveFile: () => save(lastFmt, download, true),
    prepare: finishEdit,
    dirty: () => state() !== baseline,
    draftKey: DRAFT_KEY,
    saveDraft: () => { localStorage.setItem(DRAFT_KEY, draftState()); drafts.cancel(); },
    discard: () => { localStorage.removeItem(DRAFT_KEY); drafts.cancel(); },
  });
}




