import { parseCsv, parseSeparated } from '../io/delimited';
import { T } from '../i18n';
import { colorToHex } from '../io/util';

// Model prezentacji. Współrzędne w punktach (1 pt = 12700 EMU); slajd 16:9 to 960 x 540.
export interface Run { t: string; b?: boolean; i?: boolean; u?: boolean; underlineStyle?:'double'|'wave'; underlineColor?:string; strike?: boolean; strikeStyle?:'double'; script?: 'super' | 'sub'; baseline?:number; color?: string; size?: number; font?: string; href?: string; lang?:string; tracking?:number; caps?:'all'|'small'; highlight?:string }
export interface Para { runs: Run[]; dir?: 'rtl' | 'ltr'; align?: 'left' | 'center' | 'right' | 'justify'; bullet?: boolean; bulletLevel?:number; bulletChar?:string; /** kolor i rozmiar znaku względem tekstu; brak = jak tekst */ markColor?:string; markSize?:number; numberFormat?:NumberFormat; numberStart?:number; indentLeft?:number; indentRight?:number; firstLineIndent?:number; lineSpacing?:number; lineSpacingPt?:number; spaceBefore?:number; spaceAfter?:number }
/** Only deliberate external web/mail links, never script/file or relative
 * targets. Retain the supplied URL text after validating its protocol. */
export function safeSlideHref(value:unknown):string|undefined {
  if(typeof value!=='string')return;
  const href=value.trim();
  if(!href||href.length>8192||/[\u0000-\u001f\u007f]/.test(value))return;
  try{
    const url=new URL(href);
    if((url.protocol==='http:'||url.protocol==='https:')&&/^https?:\/\//i.test(href)&&url.hostname&&!url.username&&!url.password)return href;
    if(url.protocol==='mailto:'&&url.pathname)return href;
  }catch{/* malformed URL */}
  return;
}
export type ElType = 'text' | 'rect' | 'ellipse' | 'roundRect' | 'image' | 'triangle' | 'rightTriangle' | 'hexagon' | 'pentagon' | 'trapezoid' | 'star5' | 'octagon' | 'chevron' | 'parallelogram' | 'diamond' | 'rightArrow' | 'downArrow' | 'line' | 'arrow' | 'table' | 'chart';
export const isLine = (t: ElType) => t === 'line' || t === 'arrow';
export const isPolygon = (t:ElType) => t==='triangle'||t==='rightTriangle'||t==='hexagon'||t==='pentagon'||t==='trapezoid'||t==='star5'||t==='octagon'||t==='chevron'||t==='parallelogram'||t==='diamond'||t==='rightArrow'||t==='downArrow';
export const canFlip = (t:ElType) => t==='image'||isLine(t)||isPolygon(t);
/** Reflect a selection as a unit, preserving readable text while mirroring
 * geometric shapes and pictures relative to the selection's bounding box. */
export function flipSlideElements(els:El[],axis:'fh'|'fv'):boolean {
  if(!els.length||els.length===1&&!canFlip(els[0].type))return false;
  const coord=axis==='fh'?'x':'y',size=axis==='fh'?'w':'h';
  let lo=Infinity,hi=-Infinity;
  for(const el of els){
    const b=slideVisualBounds(el);if(!b)return false;
    const from=coord==='x'?b.x1:b.y1,to=coord==='x'?b.x2:b.y2;
    lo=Math.min(lo,from);hi=Math.max(hi,to);
  }
  // Mirror the box centre around the visual selection centre, not the
  // unrotated rectangle's bounding box. Keep the whole reflected selection.
  const positions=els.map(el=>hi-(el[coord]-lo)-el[size]);
  if(positions.some((position,i)=>!Number.isFinite(position)||!slideVisualBounds({...els[i],[coord]:position,rotation:normalizeRotation(-(els[i].rotation??0))})))return false;
  for(const [i,el] of els.entries()){
    if(els.length>1){el[coord]=positions[i];if(validRotation(el.rotation))el.rotation=normalizeRotation(-el.rotation);}
    if(canFlip(el.type))el[axis]=!el[axis]||undefined;
  }
  return true;
}
/** Fraction removed from each side of the source image, before mirroring. */
export interface ImageCrop { left:number; top:number; right:number; bottom:number }
/** Physical text-box interior margins, in slide units. */
export interface TextInsets { left:number; top:number; right:number; bottom:number }
export const DEFAULT_TEXT_INSETS:TextInsets={left:7.2,top:3.6,right:7.2,bottom:3.6};
export const validLineSpacing=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&n>0&&n<=1000;
export const validFixedLineSpacing=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&n>0&&n<=1584;
export const validTracking=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&Math.abs(n)<=40;
export function safeTextLanguage(value:unknown):string|undefined{
  if(typeof value!=='string'||value.length>63||! /^[A-Za-z]{2,8}(?:-[A-Za-z0-9]{1,8}){0,7}$/.test(value))return;
  try{return Intl.getCanonicalLocales(value)[0];}catch{return;}
}
export const NUMBER_FORMATS=['arabicPeriod','arabicParenR','alphaLcPeriod','alphaLcParenR','alphaUcPeriod','alphaUcParenR','romanLcPeriod','romanLcParenR','romanUcPeriod','romanUcParenR'] as const;
export type NumberFormat=typeof NUMBER_FORMATS[number];
export const validNumberFormat=(value:unknown):value is NumberFormat=>typeof value==='string'&&(NUMBER_FORMATS as readonly string[]).includes(value);
export const validNumberStart=(value:unknown):value is number=>typeof value==='number'&&Number.isInteger(value)&&value>=1&&value<=32767;
export function paragraphNumbers(paras:Para[]):(number|undefined)[]{
  const counters=new Map<number,{format:NumberFormat;value:number}>();
  return paras.map(p=>{
    const level=validBulletLevel(p.bulletLevel)?p.bulletLevel:0;
    for(const k of counters.keys())if(k>level)counters.delete(k);
    if(!p.bullet||!validNumberFormat(p.numberFormat)){if(!p.bullet)counters.clear();else counters.delete(level);return;}
    const old=counters.get(level);
    const value=validNumberStart(p.numberStart)?p.numberStart:old?.format===p.numberFormat?Math.min(32767,old.value+1):1;
    counters.set(level,{format:p.numberFormat,value});return value;
  });
}
export function numberingLabel(format:NumberFormat,n:number):string{
  if(!validNumberFormat(format)||!validNumberStart(n))return '';
  let text=String(n);
  if(format.startsWith('alpha')){
    text='';for(let m=n;m>0;m=Math.floor((m-1)/26))text=String.fromCharCode(65+(m-1)%26)+text;
    if(format.startsWith('alphaLc'))text=text.toLowerCase();
  }else if(format.startsWith('roman')&&n<=3999){
    const digits:[number,string][]=[[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']];
    let m=n;text='';for(const [v,c] of digits)while(m>=v){text+=c;m-=v;}
    if(format.startsWith('romanLc'))text=text.toLowerCase();
  }
  return text+(format.endsWith('ParenR')?')':'.');
}
export const validMarkSize=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&n>=0.25&&n<=4;
export const validBulletLevel=(n:unknown):n is number=>typeof n==='number'&&Number.isInteger(n)&&n>=0&&n<=8;
export function safeBulletChar(value:unknown):string|undefined{
  if(!validSlideText(value)||Array.from(value).length!==1||/[\s\u0000-\u001f\u007f]/u.test(value))return;
  return value;
}
export const validIndent=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&Math.abs(n)<=100000;
export const validParagraphSpace=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&n>=0&&n<=100000;
export const validImageOpacity=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&n>=0&&n<=1;
export const validTextInsets=(value:TextInsets):boolean=>([value.left,value.top,value.right,value.bottom]).every(n=>Number.isFinite(n)&&n>=0&&n<=2147483647/12700);
export const customTextInsets=(partial:Partial<TextInsets>):TextInsets|undefined=>{
  const value={...DEFAULT_TEXT_INSETS,...partial};
  return validTextInsets(value)&&Object.entries(value).some(([key,n])=>Math.abs(n-DEFAULT_TEXT_INSETS[key as keyof TextInsets])>1e-8)?value:undefined;
};
/** Ujemny margines oznacza puste miejsce wokół obrazu (tak PowerPoint zapisuje „Dopasuj”). */
export const validImageCrop = (crop:ImageCrop):boolean => {
  const values=[crop.left,crop.top,crop.right,crop.bottom];
  return values.every(n=>Number.isFinite(n)&&n>=-100&&n<1)&&crop.left+crop.right<1&&crop.top+crop.bottom<1;
};
export type LineCap='flat'|'round'|'square';
export type LineJoin='miter'|'round'|'bevel';
export const validLineCap=(value:unknown):value is LineCap=>value==='flat'||value==='round'||value==='square';
export const validLineJoin=(value:unknown):value is LineJoin=>value==='miter'||value==='round'||value==='bevel';
export function safeObjectName(value:unknown):string|undefined{
  if(typeof value!=='string')return;
  const name=value.trim();if(name&&name.length<=1024&&!/[\u0000-\u001f\u007f]/.test(name)&&!/[\uD800-\uDFFF\uFFFE\uFFFF]/u.test(name))return name;
}
export type ArrowStyle='triangle'|'stealth'|'diamond'|'oval'|'open';
export const validArrowStyle=(value:unknown):value is ArrowStyle=>typeof value==='string'&&['triangle','stealth','diamond','oval','open'].includes(value);
export const validRotation=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&n>=0&&n<360;
export function normalizeRotation(n:number):number|undefined{
  if(!Number.isFinite(n))return;
  const deg=((n%360)+360)%360;
  return deg>1e-8&&360-deg>1e-8?deg:undefined;
}
export const canRotate=(type:ElType)=>type==='text'||type==='rect'||type==='ellipse'||type==='roundRect'||type==='image'||isPolygon(type);
export const validScriptBaseline=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&Math.abs(n)<=100;
export const validFontSize=(n:unknown):n is number=>typeof n==='number'&&Number.isFinite(n)&&n>=1&&n<=4000;
export function safeFontFamily(value:unknown):string|undefined{
  if(typeof value!=='string')return;
  const family=value.trim();
  return family&&family.length<=256&&validSlideText(family)&&!/[\u0000-\u001f\u007f]/.test(family)?family:undefined;
}
/** Uniform cell formatting. Sparse overrides use row:column (zero based). */
export const TABLE_SIDES=['left','top','right','bottom'] as const;
export type TableSide=typeof TABLE_SIDES[number];
export interface TableCellEdge {width:number;color?:string}
export interface TableCellStyle {
  /** scalona komórka: liczba wierszy i kolumn; działa tylko, gdy zasłonięte komórki są puste */
  span?:[number,number];
  fill?:string; color?:string; size?:number; font?:string;
  b?:boolean; i?:boolean; u?:boolean; strike?:boolean;
  align?:'left'|'center'|'right'|'justify'; anchor?:'top'|'middle'|'bottom';
  borders?:Partial<Record<TableSide,TableCellEdge>>; padding?:Partial<TextInsets>;
}
export interface El {
  geom?: import('./shapes').Geom; // dodatkowy kształt (typ rect) – patrz shapes.ts
  /** gradient wypełnienia i cień – patrz paint.ts */
  grad?: import('./paint').Gradient; shadow?: import('./paint').Shadow;
  /** łącznik łamany lub zaokrąglony (typ line/arrow) */
  conn?: import('./paint').Connector;
  /** kształty, do których przyczepiono końce linii – patrz links.ts */
  ends?: { from?: import('./links').LineEnd; to?: import('./links').LineEnd };
  /** wysokość dopasowana do tekstu; przestaje obowiązywać, gdy ktoś zmieni rozmiar pola */
  fitH?: number;
  id: string; type: ElType; x: number; y: number; w: number; h: number;
  paras?: Para[]; insets?: TextInsets; noWrap?:boolean; verticalText?:boolean; rotation?:number; fill?: string; line?: string; lineW?: number; anchor?: 'top' | 'middle' | 'bottom';
  href?:string; name?:string; fillOpacity?:number; lineOpacity?:number; lineCap?:LineCap; lineJoin?:LineJoin; img?: string; crop?: ImageCrop; opacity?:number; dash?:'dash'|'dot'; alt?: string; fh?: boolean; fv?: boolean; doubleArrow?: boolean; arrowStyle?:ArrowStyle; arrowStartStyle?:ArrowStyle;
  /** tabela: tekst komórek, względne szerokości kolumn (suma 1), rozmiar czcionki, wiersz nagłówka */
  cells?: string[][]; colW?: number[]; rowH?: number[]; fs?: number; hdr?: boolean; cellStyles?:Record<string,TableCellStyle>;
  /** identyfikator grupy – obiekty o tym samym `grp` zaznaczają się i przesuwają razem */
  grp?: string;
  /** animacja wejścia w pokazie (kolejne kliknięcia, w kolejności obiektów na slajdzie) */
  anim?: 'appear' | 'fade' | 'wipe' | 'fly' | 'float' | 'zoom' | 'split' | 'circle' | 'turn' | 'pulse' | 'grow' | 'spin' | 'teeter' | 'xAppear' | 'xFade' | 'xWipe' | 'xFly' | 'xZoom';
  /** kiedy rusza efekt (brak = po kliknięciu) i z jakim opóźnieniem (ms) */
  animStart?: 'with' | 'after'; animDelay?: number;
  /** film lub dźwięk (typ image): plik w `media` albo adres w sieci; `img` to klatka podglądu */
  av?: { kind: 'video' | 'audio'; media?: string; url?: string; auto?: boolean; loop?: boolean; mute?: boolean };
  /** symbol zastępczy układu z PowerPointa */
  ph?: { type?: string; idx?: string; sz?: string; orient?: string };
  /** obiekt pochodzący z układu (skrót wyglądu); sp – numer kształtu w pliku; raw – klucz obiektu zachowanego w Deck.keep */
  lay?: string; sp?: string; raw?: string; rawKey?: string; odf?: string;
  animDuration?:number; animDirection?:AnimationDirection;
  animOrder?: number;
  /** wykres: dane i typ (obraz PNG w `img` służy do eksportu) */
  chLook?: import('../sheets/chart-paint').ChartPaint;
  ch?: { type: import('../sheets/chart').ChartType; title: string; hole?: boolean; cats: string[]; series: { name: string; vals: number[]; missing?: boolean[]; kind?: import('../sheets/chart').SeriesKind; sec?: boolean }[] };
}

/** Choose the higher contrast of black and white for the actual header fill. */
export function tableHeaderText(fill?:string):string {
  const hex=colorToHex(fill ?? '#2b6cb0') ?? '2B6CB0';
  const rgb=[0,2,4].map(i=>parseInt(hex.slice(i,i+2),16)/255)
    .map(c=>c<=0.04045?c/12.92:((c+0.055)/1.055)**2.4);
  const luminance=0.2126*rgb[0]+0.7152*rgb[1]+0.0722*rgb[2];
  return (luminance+0.05)/0.05>=1.05/(luminance+0.05)?'#000000':'#ffffff';
}

const cellHex=(v:unknown):string|undefined=>typeof v==='string'&&/^#[0-9a-f]{6}$/i.test(v)?v.toLowerCase():undefined;
/** Ignore malformed recovered/clipboard styles and accept explicit false. */
export function cleanTableCellStyle(value:unknown):TableCellStyle {
  if(!value||typeof value!=='object')return {};
  const s=value as TableCellStyle,out:TableCellStyle={};
  const fill=s.fill==='transparent'?'transparent':cellHex(s.fill),color=cellHex(s.color);
  if(fill)out.fill=fill;if(color)out.color=color;
  if(validFontSize(s.size))out.size=s.size;
  const font=safeFontFamily(s.font);if(font)out.font=font;
  for(const k of ['b','i','u','strike'] as const)if(typeof s[k]==='boolean')out[k]=s[k];
  if(s.align==='left'||s.align==='center'||s.align==='right'||s.align==='justify')out.align=s.align;
  if(s.anchor==='top'||s.anchor==='middle'||s.anchor==='bottom')out.anchor=s.anchor;
  if(Array.isArray(s.span)&&s.span.length===2&&s.span.every(n=>Number.isInteger(n)&&n>=1&&n<=4096)&&s.span[0]*s.span[1]>1)out.span=[s.span[0],s.span[1]];
  for(const side of TABLE_SIDES){
    const edge=s.borders?.[side];if(edge&&typeof edge.width==='number'&&Number.isFinite(edge.width)&&edge.width>=0&&edge.width<=1584)(out.borders??={})[side]={width:edge.width,...(cellHex(edge.color)?{color:cellHex(edge.color)}:{})};
    const pad=s.padding?.[side];if(typeof pad==='number'&&Number.isFinite(pad)&&pad>=0&&pad<=2147483647/12700)(out.padding??={})[side]=pad;
  }
  return out;
}
export function tableCellBase(el:El,row:number):TableCellStyle {
  const head=!!el.hdr&&row===0;
  // Table-wide fills in older documents can use CSS rgb()/named colors.
  // Normalize before deriving the cell default, without relaxing cell overrides.
  const headerHex=colorToHex(el.fill);
  return {fill:head?(headerHex?'#'+headerHex.toLowerCase():'#2b6cb0'):'#ffffff',color:head?tableHeaderText(el.fill):'#222222',size:validFontSize(el.fs)?el.fs:18,b:head,i:false,u:false,strike:false,align:'left',anchor:'middle'};
}
export function tableCellStyle(el:El,row:number,col:number):TableCellStyle {
  return {...tableCellBase(el,row),...cleanTableCellStyle(el.cellStyles?.[`${row}:${col}`])};
}
/** Remove redundant formatting so table-wide changes still affect cells that
 * use defaults rather than an explicitly different cell appearance. */
export function compactTableCellStyle(el:El,row:number,value:unknown):TableCellStyle|undefined {
  const style=cleanTableCellStyle(value),base=tableCellBase(el,row);
  for(const k of Object.keys(style) as (keyof TableCellStyle)[])if(style[k]===base[k])delete style[k];
  if(style.borders){
    for(const side of TABLE_SIDES){const edge=style.borders[side];if(edge&&edge.width===(el.lineW??1)&&(edge.width===0||(edge.color??cellHex(el.line)??'#999999')===(cellHex(el.line)??'#999999')))delete style.borders[side];}
    if(!Object.keys(style.borders).length)delete style.borders;
  }
  return Object.keys(style).length?style:undefined;
}
export function replaceTableCellStyle(el:El,row:number,col:number,value:unknown):Partial<El>|undefined {
  const cells=el.cells??[],cols=cells.reduce((max,r)=>Math.max(max,r.length),0);
  if(el.type!=='table'||!Number.isInteger(row)||!Number.isInteger(col)||row<0||col<0||row>=cells.length||col>=cols)return;
  const styles={...el.cellStyles},key=`${row}:${col}`;const next=compactTableCellStyle(el,row,value);
  if(next)styles[key]=next;else delete styles[key];
  return {cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Remap existing styles together with table data, including duplicated tracks. */
function remapTableCellStyles(el:El,axis:'row'|'col',map:(index:number)=>number[]):Record<string,TableCellStyle>|undefined {
  const out:Record<string,TableCellStyle>={},rows=el.cells?.length??0,cols=(el.cells??[]).reduce((max,r)=>Math.max(max,r.length),0);
  for(const [key,value] of Object.entries(el.cellStyles??{})){
    const m=/^(\d+):(\d+)$/.exec(key);if(!m)continue;
    const r=Number(m[1]),c=Number(m[2]);if(r>=rows||c>=cols)continue;
    const style=cleanTableCellStyle(value);if(!Object.keys(style).length)continue;
    for(const n of map(axis==='row'?r:c))out[axis==='row'?`${n}:${c}`:`${r}:${n}`]=cleanTableCellStyle(style);
  }
  return Object.keys(out).length?out:undefined;
}
export function tableCellEdge(el:El,style:TableCellStyle,side:TableSide):Required<TableCellEdge>{
  const edge=style.borders?.[side];
  return {width:edge?.width??el.lineW??1,color:edge?.color??cellHex(el.line)??'#999999'};
}
/** Scalone komórki tabeli: `of` podaje rozmiar lewego górnego pola, `hidden` – komórki zasłonięte.
 * Scalenie, które po zmianie tabeli nie mieści się, nakłada na inne albo zasłaniałoby tekst, jest pomijane. */
export function tableSpans(el:El):{of:Map<string,[number,number]>;hidden:Map<string,string>}{
  const of=new Map<string,[number,number]>(),hidden=new Map<string,string>(),cells=el.cells??[],rows=cells.length;
  let cols=-1;
  const found:[number,number,[number,number]][]=[];
  for(const [key,value] of Object.entries(el.cellStyles??{})){
    const span=value?.span&&cleanTableCellStyle(value).span,m=span&&/^(\d+):(\d+)$/.exec(key);if(!span||!m)continue;
    if(cols<0)cols=cells.reduce((max,row)=>Math.max(max,row.length),0);
    const r=Number(m[1]),c=Number(m[2]);if(r<rows&&c<cols)found.push([r,c,[Math.min(span[0],rows-r),Math.min(span[1],cols-c)]]);
  }
  found.sort((a,b)=>a[0]-b[0]||a[1]-b[1]);
  for(const [r,c,[rs,cs]] of found){
    if(rs*cs<2||hidden.has(`${r}:${c}`))continue;
    const under:string[]=[];let ok=true;
    for(let y=r;y<r+rs&&ok;y++)for(let x=c;x<c+cs;x++){
      if(y===r&&x===c)continue;
      const k=`${y}:${x}`;if((cells[y][x]??'')!==''||hidden.has(k)||of.has(k)){ok=false;break;}
      under.push(k);
    }
    if(!ok)continue;
    of.set(`${r}:${c}`,[rs,cs]);for(const k of under)hidden.set(k,`${r}:${c}`);
  }
  return {of,hidden};
}
/** Po wstawieniu lub usunięciu wierszy/kolumn scalenie rośnie albo maleje, a tekst usuniętej pierwszej komórki przechodzi dalej. */
function keepTableSpans(old:El,axis:'row'|'col',place:(i:number)=>number|undefined,cells:string[][],styles:Record<string,TableCellStyle>|undefined):Record<string,TableCellStyle>|undefined{
  const {of}=tableSpans(old);if(!of.size)return styles;
  const out={...styles};
  for(const [key,[rs,cs]] of of){
    const [r,c]=key.split(':').map(Number),first=axis==='row'?r:c,size=axis==='row'?rs:cs;
    const left=Array.from({length:size},(_,i)=>place(first+i)).filter((i):i is number=>i!==undefined);if(!left.length)continue;
    const at=Math.min(...left),length=Math.max(...left)-at+1,to=axis==='row'?`${at}:${c}`:`${r}:${at}`;
    const span:[number,number]=axis==='row'?[length,cs]:[rs,length],style=cleanTableCellStyle(old.cellStyles?.[key]);
    if(place(first)===undefined){const row=cells[axis==='row'?at:r],col=axis==='row'?c:at;if(row)row[col]=old.cells?.[r]?.[c]??'';}
    delete style.span;if(span[0]*span[1]>1)style.span=span;
    if(Object.keys(style).length)out[to]=style;else delete out[to];
  }
  return Object.keys(out).length?out:undefined;
}
/** Scala zakres w jedną komórkę. Teksty łączą się w kolejnych wierszach, a wcześniejsze scalenia wchodzą w całości. */
export function mergeTableCells(el:El,range:TableRange):Partial<El>|undefined{
  if(!validTableRange(el,range))return;
  const {of}=tableSpans(el),q={...range};
  for(let grown=true;grown;){
    grown=false;
    for(const [key,[rs,cs]] of of){
      const [r,c]=key.split(':').map(Number),r2=r+rs-1,c2=c+cs-1;
      if(r>q.r2||c>q.c2||r2<q.r1||c2<q.c1||(r>=q.r1&&c>=q.c1&&r2<=q.r2&&c2<=q.c2))continue;
      q.r1=Math.min(q.r1,r);q.c1=Math.min(q.c1,c);q.r2=Math.max(q.r2,r2);q.c2=Math.max(q.c2,c2);grown=true;
    }
  }
  if(q.r1===q.r2&&q.c1===q.c2)return;
  const cells=el.cells!.map(r=>[...r]),styles={...el.cellStyles},texts:string[]=[];
  for(let r=q.r1;r<=q.r2;r++)for(let c=q.c1;c<=q.c2;c++){
    const key=r+':'+c,value=cells[r][c]??'';if(value.trim())texts.push(value);
    while(cells[r].length<=c)cells[r].push('');cells[r][c]='';
    if(styles[key]?.span){const {span:_span,...rest}=styles[key];void _span;if(Object.keys(rest).length)styles[key]=rest;else delete styles[key];}
  }
  cells[q.r1][q.c1]=texts.join('\n');
  const key=q.r1+':'+q.c1;styles[key]={...cleanTableCellStyle(styles[key]),span:[q.r2-q.r1+1,q.c2-q.c1+1]};
  return {cells,cellStyles:styles};
}
/** Rozdziela wszystkie scalenia, które zachodzą na zakres; tekst zostaje w pierwszej komórce. */
export function splitTableCells(el:El,range:TableRange):Partial<El>|undefined{
  if(!validTableRange(el,range))return;
  const styles={...el.cellStyles};let changed=false;
  for(const [key,[rs,cs]] of tableSpans(el).of){
    const [r,c]=key.split(':').map(Number);if(r>range.r2||c>range.c2||r+rs-1<range.r1||c+cs-1<range.c1)continue;
    const look=cleanTableCellStyle(styles[key]);delete look.span;changed=true;
    // Odsłonięte pola wyglądają jak scalona komórka, a nie jak przypadkowe resztki.
    for(let y=r;y<r+rs;y++)for(let x=c;x<c+cs;x++){const next=compactTableCellStyle(el,y,look);if(next)styles[y+':'+x]=next;else delete styles[y+':'+x];}
  }
  return changed?{cellStyles:Object.keys(styles).length?styles:undefined}:undefined;
}
export interface TableRange {r1:number;c1:number;r2:number;c2:number}
function tableShape(el:El):{rows:number;cols:number}|undefined{
  const cells=el.cells??[],rows=cells.length,cols=cells.reduce((max,row)=>Math.max(max,row.length),0);
  return el.type==='table'&&rows>0&&cols>0&&rows<=4096&&cols<=4096&&rows*cols<=1000000?{rows,cols}:undefined;
}
export function validTableRange(el:El,range:TableRange):boolean{
  const shape=tableShape(el);if(!shape)return false;
  const {r1,c1,r2,c2}=range;return [r1,c1,r2,c2].every(Number.isInteger)&&r1>=0&&c1>=0&&r2>=r1&&c2>=c1&&r2<shape.rows&&c2<shape.cols;
}
export function formatTableRange(el:El,range:TableRange,style:TableCellStyle,merge=true):Partial<El>|undefined{
  if(!validTableRange(el,range))return;
  const styles={...el.cellStyles};
  for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){
    const key=`${r}:${c}`,kept=cleanTableCellStyle(styles[key]),effective=merge?{...kept,...style}:{...style,span:style.span??kept.span};
    const next=compactTableCellStyle(el,r,effective);if(next)styles[key]=next;else delete styles[key];
  }
  return {cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Undefined keeps a property, null restores the table/default margin. */
export interface TableGeometryUpdate {
  borders?:Partial<Record<TableSide,{width?:number|null;color?:string|null}>>;
  padding?:Partial<Record<TableSide,number|null>>;
}
export function formatTableGeometryRange(el:El,range:TableRange,update:TableGeometryUpdate):Partial<El>|undefined{
  if(!validTableRange(el,range))return;
  let changed=false;
  for(const side of TABLE_SIDES){
    const edge=update.borders?.[side],pad=update.padding?.[side];
    if(edge?.width!=null&&(!Number.isFinite(edge.width)||edge.width<0||edge.width>1584))return;
    if(edge?.color!=null&&!cellHex(edge.color))return;
    if(pad!=null&&(!Number.isFinite(pad)||pad<0||pad>2147483647/12700))return;
    if(edge?.width!==undefined||edge?.color!==undefined||pad!==undefined)changed=true;
  }
  if(!changed)return;
  const styles={...el.cellStyles};
  for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){
    const key=`${r}:${c}`,style=cleanTableCellStyle(styles[key]);
    for(const side of TABLE_SIDES){
      const edge=update.borders?.[side],pad=update.padding?.[side];
      if(edge&&(edge.width!==undefined||edge.color!==undefined)){
        const old=style.borders?.[side],width=edge.width===undefined?(old?.width??el.lineW??1):(edge.width??el.lineW??1);
        const color=edge.color===undefined?old?.color:edge.color??undefined;
        (style.borders??={})[side]={width,...(color?{color}:{})};
      }
      if(pad===null){if(style.padding)delete style.padding[side];}
      else if(pad!==undefined)(style.padding??={})[side]=pad;
    }
    const next=compactTableCellStyle(el,r,style);if(next)styles[key]=next;else delete styles[key];
  }
  return {cellStyles:Object.keys(styles).length?styles:undefined};
}
export function copyTableCellFormat(el:El,row:number,col:number,range:TableRange):Partial<El>|undefined{
  if(!validTableRange(el,{r1:row,r2:row,c1:col,c2:col}))return;
  const {span:_span,...format}=tableCellStyle(el,row,col);void _span;
  return formatTableRange(el,range,format,false);
}
export function clearTableRangeFormat(el:El,range:TableRange):Partial<El>|undefined{
  if(!validTableRange(el,range))return;
  const styles={...el.cellStyles};
  for(const key of Object.keys(styles)){
    const [r,c]=key.split(':').map(Number);
    if(r>=range.r1&&r<=range.r2&&c>=range.c1&&c<=range.c2){const span=cleanTableCellStyle(styles[key]).span;if(span)styles[key]={span};else delete styles[key];}
  }
  return {cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Accept XML 1.0 text without silently replacing invalid pasted content. */
export const validSlideText=(v:unknown):v is string=>typeof v==='string'&&!/[\u0000-\u0008\u000b\u000c\u000e-\u001f\uD800-\uDFFF\uFFFE\uFFFF]/u.test(v);
export function fillTableRange(el:El,range:TableRange,value:string):Partial<El>|undefined{
  if(!validTableRange(el,range)||!validSlideText(value)||value.length*(range.r2-range.r1+1)*(range.c2-range.c1+1)>2000000)return;
  const cells=el.cells!.map(row=>[...row]);
  for(let r=range.r1;r<=range.r2;r++){while(cells[r].length<=range.c2)cells[r].push('');for(let c=range.c1;c<=range.c2;c++)cells[r][c]=value;}
  return {cells};
}
export function tableRangeTsv(el:El,range:TableRange):string|undefined{
  if(!validTableRange(el,range))return;
  const rows:string[]=[];let length=0;
  for(let r=range.r1;r<=range.r2;r++){
    const row:string[]=[];
    for(let c=range.c1;c<=range.c2;c++){
      const value=el.cells![r][c]??'';
      if(!validSlideText(value))return;
      const quoted=/["\t\r\n]/.test(value)||value.startsWith('\uFEFF')||(!value&&range.c1===range.c2)?'"'+value.replace(/"/g,'""')+'"':value;
      length+=quoted.length+1;if(length>2000000)return;row.push(quoted);
    }
    rows.push(row.join('\t'));
  }
  return rows.join('\n');
}
/** Export a standards-compatible CSV selection without changing resident data. */
export function tableRangeCsv(el:El,range:TableRange):string|undefined{
  if(!validTableRange(el,range))return;
  const rows:string[]=[];let length=0;
  for(let r=range.r1;r<=range.r2;r++){
    const row:string[]=[];for(let c=range.c1;c<=range.c2;c++){
      const value=el.cells![r][c]??'';
      if(!validSlideText(value))return;
      const quoted=/[",\r\n;\t]/.test(value)||value.startsWith('\uFEFF')||/^sep=./i.test(value)||(!value&&range.c1===range.c2)?'"'+value.replace(/"/g,'""')+'"':value;
      length+=quoted.length+2;if(length>2000000)return;row.push(quoted);
    }rows.push(row.join(','));
  }
  // An Excel-style separator directive is also valid literal cell data.
  // Declare the actual comma delimiter first to keep that first record.
  const directiveLike=/^(?:"sep=[,;|\t]"|sep=[,;|\t])$/i.test(rows[0]??'');
  return (directiveLike?'sep=,\r\n':'')+rows.join('\r\n');
}
/** Fill a row- or column-major rectangle with exact fixed-decimal numbers. */
export function tableNumberSeries(el:El,range:TableRange,start:string,step:string,axis:'row'|'col'):Partial<El>|undefined{
  if(!validTableRange(el,range)||!['row','col'].includes(axis))return;
  const parse=(v:string)=>{
    if(v.length>48)return;const m=/^([+-]?)(?:(\d{1,32})(?:[.,](\d{0,12}))?|[.,](\d{1,12}))$/.exec(v.trim());if(!m)return;
    const frac=m[3]??m[4]??'';return {number:BigInt(m[1]+(m[2]??'0')+frac),scale:frac.length};
  };
  const a=parse(start),b=parse(step);if(!a||!b)return;
  const scale=Math.max(a.scale,b.scale),ten=10n**BigInt(scale),first=a.number*10n**BigInt(scale-a.scale),delta=b.number*10n**BigInt(scale-b.scale);
  const rows=range.r2-range.r1+1,cols=range.c2-range.c1+1;
  const format=(n:bigint)=>{const neg=n<0n?'-':'',v=n<0n?-n:n;return neg+(scale?String(v/ten)+'.'+String(v%ten).padStart(scale,'0'):String(v));};
  const cells=el.cells!.map(r=>[...r]);let units=0;
  for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
    const value=format(first+delta*BigInt(axis==='row'?r*cols+c:c*rows+r));units+=value.length;
    if(units>2000000)return;
    const ri=range.r1+r,ci=range.c1+c;
    while(cells[ri].length<=ci)cells[ri].push('');cells[ri][ci]=value;
  }
  return {cells};
}
/** Repeat the leading row or column across a selection with independent
 * effective cell styles, reading exclusively from the pre-edit table. */
export function tableFillFromEdge(el:El,range:TableRange,axis:'row'|'col'):Partial<El>|undefined{
  if(!validTableRange(el,range)||!['row','col'].includes(axis))return;
  const cells=el.cells!.map(r=>[...r]),styles={...el.cellStyles};let size=0;
  for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){
    const sr=axis==='row'?range.r1:r,sc=axis==='col'?range.c1:c;
    if(sr===r&&sc===c)continue;
    const value=el.cells![sr][sc]??'';if(!validSlideText(value))return;
    size+=value.length;if(size>2000000)return;
    while(cells[r].length<=c)cells[r].push('');cells[r][c]=value;
    const style=compactTableCellStyle(el,r,{...tableCellStyle(el,sr,sc),span:undefined}),key=r+':'+c;
    if(style)styles[key]=style;else delete styles[key];
  }
  return {cells,cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Set a border pattern over a rectangle instead of repeating all four edges
 * of every cell. Shared internal edges are explicitly identical on both sides. */
export function tableRangeBorderPreset(el:El,range:TableRange,preset:'outside'|'inside'|'all'|'none',width:number,color:string):Partial<El>|undefined{
  if(!validTableRange(el,range)||!['outside','inside','all','none'].includes(preset)||!Number.isFinite(width)||width<0||width>1584||!cellHex(color))return;
  const styles={...el.cellStyles};
  for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){
    const key=r+':'+c,style=cleanTableCellStyle(styles[key]);
    style.borders={};
    for(const side of TABLE_SIDES){
      const outside=side==='left'?c===range.c1:side==='right'?c===range.c2:side==='top'?r===range.r1:r===range.r2;
      const enabled=preset==='all'||(preset==='outside'&&outside)||(preset==='inside'&&!outside);
      style.borders[side]=enabled?{width,color}:{width:0};
    }
    const next=compactTableCellStyle(el,r,style);if(next)styles[key]=next;else delete styles[key];
  }
  return {cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Trim leading/trailing whitespace only, retaining internal lines and cell style. */
export function tableTrimRange(el:El,range:TableRange):Partial<El>|undefined{
  if(!validTableRange(el,range))return;
  const cells=el.cells!.map(r=>[...r]);let changed=false;
  for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){
    const value=cells[r][c];if(value===undefined)continue;
    if(!validSlideText(value))return;const trim=value.trim();if(trim!==value){cells[r][c]=trim;changed=true;}
  }
  return changed?{cells}:{};
}
/** Transpose an existing square selection in-place, preserving the rest
 * of the table and remapping directional cell geometry. */
export function tableTransposeSquare(el:El,range:TableRange):Partial<El>|undefined{
  if(!validTableRange(el,range)||range.r2-range.r1!==range.c2-range.c1)return;
  const cells=el.cells!.map(r=>[...r]),styles={...el.cellStyles},n=range.r2-range.r1+1;
  const sides:Record<TableSide,TableSide>={left:'top',top:'left',right:'bottom',bottom:'right'};
  for(let r=0;r<n;r++)for(let c=0;c<n;c++){
    const sr=range.r1+r,sc=range.c1+c,tr=range.r1+c,tc=range.c1+r,value=el.cells![sr][sc]??'';
    if(!validSlideText(value))return;while(cells[tr].length<=tc)cells[tr].push('');cells[tr][tc]=value;
    const style=tableCellStyle(el,sr,sc),old=cleanTableCellStyle(style);
    if(old.span)style.span=[old.span[1],old.span[0]];
    if(old.borders){style.borders={};for(const side of TABLE_SIDES){const v=old.borders[side];if(v)style.borders[sides[side]]={...v};}}
    if(old.padding){style.padding={};for(const side of TABLE_SIDES){const v=old.padding[side];if(v!==undefined)style.padding[sides[side]]=v;}}
    const next=compactTableCellStyle(el,tr,style),key=tr+':'+tc;if(next)styles[key]=next;else delete styles[key];
  }
  return {cells,cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Split one existing table column into adjoining fields, using an explicit
 * delimiter and quoted-field parser. If any row overflows, reject the whole edit. */
export function tableTextToColumns(el:El,range:TableRange,delimiter:','|';'|'\t',overwrite=false):Partial<El>|undefined{
  if(!validTableRange(el,range)||range.c1!==range.c2||![',',';','\t'].includes(delimiter))return;
  const shape=tableShape(el)!,cells=el.cells!.map(r=>[...r]);let units=0,changed=false;
  for(let r=range.r1;r<=range.r2;r++){
    const value=el.cells![r][range.c1]??'';if(!validSlideText(value))return;units+=value.length;if(units>2000000)return;
    if(!value)continue;let fields:string[];
    try{const parsed=parseSeparated(value,delimiter,shape.cols-range.c1,1,shape.cols-range.c1);if(parsed.length!==1)return;fields=parsed[0];}catch{return;}
    if(fields.length===1&&fields[0]===value)continue;
    for(let i=0;i<fields.length;i++){
      const c=range.c1+i,existing=el.cells![r][c]??'';
      if(i>0&&!overwrite&&existing!==''&&existing!==fields[i])return;
      while(cells[r].length<=c)cells[r].push('');cells[r][c]=fields[i];
    }changed=true;
  }
  return changed?{cells}:{};
}
/** Paste a bounded, explicitly delimited data rectangle. Unlike normal cell
 * paste, a single-column record list can span rows. No partial edits on errors. */
export function pasteTableData(el:El,row:number,col:number,text:string,format:'csv'|'tsv',transpose=false):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape||!Number.isInteger(row)||!Number.isInteger(col)||row<0||col<0||!validSlideText(text)||text.length>2000000||!['csv','tsv'].includes(format))return;
  let input:string[][];try{input=format==='csv'?parseCsv(text,1000000,4096,4096):parseSeparated(text.replace(/^\uFEFF/,''),'\t',1000000,4096,4096);}catch{return;}
  const rows=input.length,cols=input.reduce((n,r)=>Math.max(n,r.length),0);
  if(!rows||!cols||rows*cols>1000000||!validTableRange(el,{r1:row,c1:col,r2:row+(transpose?cols:rows)-1,c2:col+(transpose?rows:cols)-1}))return;
  const cells=el.cells!.map(r=>[...r]);
  for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
    const ri=row+(transpose?c:r),ci=col+(transpose?r:c);
    while(cells[ri].length<=ci)cells[ri].push('');
    cells[ri][ci]=input[r][c]??'';
  }
  return {cells};
}
/** Copy or move actual cells and their effective appearance. Source data is
 * read exclusively from the pre-edit table so overlapping moves are safe. */
function transferableTableText(el:El,range:TableRange):boolean{
  let units=0;
  for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){
    const value=el.cells![r][c]??'';
    if(!validSlideText(value))return false;
    units+=value.length;if(units>2000000)return false;
  }
  return true;
}
export function transferTableRange(el:El,range:TableRange,row:number,col:number,move=false):Partial<El>|undefined{
  if(!validTableRange(el,range)||!Number.isInteger(row)||!Number.isInteger(col))return;
  const rows=range.r2-range.r1+1,cols=range.c2-range.c1+1;
  if(!validTableRange(el,{r1:row,c1:col,r2:row+rows-1,c2:col+cols-1})||!transferableTableText(el,range))return;
  const cells=el.cells!.map(r=>[...r]),styles={...el.cellStyles};
  const set=(r:number,c:number,value:string)=>{while(cells[r].length<=c)cells[r].push('');cells[r][c]=value;};
  if(move)for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){set(r,c,'');delete styles[r+':'+c];}
  for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
    set(row+r,col+c,el.cells![range.r1+r][range.c1+c]??'');
    const key=(row+r)+':'+(col+c),style=compactTableCellStyle(el,row+r,tableCellStyle(el,range.r1+r,range.c1+c));
    if(style)styles[key]=style;else delete styles[key];
  }
  return {cells,cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Transfer a source rectangle to a separate table, materializing inherited
 * header and border defaults before compacting against the destination. */
export function transferBetweenSlideTables(source:El,dest:El,range:TableRange,row:number,col:number,move=false):{source:Partial<El>;dest:Partial<El>}|undefined{
  if(source===dest||!validTableRange(source,range)||!Number.isInteger(row)||!Number.isInteger(col))return;
  const rows=range.r2-range.r1+1,cols=range.c2-range.c1+1;
  if(!validTableRange(dest,{r1:row,c1:col,r2:row+rows-1,c2:col+cols-1})||!transferableTableText(source,range))return;
  const cells=dest.cells!.map(r=>[...r]),styles={...dest.cellStyles};
  for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
    const sr=range.r1+r,sc=range.c1+c,tr=row+r,tc=col+c,value=source.cells![sr][sc]??'';
    if(!validSlideText(value))return;
    while(cells[tr].length<=tc)cells[tr].push('');
    cells[tr][tc]=value;
    const current=tableCellStyle(source,sr,sc),borders:NonNullable<TableCellStyle['borders']>={};
    for(const side of TABLE_SIDES)borders[side]=tableCellEdge(source,current,side);
    current.borders=borders;
    const next=compactTableCellStyle(dest,tr,current),key=tr+':'+tc;
    if(next)styles[key]=next;else delete styles[key];
  }
  const from=move?{...fillTableRange(source,range,''),...clearTableRangeFormat(source,range)}:{};
  return {source:from,dest:{cells,cellStyles:Object.keys(styles).length?styles:undefined}};
}
/** Swap the table axes but keep the absolute outer box. A former header row
 * becomes a normally formatted first column with its appearance preserved. */
export function transposeSlideTable(el:El):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape)return;
  const {rows,cols}=shape;
  // Refuse a corrupt recovered table before changing the layout or header.
  for(const row of el.cells!)for(const value of row)if(!validSlideText(value))return;
  const cells=Array.from({length:cols},(_,c)=>Array.from({length:rows},(_,r)=>el.cells![r][c]??''));
  const target:El={...el,cells,hdr:false};const styles:Record<string,TableCellStyle>={};
  for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
    if(!el.cellStyles?.[`${r}:${c}`]&&!(el.hdr&&r===0))continue;
    const old=tableCellStyle(el,r,c),style=cleanTableCellStyle(old);
    // The top edge of the source cell becomes its left edge (and so on).
    // Copy direction-dependent properties, preserving explicit zero values.
    const transposed:Record<TableSide,TableSide>={left:'top',top:'left',right:'bottom',bottom:'right'};
    if(old.span)style.span=[old.span[1],old.span[0]];
    if(old.borders){style.borders={};for(const side of TABLE_SIDES){const edge=old.borders[side];if(edge)style.borders[transposed[side]]={...edge};}}
    if(old.padding){style.padding={};for(const side of TABLE_SIDES){const pad=old.padding[side];if(pad!==undefined)style.padding[transposed[side]]=pad;}}
    const compact=compactTableCellStyle(target,c,style);if(compact)styles[`${c}:${r}`]=compact;
  }
  return {cells,hdr:false,rowH:tableShares(el.colW,cols),colW:tableShares(el.rowH,rows),cellStyles:Object.keys(styles).length?styles:undefined};
}
/** Stable sorting of actual rows, dimensions and style records. A heading
 * never moves; empty values follow populated values for either direction. */
export function sortSlideTable(el:El,column:number,direction:'asc'|'desc',kind:'text'|'number',from?:number,to?:number):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape||!Number.isInteger(column)||column<0||column>=shape.cols||!['asc','desc'].includes(direction)||!['text','number'].includes(kind))return;
  const {rows,cols}=shape,first=el.hdr?1:0,cells=el.cells!,collator=new Intl.Collator(undefined,{sensitivity:'base'});
  const start=from??first,end=to??rows-1;
  if(!Number.isInteger(start)||!Number.isInteger(end)||start<first||end>=rows||end<start)return;
  // Compare exact decimal significands rather than rounded binary64 values
  // (e.g. 9007199254740993 vs 9007199254740992, or 1e-400 vs 0).
  type Decimal={sign:number;digits:string;order:number};
  const numberOf=(s:string):Decimal|undefined=>{
    if(s.length>32767)return;
    const m=/^([+-]?)(\d*(?:[.,]\d*)?)(?:[eE]([+-]?\d+))?$/.exec(s);if(!m||!/[0-9]/.test(m[2]))return;
    const exponent=Number(m[3]??0);if(!Number.isSafeInteger(exponent)||Math.abs(exponent)>1000000000)return;
    const [whole,fraction='']=m[2].split(/[.,]/),raw=whole+fraction,digits=raw.replace(/^0+/,'');
    if(!digits)return {sign:0,digits:'',order:0};
    return {sign:m[1]==='-'?-1:1,order:exponent+digits.length-fraction.length,digits:digits.replace(/0+$/,'')};
  };
  const compare=(a:Decimal,b:Decimal)=>{
    if(a.sign!==b.sign)return a.sign-b.sign;if(!a.sign)return 0;
    if(a.order!==b.order)return a.sign*(a.order<b.order?-1:1);
    // Missing decimal places are zero; no exponential-size allocation.
    const n=Math.max(a.digits.length,b.digits.length);
    for(let i=0;i<n;i++){const x=a.digits.charCodeAt(i)||48,y=b.digits.charCodeAt(i)||48;if(x!==y)return a.sign*(x-y);}
    return 0;
  };
  const order=Array.from({length:end-start+1},(_,i)=>i+start);
  const keys=cells.map(row=>{const value=(row[column]??'').trim();return {value,num:kind==='number'?numberOf(value):undefined};});
  order.sort((a,b)=>{const x=keys[a].value,y=keys[b].value;if(!x||!y)return !x&&!y?a-b:!x?1:-1;
    let cmp=0;if(kind==='number'){const nx=keys[a].num,ny=keys[b].num;if(nx===undefined||ny===undefined){if(nx!==ny)return nx===undefined?1:-1;cmp=collator.compare(x,y);}else cmp=compare(nx,ny);}else cmp=collator.compare(x,y);
    return cmp===0?a-b:direction==='asc'?cmp:-cmp;});
  order.unshift(...Array.from({length:start},(_,i)=>i));
  order.push(...Array.from({length:rows-end-1},(_,i)=>end+i+1));
  const shares=tableShares(el.rowH,rows),positions=new Map(order.map((old,index)=>[old,index]));
  return {cells:order.map(r=>Array.from({length:cols},(_,c)=>cells[r][c]??'')),rowH:order.map(r=>shares[r]),...(el.cellStyles?{cellStyles:remapTableCellStyles(el,'row',r=>[positions.get(r)!])}:{})};
}
/** Scaling is planned before mutation (used by slide resize and PPTX groups). */
export function scaleTableCellStyles(el:El,scale:number):Record<string,TableCellStyle>|undefined|null{
  if(!el.cellStyles)return undefined;
  if(!Number.isFinite(scale)||scale<=0)return null;
  const out:Record<string,TableCellStyle>={};
  for(const [key,value] of Object.entries(el.cellStyles)){
    const st=cleanTableCellStyle(value);if(st.size!==undefined){st.size*=scale;if(!validFontSize(st.size))return null;}
    for(const side of TABLE_SIDES){const edge=st.borders?.[side];if(edge){edge.width*=scale;if(!Number.isFinite(edge.width)||edge.width>1584)return null;}
      if(st.padding?.[side]!==undefined){const n=st.padding[side]!*scale;if(!Number.isFinite(n)||n>2147483647/12700)return null;st.padding[side]=n;}}
    out[key]=st;
  }
  return out;
}
/** Dodatnie udziały szerokości/wysokości o sumie 1; uszkodzone proporcje zastępuje równymi. */
export function tableShares(values: number[] | undefined, count: number): number[] {
  if (!Number.isSafeInteger(count)||count<=0||count>4096) return [];
  const equal = () => Array<number>(count).fill(1 / count);
  if (!Array.isArray(values) || values.length !== count || Array.from(values).some(v => !Number.isFinite(v) || v <= 0)) return equal();
  const max = values.reduce((a,b) => Math.max(a,b), 0);
  const scaled = values.map(v => v / max);
  if (scaled.some(v => v === 0)) return equal();
  const sum = scaled.reduce((a,b) => a+b, 0);
  const normalized = scaled.map(v => v / sum);
  return normalized.some(v => v === 0) ? equal() : normalized;
}

/** Równy rozkład w obrębie istniejącej tabeli; położenie, rozmiar i treść pozostają bez zmian. */
export function distributeTable(el: El, axis: 'rows' | 'columns') {
  if (el.type !== 'table' || !el.cells?.length) return;
  const rows = el.cells.length, cols = el.cells.reduce((max,row)=>Math.max(max,row.length),0);
  if (!cols || rows > 4096 || cols > 4096 || rows * cols > 1000000) return;
  const size=axis==='rows'?el.h:el.w,count=axis==='rows'?rows:cols;
  if(!Number.isFinite(size)||size<=0||size/count<=0)return false;
  const shares=tableShares(undefined,count);
  // Preserve all existing cells in old, uneven drafts and make every column visible.
  // Validate absolute geometry before padding any row or changing shares.
  for (const row of el.cells) while (row.length < cols) row.push('');
  if (axis === 'rows') el.rowH = shares;
  else el.colW = shares;
}

export const MAX_NEW_TABLE_ROWS = 20, MAX_NEW_TABLE_COLS = 10;
export function parseTableSize(rowText: string, colText: string): {rows:number; cols:number} | null {
  const size = (text: string, limit: number) => {
    const n = Number(text.trim());
    return /^\d+$/.test(text.trim()) && Number.isInteger(n) && n >= 1 && n <= limit ? n : null;
  };
  const rows = size(rowText, MAX_NEW_TABLE_ROWS), cols = size(colText, MAX_NEW_TABLE_COLS);
  return rows !== null && cols !== null ? {rows,cols} : null;
}

/** Nowa tabela rows×cols (pierwszy wiersz jako nagłówek). */
export function makeTable(rows: number, cols: number, x = 180, y = 150, w = 600): El {
  const cells = Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => (r === 0 ? T('Kolumna {0}', c + 1) : '')));
  return { id: newId(), type: 'table', x, y, w, h: rows * 40, cells, colW: Array(cols).fill(1 / cols), fs: 18, hdr: true, fill: '#2b6cb0', line: '#999999', lineW: 1 };
}

/** Umieszcza nową tabelę na środku slajdu, także w formacie pionowym lub niestandardowym. */
export function tableForSlide(rows: number, cols: number, sw: number, sh: number): El {
  const width = Math.min(600, sw * 0.8), height = Math.min(rows * 40, sh * 0.75);
  const el = makeTable(rows, cols, (sw-width)/2, (sh-height)/2, width);
  el.h = height;
  return el;
}

/** Dodaje/usuwa wiersz lub kolumnę tabeli (na pozycji `at`, domyślnie na końcu). */
export function tableEdit(el: El, op: 'addRow' | 'delRow' | 'addCol' | 'delCol', at?: number) {
  const c = el.cells; if (!c) return;
  // Reject malformed geometry before changing any cell or normalizing ragged rows.
  if(!Number.isFinite(el.w)||!Number.isFinite(el.h)||el.w<=0||el.h<=0)return false;
  // Old drafts may have uneven row lengths: use the longest row, not just the first.
  const rows = c.length, cols = c.reduce((max,row)=>Math.max(max,row.length),0);
  if (!rows || !cols) return;
  const rowOp = op === 'addRow' || op === 'delRow';
  const adding = op === 'addRow' || op === 'addCol';
  const count = rowOp ? rows : cols;
  const index = at ?? (adding ? count : count - 1);
  // Negative or stale indices must not delete an unrelated row/column.
  if (!Number.isInteger(index) || index < 0 || index >= count + (adding ? 1 : 0)) return;
  if (!adding && count <= 1) return;
  if(op==='addRow'&&!Number.isFinite(el.h+el.h/rows))return false;
  if (adding) {
    const nextRows = rows + (rowOp ? 1 : 0), nextCols = cols + (rowOp ? 0 : 1);
    if (nextRows > 4096 || nextCols > 4096 || nextRows * nextCols > 1000000) return false;
  }
  // Plan row dimensions before touching cells; multiplication can underflow
  // even when a recovered table and all its relative shares are positive.
  let rowPlan:{height:number;shares:number[]}|undefined;
  if(rowOp){
    const heights=tableShares(el.rowH,rows).map(v=>el.h*v);
    if(op==='addRow')heights.splice(index,0,el.h/rows);
    else heights.splice(index,1);
    const height=heights.reduce((a,b)=>a+b,0),shares=heights.map(v=>v/height);
    if(!Number.isFinite(height)||height<=0||shares.some(v=>!Number.isFinite(v)||v<=0))return false;
    rowPlan={height,shares};
  }
  // Column edits must not turn a positive column into a zero-width one.
  // Compute normalized shares before modifying or padding any cell.
  let colPlan:number[]|undefined;
  if(!rowOp){
    const widths=tableShares(el.colW,cols);
    if(adding)widths.splice(index,0,1/cols);
    else widths.splice(index,1);
    const sum=widths.reduce((a,b)=>a+b,0);
    const shares=widths.map(v=>v/sum);
    if(shares.some(v=>!Number.isFinite(v)||v<=0||el.w*v<=0||!Number.isFinite(el.w*v)))return false;
    colPlan=shares;
  }
  if (c.some(row=>row.length!==cols)) {
    if (rows>4096 || cols>4096 || rows*cols>1000000) return false;
    for (const row of c) while(row.length<cols) row.push('');
  }
  const old={...el,cells:c.map(row=>[...row])},place=(i:number)=>adding?(i>=index?i+1:i):i===index?undefined:i>index?i-1:i;
  if(el.cellStyles)el.cellStyles=remapTableCellStyles(el,rowOp?'row':'col',i=>{const to=place(i);return to===undefined?[]:[to];});
  if (rowPlan) {
    if (op === 'addRow') c.splice(index, 0, Array(cols).fill(''));
    else c.splice(index, 1);
    el.h=rowPlan.height;el.rowH=rowPlan.shares;
    if(old.cellStyles)el.cellStyles=keepTableSpans(old,'row',place,c,el.cellStyles);
    return;
  }
  if (op === 'addCol') c.forEach(row => row.splice(index, 0, ''));
  else c.forEach(row => row.splice(index, 1));
  el.colW=colPlan!;
  if(old.cellStyles)el.cellStyles=keepTableSpans(old,'col',place,c,el.cellStyles);
}
/** Edit at the exact context-menu cell. Insertion before a heading is not
 * offered because it would silently give the new row header semantics. */
export function editTableAtCell(el:El,row:number,col:number,op:'addRow'|'delRow'|'addCol'|'delCol',before=false):boolean{
  if(!validTableRange(el,{r1:row,r2:row,c1:col,c2:col})||(before&&op==='addRow'&&el.hdr&&row===0))return false;
  const rows=el.cells!.length,cols=el.cells!.reduce((n,r)=>Math.max(n,r.length),0);
  const at=op==='addRow'?row+(before?0:1):op==='addCol'?col+(before?0:1):op==='delRow'?row:col;
  tableEdit(el,op,at);
  return el.cells!.length!==rows||el.cells!.reduce((n,r)=>Math.max(n,r.length),0)!==cols;
}
/** Atomically insert or delete a contiguous number of tracks from a table.
 * Row insertions keep existing absolute row heights; column operations keep
 * the outer width and redistribute proportions, just as single-track edits. */
export function tableEditTracks(el:El,axis:'row'|'col',start:number,count:number,add:boolean):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape||!['row','col'].includes(axis)||!Number.isInteger(start)||!Number.isInteger(count)||count<=0)return;
  const {rows,cols}=shape,n=axis==='row'?rows:cols,total=axis==='row'?el.h:el.w;
  if(!Number.isFinite(total)||total<=0||start<0||start>=(add?n+1:n)||(!add&&(start+count>n||count>=n))||(axis==='row'&&el.hdr&&start===0))return;
  const nextRows=rows+(axis==='row'?(add?count:-count):0),nextCols=cols+(axis==='col'?(add?count:-count):0);
  if(nextRows<1||nextCols<1||nextRows>4096||nextCols>4096||nextRows*nextCols>1000000)return;
  const widths=tableShares(axis==='row'?el.rowH:el.colW,n).map(s=>s*(axis==='row'?total:1));
  if(add)widths.splice(start,0,...Array(count).fill((axis==='row'?total:1)/n));else widths.splice(start,count);
  const sum=widths.reduce((a,b)=>a+b,0),shares=widths.map(v=>v/sum),extent=axis==='row'?sum:total;
  if(!Number.isFinite(sum)||sum<=0||shares.some(v=>!Number.isFinite(v)||v<=0||v*extent<=0||!Number.isFinite(v*extent)))return;
  const cells=el.cells!.map(r=>Array.from({length:cols},(_,i)=>r[i]??''));
  if(axis==='row'){
    if(add)cells.splice(start,0,...Array.from({length:count},()=>Array(cols).fill('')));else cells.splice(start,count);
  }else for(const r of cells){if(add)r.splice(start,0,...Array(count).fill(''));else r.splice(start,count);}
  const place=(i:number)=>add?(i>=start?i+count:i):i>=start&&i<start+count?undefined:i>=start+count?i-count:i;
  const cellStyles=keepTableSpans(el,axis,place,cells,remapTableCellStyles(el,axis,i=>{const to=place(i);return to===undefined?[]:[to];}));
  return axis==='row'?{cells,h:sum,rowH:shares,cellStyles}:{cells,colW:shares,cellStyles};
}
/** Plan a table reorder without modifying the source. Keep cell contents and
 * corresponding physical sizes together; the first row remains the header. */
export function tableReorder(el:El,axis:'row'|'col',from:number,to:number):Partial<El>|undefined {
  const cells=el.cells;
  if(el.type!=='table'||!cells?.length||!Number.isFinite(el.w)||!Number.isFinite(el.h)||el.w<=0||el.h<=0)return;
  const rows=cells.length,cols=cells.reduce((max,row)=>Math.max(max,row.length),0);
  if(!cols||rows>4096||cols>4096||rows*cols>1000000)return;
  const n=axis==='row'?rows:cols;
  if(!Number.isInteger(from)||!Number.isInteger(to)||from<0||to<0||from>=n||to>=n||from===to)return;
  // Do not silently turn a heading into a body row or vice versa.
  if(axis==='row'&&el.hdr&&(from===0||to===0))return;
  const order=Array.from({length:n},(_,i)=>i);
  order.splice(to,0,order.splice(from,1)[0]);
  const shares=tableShares(axis==='row'?el.rowH:el.colW,n),size=axis==='row'?el.h:el.w;
  if(shares.some(s=>!Number.isFinite(s*size)||s*size<=0))return;
  const normalized=cells.map(row=>Array.from({length:cols},(_,i)=>row[i]??''));
  const stylePatch=el.cellStyles?{cellStyles:remapTableCellStyles(el,axis,i=>[order.indexOf(i)])}:{};
  return axis==='row'?{cells:order.map(i=>normalized[i]),rowH:order.map(i=>shares[i]),...stylePatch}:
    {cells:normalized.map(row=>order.map(i=>row[i])),colW:order.map(i=>shares[i]),...stylePatch};
}

/** Apply a validated track permutation, preserving physical sizes and styles. */
function tablePermute(el:El,axis:'row'|'col',order:number[]):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape||!['row','col'].includes(axis)||!Number.isFinite(el.w)||!Number.isFinite(el.h)||el.w<=0||el.h<=0)return;
  const {rows,cols}=shape,n=axis==='row'?rows:cols;if(order.length!==n||new Set(order).size!==n||order.some(i=>!Number.isInteger(i)||i<0||i>=n)||(axis==='row'&&el.hdr&&order[0]!==0))return;
  const share=tableShares(axis==='row'?el.rowH:el.colW,n),size=axis==='row'?el.h:el.w;
  if(share.some(v=>!Number.isFinite(v*size)||v*size<=0))return;
  const cells=el.cells!.map(r=>Array.from({length:cols},(_,i)=>r[i]??'')),places=new Map(order.map((i,j)=>[i,j]));
  const cellStyles=remapTableCellStyles(el,axis,i=>[places.get(i)!]);
  return axis==='row'?{cells:order.map(i=>cells[i]),rowH:order.map(i=>share[i]),cellStyles}:{cells:cells.map(r=>order.map(i=>r[i])),colW:order.map(i=>share[i]),cellStyles};
}
/** Exchange two tracks without moving any tracks in between. */
export function tableSwapTracks(el:El,axis:'row'|'col',a:number,b:number):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape)return;const n=axis==='row'?shape.rows:shape.cols;
  if(!Number.isInteger(a)||!Number.isInteger(b)||a<0||b<0||a>=n||b>=n||a===b)return;
  const order=Array.from({length:n},(_,i)=>i);[order[a],order[b]]=[order[b],order[a]];return tablePermute(el,axis,order);
}
/** Reverse a contiguous track range without sorting or touching other tracks. */
export function tableReverseTracks(el:El,axis:'row'|'col',a:number,b:number):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape)return;const n=axis==='row'?shape.rows:shape.cols;
  if(!Number.isInteger(a)||!Number.isInteger(b)||a<0||b>=n||a>=b)return;
  const order=Array.from({length:n},(_,i)=>i>=a&&i<=b?a+b-i:i);return tablePermute(el,axis,order);
}
/** Remove duplicate keys in a chosen body-row interval, keep the first
 * occurrence and preserve all retained row dimensions and cell styles. */
export function tableRemoveDuplicateRows(el:El,column:number,first:number,last:number):Partial<El>|undefined{
  const shape=tableShape(el);if(!shape||!Number.isFinite(el.h)||el.h<=0)return;const {rows,cols}=shape;
  if(![column,first,last].every(Number.isInteger)||column<0||column>=cols||first<(el.hdr?1:0)||last>=rows||first>last)return;
  // A damaged recovered table must not lose rows based on malformed values.
  if(el.cells!.some(row=>row.some(value=>!validSlideText(value))))return;
  const seen=new Set<string>(),keep:number[]=[];
  for(let i=0;i<rows;i++){
    const key=el.cells![i][column]??'';
    if(i<first||i>last||!seen.has(key)){keep.push(i);if(i>=first&&i<=last)seen.add(key);}
  }
  if(keep.length===rows)return {};
  const old=tableShares(el.rowH,rows),sizes=keep.map(i=>old[i]*el.h),h=sizes.reduce((a,b)=>a+b,0),rowH=sizes.map(v=>v/h);
  if(!Number.isFinite(h)||h<=0||rowH.some(v=>!Number.isFinite(v)||v<=0))return;
  const positions=new Map(keep.map((i,j)=>[i,j]));
  return {h,rowH,cells:keep.map(i=>Array.from({length:cols},(_,c)=>el.cells![i][c]??'')),cellStyles:remapTableCellStyles(el,'row',i=>positions.has(i)?[positions.get(i)!]:[])};
}

/** P15-051–054: edit a single physical table track, preserving other
 * tracks' absolute sizes. Copying a track also copies its data, never aliases
 * the source and never silently promotes or duplicates the header row. */
export function tableTrackChange(el:El,axis:'row'|'col',index:number,change:{size:number}|{duplicate:true}):Partial<El>|undefined {
  const cells=el.cells;
  if(el.type!=='table'||!cells?.length||!Number.isFinite(el.w)||!Number.isFinite(el.h)||el.w<=0||el.h<=0)return;
  if(axis!=='row'&&axis!=='col'||!change||typeof change!=='object'||('duplicate' in change&&change.duplicate!==true))return;
  const rows=cells.length,cols=cells.reduce((max,row)=>Math.max(max,row.length),0);
  if(!cols||rows>4096||cols>4096||rows*cols>1000000)return;
  const count=axis==='row'?rows:cols,total=axis==='row'?el.h:el.w;
  if(!Number.isInteger(index)||index<0||index>=count)return;
  const sizes=tableShares(axis==='row'?el.rowH:el.colW,count).map(v=>v*total);
  if(sizes.some(v=>!Number.isFinite(v)||v<=0))return;
  const duplicate='duplicate' in change;
  if(duplicate){
    if(axis==='row'&&el.hdr&&index===0)return;
    const r=rows+(axis==='row'?1:0),c=cols+(axis==='col'?1:0);
    if(r>4096||c>4096||r*c>1000000)return;
    sizes.splice(index+1,0,sizes[index]);
  }else{
    if(!Number.isFinite(change.size)||change.size<1||change.size>100000||Math.abs(sizes[index]-change.size)<1e-8)return;
    sizes[index]=change.size;
  }
  const next=sizes.reduce((a,b)=>a+b,0),shares=sizes.map(v=>v/next);
  if(!Number.isFinite(next)||next<=0||next>100000||shares.some(v=>!Number.isFinite(v)||v<=0))return;
  const copy=cells.map(row=>Array.from({length:cols},(_,i)=>row[i]??''));
  if(duplicate){
    if(axis==='row')copy.splice(index+1,0,[...copy[index]]);
    else copy.forEach(row=>row.splice(index+1,0,row[index]));
  }
  const stylePatch=duplicate&&el.cellStyles?{cellStyles:remapTableCellStyles(el,axis,i=>i===index?[i,i+1]:[i>index?i+1:i])}:{};
  return axis==='row'?{cells:copy,h:next,rowH:shares,...stylePatch}:{cells:copy,w:next,colW:shares,...stylePatch};
}

/** Imported animation sequences are independent of stacking order. New
 * effects without an explicit order follow all imported effects. */
export function animationElements(els:El[]):El[]{
  const rank=(el:El)=>Number.isFinite(el.animOrder)&&el.animOrder!>=0?el.animOrder!:Infinity;
  return els.filter(el=>el.anim).sort((a,b)=>rank(a)-rank(b));
}
export function recordAnimationOrder(els:El[],ordered:El[]){
  const normal=animationElements(els), members=new Set(normal);
  if(ordered.length!==normal.length||new Set(ordered).size!==ordered.length||ordered.some(el=>!members.has(el)))return;
  if(ordered.some((el,i)=>el!==normal[i]))ordered.forEach((el,i)=>el.animOrder=i);
}
export type MaskTransition='circle'|'diamond'|'plus'|'blinds'|'checker'|'randomBar'|'dissolve'|'wedge'|'wheel';
export type Transition = 'fade' | 'push' | 'zoom' | 'wipe' | 'split' | 'cover' | MaskTransition;
export type PatternOrientation='horizontal'|'vertical';
export type WheelSpokes=1|2|3|4|8;
export type CoverDirection=TransitionDirection|'up-left'|'up-right'|'down-left'|'down-right';
export const validPatternOrientation=(v:unknown):v is PatternOrientation=>v==='horizontal'||v==='vertical';
export const validWheelSpokes=(v:unknown):v is WheelSpokes=>v===1||v===2||v===3||v===4||v===8;
export const validCoverDirection=(v:unknown):v is CoverDirection=>validTransitionDirection(v)||v==='up-left'||v==='up-right'||v==='down-left'||v==='down-right';
export const isPatternTransition=(v:unknown):v is 'blinds'|'checker'|'randomBar'=>v==='blinds'||v==='checker'||v==='randomBar';
export const isMaskTransition=(v:unknown):v is MaskTransition=>v==='circle'||v==='diamond'||v==='plus'||isPatternTransition(v)||v==='dissolve'||v==='wedge'||v==='wheel';
export const COVER_DIRECTIONS:Record<CoverDirection,string>={left:'l',right:'r',up:'u',down:'d','up-left':'lu','up-right':'ru','down-left':'ld','down-right':'rd'};
export const COVER_ODP:Record<CoverDirection,string>={left:'fromRight',right:'fromLeft',up:'fromBottom',down:'fromTop','up-left':'fromBottomRight','up-right':'fromBottomLeft','down-left':'fromTopRight','down-right':'fromTopLeft'};
export const WHEEL_ODP:Record<WheelSpokes,string>={1:'oneBlade',2:'twoBladeVertical',3:'threeBlade',4:'fourBlade',8:'eightBlade'};
export function coverOffset(d:CoverDirection='left'):string{
  const x=d.includes('left')?100:d.includes('right')?-100:0,y=d.includes('up')?100:d.includes('down')?-100:0;
  return `translate(${x}%,${y}%)`;
}
type MaskPoint=[number,number];
// A single even-odd polygon can express several separate paths: each piece
// closes at its own start and uses a retraced zero-width link to the origin.
const maskUnion=(parts:MaskPoint[][]):string=>'polygon(evenodd, '+parts.flatMap(p=>[[0,0] as MaskPoint,...p,p[0],[0,0] as MaskPoint]).map(([x,y])=>`${Number(x.toFixed(3))}% ${Number(y.toFixed(3))}%`).join(',')+')';
const maskRect=(x:number,y:number,w:number,h:number):MaskPoint[]=>[[x,y],[x+w,y],[x+w,y+h],[x,y+h]];
const maskClamp=(n:number)=>Math.max(0,Math.min(1,n));
/** Clip keyframes used by both CSS and browser animation APIs. No random
 * order is derived from slide data, and viewport size cannot increase work. */
export function maskTransitionFrames(t:MaskTransition,axis:PatternOrientation='horizontal',spokes:WheelSpokes=4):string[]{
  if(t==='circle')return ['circle(0% at 50% 50%)','circle(75% at 50% 50%)'];
  if(t==='diamond')return ['polygon(50% 50%,50% 50%,50% 50%,50% 50%)','polygon(50% -50%,150% 50%,50% 150%,-50% 50%)'];
  if(t==='plus'){
    const cross=(p:number)=>{const a=50-50*p,b=50+50*p;return `polygon(${a}% 0,${b}% 0,${b}% ${a}%,100% ${a}%,100% ${b}%,${b}% ${b}%,${b}% 100%,${a}% 100%,${a}% ${b}%,0 ${b}%,0 ${a}%,${a}% ${a}%)`;};
    return [cross(0),cross(1)];
  }
  if(t==='blinds'||t==='randomBar'||t==='checker'||t==='dissolve'){
    const vertical=axis==='vertical',cols=t==='checker'?8:t==='dissolve'?12:vertical?12:1,rows=t==='checker'?6:t==='dissolve'?8:vertical?1:12;
    const w=100/cols,h=100/rows,count=cols*rows;
    // A fixed shuffled ordering gives discrete reveal patterns without flaky
    // tests or making the transition depend on global Math.random state.
    const order=Array.from({length:count},(_,i)=>i);
    let seed=11939;for(let i=count-1;i>0;i--){seed=(Math.imul(seed,1664525)+1013904223)|0;const j=(seed>>>0)%(i+1);[order[i],order[j]]=[order[j],order[i]];}
    const ranks=new Map(order.map((k,i)=>[k,i]));
    const at=(p:number)=>maskUnion(Array.from({length:count},(_,i)=>{
      const x=(i%cols)*w,y=Math.floor(i/cols)*h;
      const parity=(i%cols+Math.floor(i/cols))%2;
      if(t==='randomBar'||t==='dissolve'){
        const step=maskClamp(p*count-(ranks.get(i)??0));
        return t==='dissolve'?maskRect(x+w*(1-step)/2,y+h*(1-step)/2,w*step,h*step):vertical?maskRect(x,y,w*step,h):maskRect(x,y,w,h*step);
      }
      const step=t==='checker'?maskClamp(p*1.6-.6*parity):p;
      return (t==='checker'?!vertical:vertical)?maskRect(x,y,w*step,h):maskRect(x,y,w,h*step);
    }));
    const steps=t==='blinds'?1:t==='checker'?8:t==='dissolve'?16:12;
    return Array.from({length:steps+1},(_,i)=>at(i/steps));
  }
  // Sectors expand from the slide centre. The radius extends beyond every
  // corner; each arc has a fixed number of vertices for interpolation.
  const blades=t==='wedge'?1:validWheelSpokes(spokes)?spokes:4;
  const span=360/blades,segments=Math.ceil(48/blades);
  return Array.from({length:17},(_,i)=>maskUnion(Array.from({length:blades},(_,j)=>{
    const progress=i/16,from=t==='wedge'?-90-180*progress:-90+j*span,arc=progress*span;
    const points=Array.from({length:segments+1},(_,k)=>{
      const angle=(from+arc*k/segments)*Math.PI/180;
      return [50+150*Math.cos(angle),50+150*Math.sin(angle)] as MaskPoint;
    });
    return [[50,50] as MaskPoint,...points];
  })));
}
export type TransitionSpeed='fast'|'med'|'slow';
export type TransitionDirection='left'|'right'|'up'|'down';
export type AnimationDirection='left'|'right'|'top'|'bottom';
export type SplitOrientation='vertical'|'horizontal';
export type SplitDirection='out'|'in';
export const validSplitOrientation=(value:unknown):value is SplitOrientation=>value==='vertical'||value==='horizontal';
export const validSplitDirection=(value:unknown):value is SplitDirection=>value==='out'||value==='in';
/** The doors can move along either axis, revealing the new slide from the
 * centre (out) or both outside edges (in). Same point counts in the reverse
 * polygons let browsers interpolate rather than jump between masks. */
export function splitClipFrames(orientation:SplitOrientation='vertical',direction:SplitDirection='out'):[string,string] {
  if(direction==='out')return [orientation==='horizontal'?'inset(50% 0 50% 0)':'inset(0 50% 0 50%)','inset(0)'];
  if(orientation==='horizontal')return [
    'polygon(0 0,100% 0,100% 0,0 0,0 100%,100% 100%,100% 100%,0 100%)',
    'polygon(0 0,100% 0,100% 50%,0 50%,0 50%,100% 50%,100% 100%,0 100%)',
  ];
  return [
    'polygon(0 0,0 100%,0 100%,0 0,100% 0,100% 100%,100% 100%,100% 0)',
    'polygon(0 0,0 100%,50% 100%,50% 0,50% 0,50% 100%,100% 100%,100% 0)',
  ];
}
export const validTransitionSpeed=(value:unknown):value is TransitionSpeed=>value==='fast'||value==='med'||value==='slow';
export const validTransitionDirection=(value:unknown):value is TransitionDirection=>value==='left'||value==='right'||value==='up'||value==='down';
export const validAnimationDirection=(value:unknown):value is AnimationDirection=>value==='left'||value==='right'||value==='top'||value==='bottom';
export const validAdvanceAfter=(value:unknown):value is number=>typeof value==='number'&&Number.isFinite(value)&&value>=.1&&value<=3600;
export const validAnimationDuration=(value:unknown):value is number=>typeof value==='number'&&Number.isInteger(value)&&value>=50&&value<=60000;
export const transitionDurationMs=(speed?:TransitionSpeed)=>speed==='fast'?300:speed==='slow'?1000:600;
/** Change the click sequence without changing z-order or modifying other slides. */
export function moveAnimationStep(els:El[],target:El,index:number):boolean{
  const ordered=animationElements(els),from=ordered.indexOf(target);
  if(from<0||!Number.isInteger(index)||index<0||index>=ordered.length||index===from)return false;
  ordered.splice(from,1);ordered.splice(index,0,target);
  ordered.forEach((el,i)=>el.animOrder=i);return true;
}
/** Sekcja: kolejne slajdy z tym samym `id`. */
export interface Section { id: string; name: string }
export interface Slide { layout?: string; src?: import('./template').SlideSource; bgImg?: string; /** obraz tła powtarzany jak kafelki: szerokość i wysokość jednego */ bgTile?: [number, number]; /** oryginalna oś czasu i stan, przy którym nadal jest aktualna */ timing?: { xml: string; key: string; groups: Record<string, string> };
  name?: string; bg?: string; els: El[]; notes?: string; transition?: Transition; transitionSpeed?:TransitionSpeed; transitionDirection?:TransitionDirection; zoomDirection?:'in'|'out'; splitOrientation?:SplitOrientation; splitDirection?:SplitDirection; patternOrientation?:PatternOrientation; wheelSpokes?:WheelSpokes; coverDirection?:CoverDirection; advanceAfter?:number; section?: Section; hideMaster?: boolean; hidden?: boolean }
/** `master` – slajd wzorcowy: tło i obiekty widoczne na wszystkich slajdach. */
export interface Deck { w: number; h: number; slides: Slide[]; media: Record<string, string>; master?: Slide; tpl?: import('./template').Template; keep?: Record<string, import('../sheets/xlsx-foreign').ForeignObj>; /** wykresy z pliku ODP w oryginale */ odf?: Record<string, import('./odp-chart').OdfObject> }

/** Znacznik numeru slajdu w tekście. */
export const NUM_FIELD = '‹#›';

export const EMU = 12700;
export const DEF_SIZE = 18;
let counter = 0;
export const newId = () => `e${Date.now().toString(36)}${(counter++).toString(36)}`;

export const newDeck = (): Deck => ({ w: 960, h: 540, slides: [titleSlide()], media: {} });
export const text = (t: string, o: Partial<Run> = {}): Para => ({ runs: [{ t, ...o }] });

/** Tekst wstawiany do nowego slajdu w języku programu. */
export const tl = (t: string): string => (globalThis as { PakerI18n?: { T?: (k: string) => string } }).PakerI18n?.T?.(t) ?? t;

export function titleSlide(): Slide {
  return {
    els: [
      { id: newId(), type: 'text', x: 80, y: 170, w: 800, h: 110, anchor: 'middle', paras: [{ ...text(tl('Tytuł prezentacji'), { size: 54, b: true }), align: 'center' }] },
      { id: newId(), type: 'text', x: 160, y: 300, w: 640, h: 60, anchor: 'top', paras: [{ ...text(tl('Podtytuł'), { size: 28, color: '#666666' }), align: 'center' }] },
    ],
  };
}
export function contentSlide(): Slide {
  return {
    els: [
      { id: newId(), type: 'text', x: 60, y: 30, w: 840, h: 80, anchor: 'middle', paras: [text(tl('Tytuł slajdu'), { size: 40, b: true })] },
      { id: newId(), type: 'text', x: 60, y: 130, w: 840, h: 360, anchor: 'top', paras: [{ ...text(tl('Pierwszy punkt'), { size: 26 }), bullet: true }, { ...text(tl('Drugi punkt'), { size: 26 }), bullet: true }] },
    ],
  };
}
export const blankSlide = (): Slide => ({ els: [] });

/** The built-in layouts use a 960×540 design canvas. Fit a newly created
 * template into the actual slide without stretching or moving existing slides. */
export function fitSlideTemplate(slide: Slide, w: number, h: number): Slide {
  if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) return slide;
  const scale = Math.min(w / 960, h / 540);
  const dx = (w - 960 * scale) / 2, dy = (h - 540 * scale) / 2;
  for (const e of slide.els) {
    e.x = dx + e.x * scale; e.y = dy + e.y * scale;
    e.w *= scale; e.h *= scale;
    if (e.lineW !== undefined) e.lineW *= scale;
    if(e.insets)e.insets={left:e.insets.left*scale,top:e.insets.top*scale,right:e.insets.right*scale,bottom:e.insets.bottom*scale};
    for (const para of e.paras??[]){
      for(const key of ['indentLeft','indentRight','firstLineIndent'] as const)if(para[key]!==undefined)para[key]!*=scale;
      if(para.lineSpacingPt!==undefined)para.lineSpacingPt*=scale;
      if(para.spaceBefore!==undefined)para.spaceBefore*=scale;
      if(para.spaceAfter!==undefined)para.spaceAfter*=scale;
      for(const run of para.runs){run.size=(run.size??DEF_SIZE)*scale;if(run.tracking!==undefined)run.tracking*=scale;}
    }
  }
  return slide;
}

/** Resizes the canvas, fitting content without distorting existing objects. */
export function resizeDeckCanvas(deck: Deck, w: number, h: number): boolean {
  if (![w,h,deck.w,deck.h].every(n=>Number.isFinite(n)&&n>0) || w>4032 || h>4032) return false;
  const scale=Math.min(w/deck.w,h/deck.h);
  const x=(w-deck.w*scale)/2,y=(h-deck.h*scale)/2;
  const els=[...deck.slides,...(deck.master?[deck.master]:[])].flatMap(sl=>sl.els);
  // Preflight every transformed property, including text and outlines, before
  // any mutation. A finite box alone does not guarantee finite styles.
  if (!Number.isFinite(scale) || scale<=0 || els.some(el=>{
    const nx=el.x*scale+x,ny=el.y*scale+y,nw=el.w*scale,nh=el.h*scale;
    return ![nx,ny,nw,nh,nx+nw,ny+nh].every(Number.isFinite)||nw<0||nh<0||
      (el.lineW!==undefined&&(!Number.isFinite(el.lineW*scale)||el.lineW<0))||
      ((el.fs!==undefined||el.type==='table')&&!validFontSize((el.fs??DEF_SIZE)*scale))||
      scaleTableCellStyles(el,scale)===null||
      (el.insets!==undefined&&!validTextInsets({left:el.insets.left*scale,top:el.insets.top*scale,right:el.insets.right*scale,bottom:el.insets.bottom*scale}))||
      (el.paras??[]).some(p=>p.runs.some(run=>!validFontSize((run.size??DEF_SIZE)*scale)||(run.tracking!==undefined&&!validTracking(run.tracking*scale)))||(['indentLeft','indentRight','firstLineIndent'] as const).some(k=>p[k]!==undefined&&!validIndent(p[k]!*scale))||(p.lineSpacingPt!==undefined&&!validFixedLineSpacing(p.lineSpacingPt*scale))||(p.spaceBefore!==undefined&&!validParagraphSpace(p.spaceBefore*scale))||(p.spaceAfter!==undefined&&!validParagraphSpace(p.spaceAfter*scale)));
  })) return false;
  for(const el of els){
    el.x=el.x*scale+x;el.y=el.y*scale+y;el.w*=scale;el.h*=scale;
    if(el.lineW!==undefined)el.lineW*=scale;
    if(el.fitH!==undefined)el.fitH*=scale;
    if(el.shadow)el.shadow={...el.shadow,dx:el.shadow.dx*scale,dy:el.shadow.dy*scale,blur:el.shadow.blur*scale};
    if(el.fs!==undefined||el.type==='table')el.fs=(el.fs??DEF_SIZE)*scale;
    if(el.cellStyles)el.cellStyles=scaleTableCellStyles(el,scale)??undefined;
    if(el.insets)el.insets={left:el.insets.left*scale,top:el.insets.top*scale,right:el.insets.right*scale,bottom:el.insets.bottom*scale};
    for(const para of el.paras??[]){for(const key of ['indentLeft','indentRight','firstLineIndent'] as const)if(para[key]!==undefined)para[key]!*=scale;if(para.lineSpacingPt!==undefined)para.lineSpacingPt*=scale;if(para.spaceBefore!==undefined)para.spaceBefore*=scale;if(para.spaceAfter!==undefined)para.spaceAfter*=scale;for(const run of para.runs){run.size=(run.size??DEF_SIZE)*scale;if(run.tracking!==undefined)run.tracking*=scale;}}
  }
  deck.w=w;deck.h=h;return true;
}

/** Aspect lock keeps the opposite edge/corner stationary and supports all eight handles. */
export function resizeImageBox(original:{x:number;y:number;w:number;h:number}, handle:string, dx:number, dy:number) {
  const {x,y,w,h}=original;
  if (![x,y,w,h,dx,dy].every(Number.isFinite)||w<=0||h<=0) return null;
  if(!/^(?:n|ne|e|se|s|sw|w|nw)$/.test(handle))return null;
  const horizontal=handle.includes('e')||handle.includes('w'),vertical=handle.includes('n')||handle.includes('s');
  if(!horizontal&&!vertical)return null;
  const sx=horizontal?1+(handle.includes('w')?-dx:dx)/w:1;
  const sy=vertical?1+(handle.includes('n')?-dy:dy)/h:1;
  const desired=horizontal&&vertical?(Math.abs(sx-1)>=Math.abs(sy-1)?sx:sy):horizontal?sx:sy;
  const scale=Math.max(20/w,20/h,desired);
  const nw=w*scale,nh=h*scale;
  const result={x:handle.includes('w')?x+w-nw:!horizontal?x+(w-nw)/2:x,
    y:handle.includes('n')?y+h-nh:!vertical?y+(h-nh)/2:y,w:nw,h:nh};
  if(![result.x,result.y,nw,nh,result.x+nw,result.y+nh].every(Number.isFinite)||nw<=0||nh<=0)return null;
  return result;
}

/** Obraz w tle z pliku, dopóki ktoś nie zmieni koloru tła. */
export const slideBackdrop = (deck: Deck, s: Slide): string | undefined => (s.bgImg && s.bg === s.src?.bg ? deck.media[s.bgImg] : undefined);
export const slideBg = (deck: Deck, s: Slide): string => s.bg || deck.master?.bg || '#ffffff';

/** Zakłada nową sekcję od slajdu `at` do końca dotychczasowej. */
export function addSection(deck: Deck, at: number, name: string): Section {
  if (!Number.isInteger(at) || at < 0 || at >= deck.slides.length) throw new RangeError('Niepoprawny indeks slajdu.');
  const sec = { id: newId(), name }, old = deck.slides[at]?.section?.id;
  for (let i = at; i < deck.slides.length && deck.slides[i].section?.id === old; i++) deck.slides[i].section = sec;
  return sec;
}
export function renameSection(deck: Deck, id: string, name: string) {
  for (const s of deck.slides) if (s.section?.id === id) s.section = { id, name };
}
/** Usuwa sekcję; jej slajdy przechodzą do poprzedniej. */
export function removeSection(deck: Deck, id: string) {
  const first = deck.slides.findIndex((s) => s.section?.id === id);
  if (first < 0) return;
  const prev = first > 0 ? deck.slides[first - 1].section : undefined;
  for (const s of deck.slides) if (s.section?.id === id) { if (prev) s.section = prev; else delete s.section; }
}
/** Kolejne grupy slajdów należących do tej samej sekcji. */
export function sectionRuns(deck: Deck): { section?: Section; from: number; to: number }[] {
  const out: { section?: Section; from: number; to: number }[] = [];
  deck.slides.forEach((s, i) => {
    const last = out[out.length - 1];
    if (last && last.section?.id === s.section?.id) last.to = i + 1; else out.push({ section: s.section, from: i, to: i + 1 });
  });
  return out;
}
/** Przesuwa całą sekcję przed poprzednią (-1) lub za następną (+1). Zwraca nowy indeks jej pierwszego slajdu. */
export function moveSection(deck: Deck, id: string, dir: 1 | -1): number {
  const runs = sectionRuns(deck);
  const i = runs.findIndex((r) => r.section?.id === id), j = i + dir;
  if (i < 0 || j < 0 || j >= runs.length) return runs[i]?.from ?? 0;
  const groups = runs.map((r) => deck.slides.slice(r.from, r.to));
  [groups[i], groups[j]] = [groups[j], groups[i]];
  deck.slides = groups.flat();
  return deck.slides.findIndex((s) => s.section?.id === id);
}

/** Keep a newly grouped selection contiguous in the slide's stacking order.
 * PPTX and ODP groups occupy one layer, so place the group at the layer
 * of its frontmost selected member without reordering its own members. */
export function groupSlideElements(slide: Slide, selected: El[]): string | undefined {
  const members = new Set(selected);
  const old = slide.els;
  // A group is a single stacking unit. A stale/partial selection must
  // not tear an existing group apart when combined with other objects.
  const pickedGroups = new Set(old.filter(el => members.has(el) && el.grp).map(el => el.grp!));
  const grouped = old.filter(el => members.has(el) || (el.grp !== undefined && pickedGroups.has(el.grp)));
  for (const el of grouped) members.add(el);
  if (grouped.length && grouped[0].grp && grouped.every(el => el.grp === grouped[0].grp)) return undefined;
  if (grouped.length < 2) return undefined;
  const sequence=animationElements(old);
  const front = old.lastIndexOf(grouped[grouped.length - 1]);
  const group = 'g' + newId();
  for (const el of grouped) el.grp = group;
  slide.els = [...old.slice(0, front).filter(el => !members.has(el)), ...grouped, ...old.slice(front+1)];
  recordAnimationOrder(slide.els,sequence);
  return group;
}

/** Selected groups are indivisible layout units. */
export function slideLayoutUnits(els:El[]):El[][] {
  const groups=new Map<string,El[]>(), units:El[][]=[];
  for(const el of els){
    if(!el.grp){units.push([el]);continue;}
    let group=groups.get(el.grp);
    if(!group){group=[];groups.set(el.grp,group);units.push(group);}
    group.push(el);
  }
  return units;
}

/** Step selected objects by one stacking layer, treating each group as one layer.
 * Legacy drafts with separated group members use their frontmost member's layer
 * when moved, matching the layer assigned when a group is created. */
export function moveSlideLayer(slide: Slide, selectedIds: readonly string[], dir: -1 | 1): boolean {
  if(dir!==-1&&dir!==1)return false;
  const selected = new Set(selectedIds);
  if (!selected.size) return false;
  const order = new Map(slide.els.map((el, i) => [el, i]));
  const units = slideLayoutUnits(slide.els)
    .sort((a,b) => order.get(a[a.length - 1])! - order.get(b[b.length - 1])!)
    .map(els => ({els, picked: els.some(el => selected.has(el.id))}));
  let moved = false;
  for (let i = dir > 0 ? units.length - 2 : 1; i >= 0 && i < units.length; i -= dir) {
    if (units[i].picked && !units[i + dir].picked) {
      [units[i], units[i + dir]] = [units[i + dir], units[i]];
      moved = true;
    }
  }
  if (moved){const sequence=animationElements(slide.els);slide.els=units.flatMap(unit=>unit.els);recordAnimationOrder(slide.els,sequence);}
  return moved;
}

/** Axis-aligned extent of the rendered rotated box, using the same centre as
 * the stage transform. Lines and tables/charts retain their ordinary boxes. */
export function slideVisualBounds(el:El):{x1:number;y1:number;x2:number;y2:number}|undefined {
  const {x,y,w,h}=el;
  if(w<0||h<0||![x,y,w,h,x+w,y+h].every(Number.isFinite))return;
  if(!canRotate(el.type)||!validRotation(el.rotation)||el.rotation===0)return {x1:x,y1:y,x2:x+w,y2:y+h};
  const angle=el.rotation*Math.PI/180,c=Math.abs(Math.cos(angle)),q=Math.abs(Math.sin(angle));
  const dx=w/2*c+h/2*q,dy=w/2*q+h/2*c,cx=x+w/2,cy=y+h/2;
  const box={x1:cx-dx,y1:cy-dy,x2:cx+dx,y2:cy+dy};
  return Object.values(box).every(Number.isFinite)?box:undefined;
}
/** Keep a copied rotated selection inside a destination canvas whenever all
 * members fit, using a common offset so relative positions never change. */
export function slideDuplicateOffset(els:El[],width:number,height:number):{dx:number;dy:number}|undefined{
  if(!els.length||![width,height].every(n=>Number.isFinite(n)&&n>0))return;
  const bounds=els.map(slideVisualBounds);if(bounds.some(b=>!b))return;
  const b=bounds as NonNullable<ReturnType<typeof slideVisualBounds>>[];
  let minX=Infinity,minY=Infinity,maxX=-Infinity,maxY=-Infinity;
  for(const a of b){minX=Math.min(minX,a.x1);minY=Math.min(minY,a.y1);maxX=Math.max(maxX,a.x2);maxY=Math.max(maxY,a.y2);}
  const delta=(lo:number,hi:number,extent:number)=>hi-lo<=extent?Math.max(-lo,Math.min(20,extent-hi)):20;
  const dx=delta(minX,maxX,width),dy=delta(minY,maxY,height);
  if(!Number.isFinite(dx)||!Number.isFinite(dy)||els.some(e=>!slideVisualBounds({...e,x:e.x+dx,y:e.y+dy})))return;
  return {dx,dy};
}
/** Distribute group bounding boxes, not the individual shapes inside them. */
export function distributeSlideElements(units:El[][], axis:'h'|'v') {
  if(units.length<3)return;
  const k=axis==='h'?'x':'y',sz=axis==='h'?'w':'h';
  // Reject malformed individual geometry even when another group member
  // would otherwise conceal it in the group's bounding box.
  const allBounds=new Map<El,NonNullable<ReturnType<typeof slideVisualBounds>>>();
  for(const unit of units){
    if(!unit.length)return;
    for(const e of unit){const b=slideVisualBounds(e);if(!b)return;allBounds.set(e,b);}
  }
  const boxes=units.map(els=>{
    let lo=Infinity,hi=-Infinity;
    for(const e of els){const b=allBounds.get(e)!;lo=Math.min(lo,axis==='h'?b.x1:b.y1);hi=Math.max(hi,axis==='h'?b.x2:b.y2);}
    return {els,lo,hi};
  }).sort((a,b)=>a.lo-b.lo);
  if(boxes.some(b=>!Number.isFinite(b.lo)||!Number.isFinite(b.hi)||b.hi<b.lo))return;
  const first=boxes[0].lo,last=boxes.reduce((hi,b)=>Math.max(hi,b.hi),-Infinity);
  const gap=(last-first-boxes.reduce((sum,b)=>sum+b.hi-b.lo,0))/(boxes.length-1);
  // A wide overlapping object can extend beyond the last object by left edge.
  // Keep the entire selection's actual outer bounds, not that object's right edge.
  let pos=first;
  const moves=boxes.map((b,i)=>{
    const target=i===boxes.length-1?last-(b.hi-b.lo):pos;
    pos+=b.hi-b.lo+gap;
    return {b,target};
  });
  const tolerance=1e-8*Math.max(1,last-first);
  // Some overlapping distributions cannot preserve both bounds and equal spacing.
  // Refuse an impossible arrangement instead of moving a shape outside the selection.
  if(moves.some(({b,target})=>!Number.isFinite(target)||target<first-tolerance||target+b.hi-b.lo>last+tolerance))return;
  const changes=moves.flatMap(({b,target})=>b.els.map(e=>({e,value:e[k]+(target-b.lo)})));
  if(changes.some(({e,value})=>!Number.isFinite(value)||!Number.isFinite(value+e[sz])||!slideVisualBounds({...e,[k]:value})))return;
  for(const {e,value} of changes)e[k]=value;
}

/** Treat a selected group as one object when aligning, preserving its internal offsets. */
export function alignSlideElements(els: El[], mode:'l'|'c'|'r'|'t'|'m'|'b', sw:number, sh:number) {
  if(!els.length||new Set(els).size!==els.length||!['l','c','r','t','m','b'].includes(mode))return;
  const allBounds=new Map<El,NonNullable<ReturnType<typeof slideVisualBounds>>>();
  for(const e of els){const b=slideVisualBounds(e);if(!b)return;allBounds.set(e,b);}
  const units=slideLayoutUnits(els);
  if(units.length===1&&(!Number.isFinite(sw)||!Number.isFinite(sh)||sw<=0||sh<=0))return;
  const bounds=(items:El[])=>items.reduce((b,e)=>{const a=allBounds.get(e)!;return {x1:Math.min(b.x1,a.x1),y1:Math.min(b.y1,a.y1),x2:Math.max(b.x2,a.x2),y2:Math.max(b.y2,a.y2)};},{x1:Infinity,y1:Infinity,x2:-Infinity,y2:-Infinity});
  const outer=units.length>1?bounds(els):{x1:0,y1:0,x2:sw,y2:sh};
  const moves=units.map(unit=>{
    const b=bounds(unit);let dx=0,dy=0;
    if(mode==='l')dx=outer.x1-b.x1;
    else if(mode==='r')dx=outer.x2-b.x2;
    else if(mode==='c')dx=(outer.x1+outer.x2-b.x2-b.x1)/2;
    else if(mode==='t')dy=outer.y1-b.y1;
    else if(mode==='b')dy=outer.y2-b.y2;
    else dy=(outer.y1+outer.y2-b.y2-b.y1)/2;
    return {unit,dx,dy};
  });
  // Reject the whole operation before changing any object if alignment would
  // overflow (including an imported invalid object or canvas).
  if(moves.some(({unit,dx,dy})=>!Number.isFinite(dx)||!Number.isFinite(dy)||
    unit.some(e=>!slideVisualBounds({...e,x:e.x+dx,y:e.y+dy}))))return;
  for(const {unit,dx,dy} of moves)for(const e of unit){e.x+=dx;e.y+=dy;}
}

export const plain = (el: El): string => (el.paras ?? []).map((p) => p.runs.map((r) => r.t).join('')).join('\n');

export function sectionSlide(): Slide {
  return { els: [
    { id: newId(), type: 'text', x: 80, y: 190, w: 800, h: 100, anchor: 'middle', paras: [{ ...text(tl('Nowa sekcja'), { size: 60, b: true }), align: 'left' }] },
    { id: newId(), type: 'rect', x: 80, y: 300, w: 160, h: 6, fill: '#2b6cb0', paras: [{ runs: [{ t: '', size: 12 }] }] },
  ] };
}
export function twoColSlide(): Slide {
  const col = (x: number, h: string) => ({ id: newId(), type: 'text' as const, x, y: 130, w: 400, h: 360, anchor: 'top' as const, paras: [{ ...text(h, { size: 26 }), bullet: true }, { ...text(tl('Kolejny punkt'), { size: 26 }), bullet: true }] });
  return { els: [
    { id: newId(), type: 'text', x: 60, y: 30, w: 840, h: 80, anchor: 'middle', paras: [text(tl('Tytuł slajdu'), { size: 40, b: true })] },
    col(60, tl('Lewa kolumna')), col(500, tl('Prawa kolumna')),
  ] };
}
export function pictureSlide(): Slide {
  return { els: [
    { id: newId(), type: 'text', x: 60, y: 30, w: 840, h: 80, anchor: 'middle', paras: [text(tl('Tytuł slajdu'), { size: 40, b: true })] },
    { id: newId(), type: 'rect', x: 60, y: 130, w: 520, h: 360, fill: '#e2e8f0', anchor: 'middle', paras: [{ runs: [{ t: tl('Tu wstaw obraz'), size: 22, color: '#718096' }], align: 'center' }] },
    { id: newId(), type: 'text', x: 610, y: 130, w: 290, h: 360, anchor: 'top', paras: [{ ...text(tl('Opis obrazu'), { size: 24 }), bullet: true }] },
  ] };
}

export interface Theme { id: string; name: string; bg: string; title: string; text: string; accent: string }
export const THEMES: Theme[] = [
  { id: 'light', name: 'Jasny', bg: '#ffffff', title: '#1a202c', text: '#2d3748', accent: '#2b6cb0' },
  { id: 'dark', name: 'Ciemny', bg: '#1a202c', title: '#ffffff', text: '#e2e8f0', accent: '#63b3ed' },
  { id: 'navy', name: 'Granat', bg: '#0b2545', title: '#ffffff', text: '#dbe7f5', accent: '#f6ad55' },
  { id: 'forest', name: 'Zieleń', bg: '#f0f7f1', title: '#1b4332', text: '#2d3b33', accent: '#2f855a' },
  { id: 'warm', name: 'Ciepły', bg: '#fff8ee', title: '#7b341e', text: '#4a3728', accent: '#dd6b20' },
  { id: 'mono', name: 'Mono', bg: '#f5f5f5', title: '#111111', text: '#333333', accent: '#555555' },
];

/** Stosuje motyw do całej prezentacji: tło, kolory tytułów i tekstu, kolory wypełnień ozdobnych. */
export function applyTheme(deck: Deck, t: Theme) {
  for (const s of deck.master ? [...deck.slides, deck.master] : deck.slides) {
    s.bg = t.bg;
    s.els.forEach((e) => {
      if (e.type === 'image') return;
      if (e.type === 'text') {
        // A text box can contain both a heading and ordinary body paragraphs.
        for (const p of e.paras ?? []) {
          const big = p.runs.some(r => (r.size ?? DEF_SIZE) >= 36);
          for (const r of p.runs) r.color = big ? t.title : t.text;
        }
      } else {
        if (e.fill && e.fill.toLowerCase() !== '#e2e8f0') e.fill = t.accent;
        // Shape labels must remain readable after their fill changes with the theme.
        const fill=e.fill&&colorToHex(e.fill);
        const labelColor=fill?tableHeaderText(e.fill):t.text;
        if(e.type!=='chart'&&e.type!=='table')
          for(const p of e.paras??[])for(const r of p.runs)r.color=labelColor;
      }
    });
  }
}






