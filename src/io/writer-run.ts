// Native typography for Writer only; keep the shared util.ts API unchanged.
import { esc, quoteFontFamily, sizeToPt, type RunProps as BaseRunProps } from './util';

export const UNDERLINE_KINDS = ['single','double','dotted','dash','wave'] as const;
export type UnderlineKind = typeof UNDERLINE_KINDS[number];
export const EMPHASIS_KINDS = ['dot','comma','circle','underDot'] as const;
export type EmphasisKind = typeof EMPHASIS_KINDS[number];
export type Kerning = number|'off'; // minimum point size, or explicitly off
export interface CharacterProps {
  caps?: 'all'|'small'; spacing?: number; language?: string; emphasis?: EmphasisKind;
  scale?: number; kerning?: Kerning;
}
export interface RunProps extends BaseRunProps, CharacterProps {
  underlineKind?: UnderlineKind; underlineColor?: string; doubleStrike?: boolean;
}
export const safeUnderline = (v:unknown):UnderlineKind|undefined => typeof v==='string' && (UNDERLINE_KINDS as readonly string[]).includes(v) ? v as UnderlineKind : undefined;
export const safeEmphasis = (v:unknown):EmphasisKind|undefined => typeof v==='string' && (EMPHASIS_KINDS as readonly string[]).includes(v) ? v as EmphasisKind : undefined;
export const safeUnderlineInk = (v:unknown):string|undefined => typeof v==='string' && /^#[0-9a-f]{6}$/i.test(v) ? v.toLowerCase() : undefined;
export const safeCaps = (v:unknown):CharacterProps['caps'] => v==='all'||v==='small'?v:undefined;
function numeric(v:unknown, min:number, max:number):number|undefined {
  if(typeof v!=='number' && !(typeof v==='string' && /^-?(?:\d+(?:\.\d+)?|\.\d+)$/.test(v)))return;
  const n=Number(v); if(Number.isFinite(n)&&n>=min&&n<=max)return Object.is(n,-0)?0:n;
}
export const safeSpacing = (v:unknown)=>numeric(v,-1584,1584);
export const safeScale = (v:unknown)=>numeric(v,1,600);
export const safeKerning = (v:unknown):Kerning|undefined=>v==='off'?'off':numeric(v,0,1638.5);
export function safeLanguage(v:unknown):string|undefined {
  if(typeof v!=='string'||v.length>63||! /^[A-Za-z]{2,8}(?:-[A-Za-z0-9]{1,8}){0,7}$/.test(v))return;
  try{return Intl.getCanonicalLocales(v)[0];}catch{return;}
}
export const CHAR_KEYS = ['caps','spacing','language','emphasis','scale','kerning'] as const;
export function characterProps(attrs:Record<string,unknown>):CharacterProps {
  return {caps:safeCaps(attrs.caps),spacing:safeSpacing(attrs.spacing),language:safeLanguage(attrs.language),emphasis:safeEmphasis(attrs.emphasis),scale:safeScale(attrs.scale),kerning:safeKerning(attrs.kerning)};
}
export function characterHtml(attrs:Record<string,unknown>,fontSize?:string):Record<string,string> {
  const p=characterProps(attrs), result:Record<string,string>={}, css:string[]=[];
  for(const key of CHAR_KEYS){const value=p[key];if(value!==undefined)result[`data-paker-char-${key}`]=String(value);}
  if(!Object.keys(result).length)return {};
  result['data-paker-char']='1';
  if(p.caps==='all')css.push('text-transform:uppercase');
  else if(p.caps==='small')css.push('font-variant-caps:small-caps');
  if(p.spacing!==undefined)css.push(`letter-spacing:${p.spacing}pt`);
  if(p.language)result.lang=p.language;
  if(p.emphasis){css.push(`text-emphasis-style:${p.emphasis==='circle'?'open circle':p.emphasis==='comma'?'filled sesame':'filled dot'}`,`text-emphasis-position:${p.emphasis==='underDot'?'under right':'over right'}`);}
  if(p.scale!==undefined)css.push(`font-stretch:${p.scale}%`);
  if(p.kerning!==undefined)css.push(`font-kerning:${p.kerning==='off'||p.kerning>(sizeToPt(fontSize)??11)?'none':'normal'}`);
  if(css.length)result.style=css.join(';');
  return result;
}
export function underlineHtml(kind:unknown,ink:unknown):Record<string,string> {
  const k=safeUnderline(kind),color=safeUnderlineInk(ink),out:Record<string,string>={},css:string[]=[];
  if(k&&k!=='single'){out['data-paker-underline']=k;css.push('text-decoration-style:'+(k==='dash'?'dashed':k==='wave'?'wavy':k));}
  if(color){out['data-paker-underline-color']=color;css.push('text-decoration-color:'+color);}
  if(css.length)out.style=css.join(';');
  return out;
}
const attrsHtml=(attrs:Record<string,string>)=>Object.entries(attrs).map(([k,v])=>` ${k}="${esc(v)}"`).join('');
export function runHtml(text:string,p:RunProps):string{return styledRunHtml(esc(text),p);}
// Do not introduce wrappers for default formatting: ordinary HTML output remains stable.
export function styledRunHtml(markup:string,p:RunProps):string {
  let h=markup;
  if(p.b)h=`<strong>${h}</strong>`;
  if(p.i)h=`<em>${h}</em>`;
  if(p.u)h=`<u${attrsHtml(underlineHtml(p.underlineKind,p.underlineColor))}>${h}</u>`;
  if(p.s||p.doubleStrike)h=p.doubleStrike?`<s data-paker-double-strike="1" style="text-decoration-style:double">${h}</s>`:`<s>${h}</s>`;
  if(p.sup)h=`<sup>${h}</sup>`;
  if(p.sub)h=`<sub>${h}</sub>`;
  const css:string[]=[];
  if(p.color)css.push(`color:${p.color}`);
  if(p.size)css.push(`font-size:${p.size}`);
  if(p.font)css.push(`font-family:${quoteFontFamily(p.font)}`);
  if(css.length)h=`<span style="${esc(css.join(';'))}">${h}</span>`;
  const fmt=characterHtml({...p},p.size);
  if(Object.keys(fmt).length)h=`<span${attrsHtml(fmt)}>${h}</span>`;
  if(p.bg)h=`<mark data-color="${esc(p.bg)}" style="background-color:${esc(p.bg)}">${h}</mark>`;
  return h;
}
