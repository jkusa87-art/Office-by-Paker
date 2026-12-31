import { colorToHex } from '../io/util';

/** Native Writer fills and borders store opaque RGB values only. A pasted
 * transparent/translucent CSS fill is not an opaque black or RGB color. */
export function opaqueCssColor(raw:string|null|undefined):string|null{
 if(!raw)return null;
 const color=raw.trim();
 const m=/^(?:rgba?|hsla?)\(([^()]*)\)$/i.exec(color);
 if(m){
  const body=m[1].trim();
  const alpha=body.includes(',')?body.split(',')[3]?.trim():body.split('/')[1]?.trim();
  if(alpha!==undefined){
   if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?%?$/i.test(alpha))return null;
   const n=parseFloat(alpha);if(!Number.isFinite(n)||(alpha.endsWith('%')?n<100:n<1))return null;
  }
 }
 // Opaque eight-digit/single-alpha shorthand hex is representable as RGB.
 const long=/^#([0-9a-f]{6})([0-9a-f]{2})$/i.exec(color);
 if(long)return long[2].toLowerCase()==='ff'?long[1].toUpperCase():null;
 const short=/^#([0-9a-f])([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(color);
 if(short)return short[4].toLowerCase()==='f'?(short[1]+short[1]+short[2]+short[2]+short[3]+short[3]).toUpperCase():null;
 return colorToHex(color);
}
