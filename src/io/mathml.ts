import {parseEq, type Eq} from '../writer/equation';
import {escapeXml} from './util';

export const MATHML='http://www.w3.org/1998/Math/MathML';
const ANNOTATION='application/x-paker-equation';
const tag=(name:string,body:string)=>`<math:${name}>${body}</math:${name}>`;
const operator=(s:string)=>tag('mo',escapeXml(s));
const row=(parts:Eq[])=>tag('mrow',parts.map(presentation).join(''));
function presentation(x:Eq):string {
  switch(x.k){
    case 'seq':return row(x.c);
    case 'grp':return tag('mrow',operator('(')+x.c.map(presentation).join('')+operator(')'));
    case 't':return /^[\p{L}\p{M}]+$/u.test(x.s)?tag('mi',escapeXml(x.s)):
      /^[\d.,]+$/.test(x.s)?tag('mn',escapeXml(x.s)):
      /^\S+$/u.test(x.s)?operator(x.s):tag('mtext',escapeXml(x.s));
    case 'f':return tag('mfrac',presentation(x.n)+presentation(x.d));
    case 'sup':return x.b.k==='sub'?tag('msubsup',presentation(x.b.b)+presentation(x.b.e)+presentation(x.e)):tag('msup',presentation(x.b)+presentation(x.e));
    case 'sub':return x.b.k==='sup'?tag('msubsup',presentation(x.b.b)+presentation(x.e)+presentation(x.b.e)):tag('msub',presentation(x.b)+presentation(x.e));
    case 'rad':return x.degree?tag('mroot',row(x.c)+row(x.degree)):tag('msqrt',row(x.c));
    case 'pre':return tag('mmultiscripts',row(x.base)+'<math:mprescripts/>'+row(x.sub)+row(x.sup));
    case 'acc':return `<math:mover accent="true">${row(x.base)}${operator(x.mark)}</math:mover>`;
    case 'bar':return x.bottom?`<math:munder accentunder="true">${row(x.base)}${operator('¯')}</math:munder>`:
      `<math:mover accent="true">${row(x.base)}${operator('¯')}</math:mover>`;
  }
}

/** Standard presentation MathML plus an ignorable source annotation. */
export function mathmlDocument(src:string):string {
  return `<?xml version="1.0" encoding="UTF-8"?><math:math xmlns:math="${MATHML}"><math:semantics>${presentation(parseEq(src))}<math:annotation encoding="${ANNOTATION}">${escapeXml(src)}</math:annotation></math:semantics></math:math>`;
}

/** Recover a linear editable expression from trusted package-local MathML.
 * Unsupported containers are flattened without silently concatenating rows. */
export function mathmlToLinear(math:Element):string|null {
  if(math.namespaceURI!==MATHML||math.localName!=='math')return null;
  let inspected=0;
  const convert=(e:Element,depth=0):string=>{
    if(++inspected>8192||depth>64)throw new Error('Zbyt złożone równanie MathML.');
    if(e.namespaceURI!==MATHML)return '';
    const c=Array.from(e.children).filter(n=>n.namespaceURI===MATHML);
    const one=(i:number)=>c[i]?convert(c[i],depth+1):'';
    const seq=()=>c.map(n=>convert(n,depth+1)).filter(Boolean).join(' ');
    const g=(v:string)=>`(${v})`;
    switch(e.localName){
      case 'semantics': {
        const annotation=c.find(n=>n.localName==='annotation'&&n.getAttribute('encoding')===ANNOTATION);
        const source=annotation?.textContent;
        if(source!=null&&source.length<=4096)return source;
        const body=c.find(n=>n.localName!=='annotation'&&n.localName!=='annotation-xml');
        return body?convert(body,depth+1):'';
      }
      case 'mi':case 'mn':case 'mo':case 'mtext':return e.textContent??'';
      case 'annotation':case 'annotation-xml':case 'mprescripts':case 'none':return '';
      case 'mfrac':return g(one(0))+'/'+g(one(1));
      case 'msup':return g(one(0))+'^'+g(one(1));
      case 'msub':return g(one(0))+'_'+g(one(1));
      case 'msubsup':return g(one(0))+'_'+g(one(1))+'^'+g(one(2));
      case 'msqrt':return 'sqrt('+seq()+')';
      case 'mroot':return 'root('+one(1)+';'+one(0)+')';
      case 'mover':case 'munder':{
        const base=one(0),mark=one(1);
        if(mark==='¯'||mark==='‾'||mark==='\u0305')return (e.localName==='munder'?'underbar':'bar')+'('+base+')';
        if(e.localName==='mover'&&e.getAttribute('accent')==='true'&&Array.from(mark).length===1)
          return 'acc('+mark.codePointAt(0)!.toString(16).toUpperCase().padStart(4,'0')+';'+base+')';
        return g(base)+(e.localName==='munder'?'_':'^')+g(mark);
      }
      case 'mmultiscripts': {
        const pre=c.findIndex(n=>n.localName==='mprescripts');
        if(pre===1&&c.length===4)return 'pre('+one(2)+';'+one(3)+';'+one(0)+')';
        return seq();
      }
      case 'mtr':return c.map(n=>convert(n,depth+1)).join(' | ');
      case 'mtable':return '['+c.map(n=>convert(n,depth+1)).join('; ')+']';
      case 'mfenced':return (e.getAttribute('open')??'(')+c.map(n=>convert(n,depth+1)).join(e.getAttribute('separators')??',')+(e.getAttribute('close')??')');
      default:return seq();
    }
  };
  try{const source=convert(math);return source.trim()&&source.length<=4096?source:null;}catch{return null;}
}
