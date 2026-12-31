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
    case 'fracstyle':return `<math:mfrac ${x.style==='nobar'?'linethickness="0"':'bevelled="true"'}>${row(x.n)}${row(x.d)}</math:mfrac>`;
    case 'limpair':return x.lower.length&&x.upper.length?tag('munderover',row(x.base)+row(x.lower)+row(x.upper)):
      x.lower.length?tag('munder',row(x.base)+row(x.lower)):tag('mover',row(x.base)+row(x.upper));
    case 'box':return '<math:menclose notation="box">'+row(x.base)+'</math:menclose>';
    case 'brace':return x.bottom?'<math:munder accentunder="true">'+row(x.base)+operator('⏟')+'</math:munder>':
      '<math:mover accent="true">'+row(x.base)+operator('⏞')+'</math:mover>';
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
    // A single mathematical symbol, number, or recognized operator is
    // already atomic; don't invent visible parentheses around its scripts.
    const g=(v:string)=>/^(?:[\p{L}\p{N}]|\d+(?:[.,]\d+)?|sin|cos|tan|tg|ctg|log|ln|lim|exp|max|min)$/u.test(v)?v:`(${v})`;
    const part=(v:string)=>v.includes(';')?`(${v})`:v;
    switch(e.localName){
      case 'semantics': {
        const annotation=c.find(n=>n.localName==='annotation'&&n.getAttribute('encoding')===ANNOTATION);
        const source=annotation?.textContent;
        const body=c.find(n=>n.localName!=='annotation'&&n.localName!=='annotation-xml');
        const actual=body?convert(body,depth+1):'';
        // Some external editors keep unknown annotations when editing the
        // visible expression. Recover our original spelling only if it still
        // represents that same presentation; otherwise trust the edited math.
        if(source!=null&&source.length<=4096&&body){
          try{
            const expectedRoot=new DOMParser().parseFromString(`<math:math xmlns:math="${MATHML}">${presentation(parseEq(source))}</math:math>`,'application/xml').documentElement;
            if(convert(expectedRoot,depth+1)===actual)return source;
          }catch{/* stale or overly complex annotation; use actual MathML */}
        }
        return actual;
      }
      case 'mi':case 'mn':case 'mo':case 'mtext':return e.textContent??'';
      case 'annotation':case 'annotation-xml':case 'mprescripts':case 'none':return '';
      case 'mfrac':{
        const rule=e.getAttribute('linethickness')?.trim()??'';
        const bevel=e.getAttribute('bevelled');
        if(/^0(?:\.0+)?(?:px|pt|em|ex|%)?$/i.test(rule))return 'binom('+part(one(0))+';'+part(one(1))+')';
        if(bevel==='true'||bevel==='1')return 'slash('+part(one(0))+';'+part(one(1))+')';
        return g(one(0))+'/'+g(one(1));
      }
      case 'msup':return g(one(0))+'^'+g(one(1));
      case 'msub':return g(one(0))+'_'+g(one(1));
      case 'msubsup':return g(one(0))+'_'+g(one(1))+'^'+g(one(2));
      case 'msqrt':return 'sqrt('+seq()+')';
      case 'mroot':return 'root('+part(one(1))+';'+one(0)+')';
      case 'munderover':{
        const base=one(0),lower=one(1),upper=one(2);
        return base&&(lower||upper)?'limpair('+[base,lower,upper].map(part).join(';')+')':base;
      }
      case 'menclose':{
        return (e.getAttribute('notation')??'longdiv').trim()==='box'?'box('+seq()+')':seq();
      }
      case 'mover':case 'munder':{
        const base=one(0),mark=one(1);
        if(mark==='⏞'||mark==='⏟')return (e.localName==='munder'?'underbrace':'overbrace')+'('+base+')';
        if(mark==='¯'||mark==='‾'||mark==='\u0305')return (e.localName==='munder'?'underbar':'bar')+'('+base+')';
        if(e.localName==='mover'&&e.getAttribute('accent')==='true'&&Array.from(mark).length===1)
          return 'acc('+mark.codePointAt(0)!.toString(16).toUpperCase().padStart(4,'0')+';'+base+')';
        return g(base)+(e.localName==='munder'?'_':'^')+g(mark);
      }
      case 'mmultiscripts': {
        if(!c.length)return '';
        const pre=c.findIndex(n=>n.localName==='mprescripts');
        const stop=pre<0?c.length:pre;
        let base=one(0),hasPre=false;
        if(pre>=1)for(let i=pre+1;i<c.length;i+=2){
          const sub=one(i),sup=one(i+1);
          if(sub||sup){base='pre('+part(sub)+';'+part(sup)+';'+part(base)+')';hasPre=true;}
        }
        let expression=hasPre?base:g(base);
        for(let i=1;i<stop;i+=2){
          const sub=one(i),sup=one(i+1);
          if(sub)expression+='_'+g(sub);
          if(sup)expression+='^'+g(sup);
        }
        return expression;
      }
      case 'mtr':return c.map(n=>convert(n,depth+1)).join(' | ');
      case 'mtable':return '['+c.map(n=>convert(n,depth+1)).join('; ')+']';
      case 'mfenced':{
        const separators=Array.from((e.getAttribute('separators')??',').replace(/\s/g,''));
        let body='';
        for(let i=0;i<c.length;i++){
          if(i&&separators.length)body+=separators[Math.min(i-1,separators.length-1)];
          body+=convert(c[i],depth+1);
        }
        return (e.getAttribute('open')??'(')+body+(e.getAttribute('close')??')');
      }
      default:return seq();
    }
  };
  try{const source=convert(math);return source.trim()&&source.length<=4096?source:null;}catch{return null;}
}
