import { NUM_FIELD, safeObjectName, type Deck, type El, type Run, type Slide } from './model';

export type SlideSearchScope='all'|'text'|'table'|'notes'|'name'|'metadata'|'chart'|'master';
type SearchKind=Exclude<SlideSearchScope,'all'|'master'>;
export type SlideSearchHit={
  slide:Slide;kind:SearchKind;element?:El;paragraph?:number;row?:number;col?:number;
  field?:'objectName'|'alt'|'title'|'category'|'series';fieldIndex?:number;
  text:string;offset:number;length:number;
};
const WORD=/[\p{L}\p{M}\p{N}\p{Pc}]/u;
const previousChar=(text:string,at:number)=>{
  if(at<1)return '';
  const c=text.charCodeAt(at-1);
  return c>=0xdc00&&c<=0xdfff&&at>=2&&text.charCodeAt(at-2)>=0xd800&&text.charCodeAt(at-2)<=0xdbff?text.slice(at-2,at):text.charAt(at-1);
};
const nextChar=(text:string,at:number)=>at<text.length?String.fromCodePoint(text.codePointAt(at)!):'';
const overlapField=(text:string,start:number,end:number)=>{
  for(let at=text.indexOf(NUM_FIELD);at>=0&&at<end;at=text.indexOf(NUM_FIELD,at+NUM_FIELD.length))if(at+NUM_FIELD.length>start)return true;
  return false;
};
export const REPLACE_SLIDE_LIMIT=10000;
export const isWritableSlideHit=(h:SlideSearchHit,editableLabels=false)=>h.kind==='text'||h.kind==='table'||h.kind==='notes'||h.kind==='name'||(editableLabels&&(h.kind==='metadata'||h.kind==='chart'));
export type SlideSearchOptions={slide?:Slide;visibleOnly?:boolean;editableLabels?:boolean};
/** Literal Unicode-aware, non-overlapping occurrences. Matching never joins
 * different paragraphs, cells or metadata entries. Number fields remain
 * protected. Search overlays show at most 200, atomic replacement may
 * preflight a larger but explicitly bounded set. */
export function findSlideMatches(deck:Deck,input:string,scope:SlideSearchScope='all',matchCase=false,limit=200,wholeWord=false,writableOnly=false,options:SlideSearchOptions={}):{hits:SlideSearchHit[];truncated:boolean}{
  const query=input,hits:SlideSearchHit[]=[];
  if(!query||query.length>256||!Number.isInteger(limit)||limit<1||limit>REPLACE_SLIDE_LIMIT)return {hits,truncated:false};
  const escaped=Array.from(query,c=>'\\^$.*+?()[]{}|'.includes(c)?'\\'+c:c).join('');
  const regex=new RegExp(escaped,matchCase?'gu':'giu');
  function scan(s:Slide,master:boolean){
    const allowed=(kind:SearchKind)=>(scope==='all'||(master?scope==='master'||(options.slide===s&&scope===kind):scope===kind))&&(!writableOnly||options.editableLabels||kind!=='metadata'&&kind!=='chart');
    const match=(kind:SearchKind,text:unknown,detail:Pick<SlideSearchHit,'element'|'paragraph'|'row'|'col'|'field'|'fieldIndex'>={})=>{
      if(typeof text!=='string'||!allowed(kind))return false;
      regex.lastIndex=0;
      for(let m=regex.exec(text);m;m=regex.exec(text)){
        const i=m.index,end=i+m[0].length;
        if(!m[0].length)break;
        if(wholeWord&&(WORD.test(previousChar(text,i))||WORD.test(nextChar(text,end))))continue;
        if(kind==='text'&&overlapField(text,i,end))continue;
        if(hits.length===limit)return true;
        hits.push({slide:s,kind,text,offset:i,length:m[0].length,...detail});
      }
      return false;
    };
    if(!master&&(match('name',s.name)||match('notes',s.notes)))return true;
    for(const element of s.els){
      if(allowed('text')&&element.type!=='table')for(let paragraph=0;paragraph<(element.paras?.length??0);paragraph++){
        const text=element.paras![paragraph].runs.map(r=>r.t).join('');
        if(match('text',text,{element,paragraph}))return true;
      }
      if(allowed('table')&&element.type==='table')for(let r=0;r<(element.cells?.length??0);r++){
        const cells=element.cells![r];for(let c=0;c<cells.length;c++)if(match('table',cells[c],{element,row:r,col:c}))return true;
      }
      if(!writableOnly||options.editableLabels){
        if(allowed('metadata')&&(match('metadata',element.name,{element,field:'objectName'})||match('metadata',element.alt,{element,field:'alt'})))return true;
        const ch=allowed('chart')&&element.type==='chart'?element.ch:undefined;
        if(ch){
          if(match('chart',ch.title,{element,field:'title'}))return true;
          for(let i=0;i<ch.cats.length;i++)if(match('chart',ch.cats[i],{element,field:'category',fieldIndex:i}))return true;
          for(let i=0;i<ch.series.length;i++)if(match('chart',ch.series[i].name,{element,field:'series',fieldIndex:i}))return true;
        }
      }
    }
    return false;
  }
  if(options.slide){
    if(options.slide===deck.master){if(!options.visibleOnly&&scan(options.slide,true))return {hits,truncated:true};}
    else if(scope!=='master'&&deck.slides.includes(options.slide)&&(!options.visibleOnly||!options.slide.hidden)&&scan(options.slide,false))return {hits,truncated:true};
  }else{
    if(scope!=='master')for(const s of deck.slides)if((!options.visibleOnly||!s.hidden)&&scan(s,false))return {hits,truncated:true};
    if(!options.visibleOnly&&(scope==='all'||scope==='master')&&deck.master&&scan(deck.master,true))return {hits,truncated:true};
  }
  return {hits,truncated:false};
}

// An offset between UTF-16 surrogate halves is not a character boundary.
const splitsCodePoint=(text:string,at:number)=>at>0&&at<text.length&&text.charCodeAt(at-1)>=0xd800&&text.charCodeAt(at-1)<=0xdbff&&text.charCodeAt(at)>=0xdc00&&text.charCodeAt(at)<=0xdfff;
const rangesValid=(text:string,hits:SlideSearchHit[])=>{
  let end=0;
  for(const h of hits){
    if(h.text!==text||!Number.isInteger(h.offset)||!Number.isInteger(h.length)||h.length<1||h.offset<end||h.offset+h.length>text.length||splitsCodePoint(text,h.offset)||splitsCodePoint(text,h.offset+h.length))return false;
    end=h.offset+h.length;
  }
  return true;
};
const plainReplacement=(text:string,hits:SlideSearchHit[],replacement:string)=>{
  let pos=0;const out:string[]=[];
  for(const h of hits){out.push(text.slice(pos,h.offset),replacement);pos=h.offset+h.length;}
  out.push(text.slice(pos));return out.join('');
};
/** Walk original text/run boundaries once, keeping unaffected formatting.
 * Inserted text inherits the initial replaced run; a mixed hyperlink range
 * never extends the first hyperlink over the replacement. */
function richReplacement(runs:Run[],hits:SlideSearchHit[],replacement:string):Run[]{
  let total=0;
  const spans=runs.map(run=>{const start=total;total+=run.t.length;return {run,start,end:total};});
  const result:Run[]=[];let index=0,pos=0;
  const consume=(end:number,keep:boolean)=>{
    while(index<spans.length&&pos<end){
      const span=spans[index];
      if(span.end<=pos){
        if(keep&&!span.run.t)result.push({...span.run});
        index++;continue;
      }
      const stop=Math.min(end,span.end);
      if(keep&&stop>pos)result.push({...span.run,t:span.run.t.slice(pos-span.start,stop-span.start)});
      pos=stop;if(pos===span.end)index++;
    }
  };
  for(const h of hits){
    consume(h.offset,true);
    // Preserve empty runs at the boundary, but get the style from the
    // actual first replaced character rather than an empty placeholder.
    while(index<spans.length&&spans[index].end<=pos){
      if(!spans[index].run.t)result.push({...spans[index].run});
      index++;
    }
    const first=spans[index]?.run??runs[0]??{t:''};
    if(replacement){
      const inserted={...first,t:replacement};
      for(let j=index;j<spans.length&&spans[j].start<h.offset+h.length;j++)
        if(spans[j].end>spans[j].start&&spans[j].run.href!==first.href){delete inserted.href;break;}
      result.push(inserted);
    }
    consume(h.offset+h.length,false);
  }
  consume(total,true);
  // Preserve any trailing empty style placeholders.
  for(;index<spans.length;index++)if(!spans[index].run.t)result.push({...spans[index].run});
  return result.length?result:[{...(runs[0]??{t:''}),t:''}];
}

/** Apply a previously verified set of independent exact source locations.
 * Prepare every patch before touching the deck; stale, overlapping or
 * unsupported hits reject the entire batch. One caller transaction suffices
 * for undo. Returns changed occurrence count; null means rejected. */
export function replaceSlideMatches(deck:Deck,hits:SlideSearchHit[],replacement:string,editableLabels=false):number|null{
  if(typeof replacement!=='string'||replacement.length>1024||/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(replacement)||replacement.includes(NUM_FIELD)||/[\uD800-\uDFFF\uFFFE\uFFFF]/u.test(replacement)||
      hits.length>REPLACE_SLIDE_LIMIT||hits.length*replacement.length>2000000)return null;
  const liveSlides=new Set(deck.slides.concat(deck.master?[deck.master]:[])),groups=new Map<Slide|El,Map<string,SlideSearchHit[]>>();
  for(const h of hits){
    if(!isWritableSlideHit(h,editableLabels)||!liveSlides.has(h.slide)||h.element&&!h.slide.els.includes(h.element))return null;
    if((h.kind==='name'||h.kind==='notes')&&(h.element||h.slide===deck.master))return null;
    if((h.kind==='text'||h.kind==='table'||h.kind==='metadata'||h.kind==='chart')&&!h.element)return null;
    // Scalar labels have no index. Reject forged aliases before grouping:
    // two groups must never prepare conflicting patches for the same field.
    if((h.kind==='metadata'||h.kind==='chart'&&h.field==='title')&&h.fieldIndex!==undefined)return null;
    const owner=h.element??h.slide,key=h.kind==='text'?'text:'+h.paragraph:h.kind==='table'?'table:'+h.row+':'+h.col:h.kind==='metadata'||h.kind==='chart'?h.kind+':'+h.field+':'+(h.fieldIndex??''):h.kind;
    let group=groups.get(owner);if(!group){group=new Map();groups.set(owner,group);}
    const list=group.get(key)??[];list.push(h);group.set(key,list);
  }
  const patches:(()=>void)[]=[];let changed=0;
  for(const group of groups.values())for(const unsorted of group.values()){
    const list=[...unsorted].sort((a,b)=>a.offset-b.offset),h=list[0];
    let current:string|undefined,apply:(value:string)=>void=()=>{},runs:Run[]|undefined;
    if(h.kind==='text'){
      if(!h.element||h.element.type==='table'||!Number.isInteger(h.paragraph))return null;
      const para=h.element.paras?.[h.paragraph!];if(!para)return null;
      runs=para.runs;current=runs.map(r=>r.t).join('');
      if(!rangesValid(current,list)||list.some(x=>overlapField(current!,x.offset,x.offset+x.length)))return null;
      const different=list.filter(x=>current!.slice(x.offset,x.offset+x.length)!==replacement);
      if(!different.length)continue;
      const next=richReplacement(runs,different,replacement);
      // A replacement may synthesize a field at a boundary even when the
      // replacement itself contains no field marker (e.g. ‹x› -> ‹#›).
      const fields=(s:string)=>s.split(NUM_FIELD).length-1;
      if(fields(next.map(r=>r.t).join(''))!==fields(current))return null;
      patches.push(()=>{para.runs=next;});changed+=different.length;continue;
    }
    if(h.kind==='table'){
      if(!h.element||h.element.type!=='table'||!Number.isInteger(h.row)||!Number.isInteger(h.col))return null;
      const row=h.element.cells?.[h.row!];if(!row||h.col!<0||h.col!>=row.length)return null;
      current=row[h.col!];apply=value=>{row[h.col!]=value;};
    }else if(h.kind==='notes'||h.kind==='name'){
      const kind=h.kind;current=h.slide[kind];apply=value=>{if(value)h.slide[kind]=value;else delete h.slide[kind];};
    }else if(h.kind==='metadata'&&editableLabels&&h.element){
      const el=h.element;
      if(h.field==='objectName'){current=el.name;apply=value=>{if(value.trim())el.name=safeObjectName(value);else delete el.name;};}
      else if(h.field==='alt'){current=el.alt;apply=value=>{if(value.trim())el.alt=value;else delete el.alt;};}
      else return null;
    }else if(h.kind==='chart'&&editableLabels&&h.element?.type==='chart'&&h.element.ch){
      const el=h.element,ch=el.ch!;
      if(h.field==='title'){current=ch.title;apply=value=>{ch.title=value;delete el.img;};}
      else if(h.field==='category'&&Number.isSafeInteger(h.fieldIndex)&&h.fieldIndex!>=0&&h.fieldIndex!<ch.cats.length){
        const i=h.fieldIndex!;current=ch.cats[i];apply=value=>{ch.cats[i]=value;delete el.img;};
      }else if(h.field==='series'&&Number.isSafeInteger(h.fieldIndex)&&h.fieldIndex!>=0&&h.fieldIndex!<ch.series.length){
        const s=ch.series[h.fieldIndex!];current=s.name;apply=value=>{s.name=value;delete el.img;};
      }else return null;
    }else return null;
    if(typeof current!=='string'||!rangesValid(current,list))return null;
    const different=list.filter(x=>current!.slice(x.offset,x.offset+x.length)!==replacement);
    if(!different.length)continue;
    const next=plainReplacement(current,different,replacement);
    if(h.kind==='metadata'&&h.field==='objectName'&&next.trim()&&!safeObjectName(next))return null;
    if((h.kind==='metadata'||h.kind==='chart')&&next.length>32767)return null;
    patches.push(()=>apply(next));changed+=different.length;
  }
  for(const patch of patches)patch();
  return changed;
}
