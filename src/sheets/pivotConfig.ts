import {key} from './model';
import type {Sheet} from './model';
import {PIVOT_LABEL,PIVOT_MAX_DIMENSIONS,PIVOT_MAX_MEASURES,pivotCategories,pivotFieldTitles} from './pivot';
import type {PivotDimension,PivotDisplay,PivotFilter,PivotFn,PivotMeasure,PivotOrder,PivotTableResult,PivotTableSpec} from './pivot';

function element<K extends keyof HTMLElementTagNameMap>(tag:K,text?:string):HTMLElementTagNameMap[K]{
  const e=document.createElement(tag);if(text!==undefined)e.textContent=text;return e;
}
const button=(text:string,action:()=>void,aria=text)=>{
  const e=element('button',text);e.type='button';e.className='btn';e.setAttribute('aria-label',aria);e.addEventListener('click',action);return e;
};
function select<T extends string>(choices:ReadonlyArray<readonly [T,string]>,selected:T,aria:string):HTMLSelectElement{
  const e=element('select');e.setAttribute('aria-label',aria);
  for(const [value,title] of choices){const option=element('option',title);option.value=value;e.append(option);}
  e.value=selected;return e;
}
function checkbox(title:string,checked=false){
  const e=element('input');e.type='checkbox';e.checked=checked;
  const label=element('label');label.append(e,document.createTextNode(' '+title));return {e,label};
}
const field=(title:string,control:HTMLElement)=>{
  const label=element('label');label.append(document.createTextNode(title),control);return label;
};
function section(host:HTMLElement,title:string){
  const group=element('fieldset');group.append(element('legend',title));
  const list=element('div');group.append(list);host.append(group);return {group,list};
}
interface Entry<T>{el:HTMLElement;read:()=>T}
function removeEntry<T>(list:HTMLElement,items:Entry<T>[],entry:Entry<T>){
  const index=items.indexOf(entry);if(index<0)return;
  const restore=entry.el.contains(document.activeElement);
  items.splice(index,1);entry.el.remove();
  if(restore){
    const target=items[Math.min(index,items.length-1)]?.el.querySelector<HTMLElement>('select,input,button')??
      list.parentElement?.querySelector<HTMLElement>(':scope > button');
    target?.focus({preventScroll:true});
  }
}
function actions<T>(list:HTMLElement,items:Entry<T>[],entry:Entry<T>,name:string){
  const tools=element('div');tools.className='row';
  const move=(delta:number)=>{
    const i=items.indexOf(entry),to=i+delta;if(to<0||to>=items.length)return;
    const focus=document.activeElement;
    [items[i],items[to]]=[items[to],items[i]];list.append(...items.map(item=>item.el));
    if(focus instanceof HTMLElement&&entry.el.contains(focus)&&focus.isConnected)focus.focus({preventScroll:true});
  };
  tools.append(button('↑',()=>move(-1),'Przesuń pole '+name+' wyżej'),
    button('↓',()=>move(1),'Przesuń pole '+name+' niżej'),
    button('Usuń',()=>removeEntry(list,items,entry),'Usuń pole '+name));
  return tools;
}
/** Mount into the existing form modal. All source labels and values enter
 * the DOM through textContent, never through untrusted HTML. */
export function mountPivotConfigurator(host:HTMLElement,source:unknown[][]):{getSpec:()=>PivotTableSpec}{
  const headings=pivotFieldTitles(source[0]??[]);
  if(!headings.length)throw new RangeError('Brak nagłówków tabeli przestawnej.');
  const fields:Array<[string,string]>=headings.map((title,i)=>[String(i),title]);
  const dimensionReaders:(()=>PivotDimension[])[]=[];
  const firstUnused=(used:readonly number[])=>headings.findIndex((_,i)=>!used.includes(i));
  const dimensions=(title:string,initial:number|null)=>{
    const {group,list}=section(host,title),items:Entry<PivotDimension>[]=[];
    const append=(initial:number)=>{
      if(items.length>=PIVOT_MAX_DIMENSIONS)return;
      const el=element('div');el.className='row pivot-dimension';
      const selector=select(fields,String(initial),'Pole '+title);
      const order=select<PivotOrder>([['asc','Rosnąco'],['desc','Malejąco'],['source','Kolejność źródła']],'asc','Sortowanie '+title);
      const subtotal=checkbox('Suma częściowa');
      const entry:Entry<PivotDimension>={el,read:()=>({field:Number(selector.value),order:order.value as PivotOrder,subtotal:subtotal.e.checked})};
      items.push(entry);el.append(field('Pole',selector),field('Sortowanie',order),subtotal.label,actions(list,items,entry,title));list.append(el);
    };
    group.append(button('Dodaj pole',()=>{
      const used=dimensionReaders.flatMap(read=>read().map(d=>d.field));
      const next=firstUnused(used);if(next>=0&&used.length<PIVOT_MAX_DIMENSIONS)append(next);
    },'Dodaj pole '+title));
    if(initial!==null)append(initial);
    const read=()=>items.map(item=>item.read());dimensionReaders.push(read);return read;
  };
  const rows=dimensions('Wiersze',0),columns=dimensions('Kolumny',null);
  const measureSection=section(host,'Wartości'),measures:Entry<PivotMeasure>[]=[];
  const measureOptions=Object.entries(PIVOT_LABEL).map(([fn,title])=>[fn,title] as [PivotFn,string]);
  const addMeasure=(initial:number)=>{
    if(measures.length>=PIVOT_MAX_MEASURES)return;
    const el=element('div');el.className='row pivot-measure';
    const selector=select(fields,String(initial),'Pole wartości'),fn=select(measureOptions,'sum','Funkcja agregacji');
    const display=select<PivotDisplay>([['value','Wartość'],['rowPercent','% sumy wiersza'],['columnPercent','% sumy kolumny'],['grandPercent','% sumy końcowej']],'value','Sposób prezentacji wartości');
    const caption=element('input');caption.type='text';caption.maxLength=120;caption.placeholder='Domyślny podpis';caption.setAttribute('aria-label','Podpis miary');
    const entry:Entry<PivotMeasure>={el,read:()=>({field:Number(selector.value),fn:fn.value as PivotFn,display:display.value as PivotDisplay,caption:caption.value.trim()||undefined})};
    measures.push(entry);
    el.append(field('Pole',selector),field('Funkcja',fn),field('Pokaż jako',display),field('Podpis',caption),actions(measureSection.list,measures,entry,'wartości'));
    measureSection.list.append(el);
  };
  measureSection.group.append(button('Dodaj wartość',()=>addMeasure(Math.min(measures.length+1,headings.length-1))));
  addMeasure(Math.min(1,headings.length-1));
  const filterSection=section(host,'Filtry'),filters:Entry<PivotFilter>[]=[];
  const addFilter=()=>{
    if(filters.length>=PIVOT_MAX_DIMENSIONS)return;
    const initial=firstUnused(filters.map(item=>Number(item.el.querySelector<HTMLSelectElement>('select[aria-label="Pole filtru"]')?.value)));
    if(initial<0)return;
    const el=element('div');el.className='pivot-filter';
    const selector=select(fields,String(initial),'Pole filtru');
    const values=element('select');values.multiple=true;values.size=5;values.setAttribute('aria-label','Uwzględnione wartości filtru');
    const status=element('p');status.className='cmt-e';status.setAttribute('role','status');
    let failure='';
    const update=()=>{
      values.replaceChildren();failure='';status.textContent='';
      try{
        for(const v of pivotCategories(source,Number(selector.value))){
          const option=element('option',v.label);option.value=v.key;option.selected=true;values.append(option);
        }
      }catch(error){failure=(error as Error).message;status.textContent=failure;}
    };
    selector.addEventListener('change',update);
    const entry:Entry<PivotFilter>={el,read:()=>{
      if(failure)throw new RangeError(failure);
      return {field:Number(selector.value),include:Array.from(values.selectedOptions).map(option=>option.value)};
    }};
    filters.push(entry);update();
    const controls=element('div');controls.className='row';
    controls.append(button('Zaznacz wszystkie',()=>Array.from(values.options).forEach(o=>o.selected=true)),
      button('Wyczyść wybór',()=>Array.from(values.options).forEach(o=>o.selected=false)),
      button('Usuń filtr',()=>removeEntry(filterSection.list,filters,entry)));
    el.append(field('Pole',selector),field('Wartości do uwzględnienia',values),status,controls);filterSection.list.append(el);
  };
  filterSection.group.append(button('Dodaj filtr',addFilter));
  const options=section(host,'Opcje podsumowania');
  const bottom=checkbox('Wiersz sumy końcowej na dole',true),right=checkbox('Kolumna sumy końcowej po prawej',true);
  const numericText=checkbox('Uwzględniaj tekst zapisany jako liczby w sumie, średniej, minimum i maksimum');
  options.list.append(bottom.label,right.label,numericText.label);
  return {getSpec:()=>({
    rows:rows(),columns:columns(),measures:measures.map(item=>item.read()),filters:filters.map(item=>item.read()),
    bottomTotal:bottom.e.checked,rightTotal:right.e.checked,numericText:numericText.e.checked
  })};
}
/** Write only to a newly allocated sheet. Formatting is represented in the
 * sheet model and will survive XLSX/ODS export of the resulting value table. */
export function writePivotTable(sheet:Sheet,result:PivotTableResult):void{
  if(Object.keys(sheet.cells).length)throw new Error('Zapis tabeli przestawnej wymaga pustego arkusza.');
  result.matrix.forEach((row,r)=>row.forEach((v,c)=>{
    if(v===null)return;
    const header=r<result.headerRows,summary=result.rowKinds[r]!=='detail'||result.columnKinds[c]!=='detail';
    const label=c<result.labelColumns,percent=!header&&!label&&result.percentageColumns[c]&&typeof v==='number';
    sheet.cells[key(r,c)]={v,s:header||summary||label||percent?{
      ...(header||summary||label?{b:true}:{}),
      ...(header?{bg:'#e2e8f0'}:summary?{bg:'#f1f5f9'}:{}),
      ...(percent?{fmt:'0.00%'}:{})
    }:undefined};
  }));
  for(let c=0;c<result.labelColumns;c++)sheet.colW[c]=180;
}
