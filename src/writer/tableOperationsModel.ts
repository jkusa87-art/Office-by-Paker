import type {PMNode} from '../io/util';
import {eqPlain} from './equation';
export type TableOperation='sort-asc'|'sort-desc'|'equal-width'|'equal-height'|'duplicate-row'|'duplicate-column'|'row-up'|'row-down'|'column-left'|'column-right';
export interface TableLocation {row:number;column:number}
export interface TableResult extends TableLocation {table:PMNode}

// Structural operations use a checked simple grid; reject spans rather than
// silently move cells across merged geometry.
export function simpleGrid(table:PMNode):PMNode[][]|null{
 if(table.type!=='table'||!table.content?.length)return null;
 const rows=table.content.map(r=>r.content??[]),cols=rows[0].length;
 if(!cols||rows.length*cols>10000||table.content.some(r=>r.type!=='tableRow')||!rows.every(r=>r.length===cols&&r.every(c=>
  (c.type==='tableCell'||c.type==='tableHeader')&&Number(c.attrs?.colspan??1)===1&&Number(c.attrs?.rowspan??1)===1)))return null;
 return rows;
}
const isHeader=(r:PMNode[])=>r.every(c=>c.type==='tableHeader');
// Sort by the current visible text, without destroying tracked revisions or inline atoms.
const contentText=(n:PMNode):string=>n.marks?.some(m=>m.type==='deletion')?'':n.text??(
 n.type==='hardBreak'?'\n':n.type==='seqField'?String(n.attrs?.n??''):
 n.type==='xref'?String(n.attrs?.text??''):n.type==='mergeField'?`«${n.attrs?.name??''}»`:
 n.type==='equation'?eqPlain(String(n.attrs?.src??'')):
 (n.content??[]).map(contentText).join(n.type==='tableCell'||n.type==='tableHeader'?'\n':'')
);
const identity=(n:PMNode):boolean=>['footnote','seqField','xref','formField','mergeField','checkboxField','textField','dropDownField'].includes(n.type)||
  !!n.marks?.some(m=>['bookmark','comment','insertion','deletion'].includes(m.type))||!!n.content?.some(identity);
const swap=<T>(a:T[],i:number,j:number)=>{[a[i],a[j]]=[a[j],a[i]];};
const validNumber=(v:unknown,min:number,max:number)=>typeof v==='number'&&Number.isFinite(v)&&v>=min&&v<=max;
export function transformTable(table:PMNode,where:TableLocation,operation:TableOperation,measure?:number):TableResult|null{
 const grid=simpleGrid(table);
 if(!grid)return null;
 let {row,column}=where;
 if(!Number.isInteger(row)||!Number.isInteger(column)||row<0||column<0||row>=grid.length||column>=grid[0].length)return null;
 const rows=table.content!.map((n,i)=>({...n,content:[...grid[i]]}));
 const h=()=>rows[row];
 switch(operation){
  case 'sort-asc':case 'sort-desc':{
   let first=0;while(first<grid.length&&isHeader(grid[first]))first++;
   if(grid.length-first<2)return null;
   // A later heading row is a section divider, not a sortable data record.
   if(grid.slice(first).some(isHeader))return null;
   const picked=h();const collator=new Intl.Collator('pl',{numeric:true,sensitivity:'base'});
   const direction=operation==='sort-asc'?1:-1;
   type Decimal={sign:number,order:number,digits:string};
   // Compare decimal and scientific notation exactly, without converting
   // account-sized integers or tiny values to floating-point numbers.
   const decimal=(v:string):Decimal|null=>{
    const m=/^([+-]?)(\d*(?:[.,]\d*)?)(?:[eE]([+-]?\d+))?$/.exec(v);
    if(!m||!/\d/.test(m[2]))return null;
    const exponent=Number(m[3]??0);
    if(!Number.isSafeInteger(exponent)||Math.abs(exponent)>1000000000)return null;
    const [whole='',fraction='']=m[2].split(/[.,]/);
    const digits=(whole+fraction).replace(/^0+/,'');
    if(!digits)return {sign:0,order:0,digits:''};
    return {sign:m[1]==='-'?-1:1,order:exponent+digits.length-fraction.length,digits:digits.replace(/0+$/,'')};
   };
   const records=rows.slice(first).map((r,index)=>{
    const value=contentText(r.content[column]).trim();
    return {r,index,value,decimal:decimal(value)};
   });
   const numeric=records.every(x=>!x.value||x.decimal!==null);
   const compare=(x:Decimal,y:Decimal)=>{
    if(x.sign!==y.sign)return x.sign-y.sign;
    if(!x.sign)return 0;
    if(x.order!==y.order)return x.sign*(x.order-y.order);
    for(let i=0;i<Math.max(x.digits.length,y.digits.length);i++){
     const d=(x.digits.charCodeAt(i)||48)-(y.digits.charCodeAt(i)||48);
     if(d)return x.sign*d;
    }
    return 0;
   };
   const ordered=records.sort((a,b)=>{
    // Empty values always last and ties remain in their original order.
    if(!a.value||!b.value)return (!a.value&&!b.value?0:!a.value?1:-1)||a.index-b.index;
    return direction*(numeric?compare(a.decimal!,b.decimal!):collator.compare(a.value,b.value))||a.index-b.index;
   }).map(x=>x.r);
   rows.splice(first,ordered.length,...ordered);row=rows.indexOf(picked);break;
  }
  case 'equal-width':{
   if(!validNumber(measure,grid[0].length*25,100000))return null;
   const total=Math.round(measure!),count=grid[0].length,base=Math.floor(total/count),remainder=total%count;
   for(const r of rows)r.content=r.content.map((c,i)=>({...c,attrs:{...c.attrs,colwidth:[base+(i<remainder?1:0)]}}));break;
  }
  case 'equal-height':{
   if(!validNumber(measure,20,31680))return null;
   const twips=Math.round(measure!);
   // Minimum rather than exact height prevents tall content being clipped.
   for(const r of rows)r.attrs={...r.attrs,rowHeight:twips,rowHeightMode:'minimum'};break;
  }
  case 'duplicate-row':{
   if(grid.length>=500||grid.length*grid[0].length+grid[0].length>10000||identity(h()))return null;
   rows.splice(row+1,0,structuredClone(h()));row++;break;
  }
  case 'duplicate-column':{
   if(grid[0].length>=100||(grid[0].length+1)*grid.length>10000||rows.some(r=>identity(r.content[column])))return null;
   for(const r of rows)r.content.splice(column+1,0,structuredClone(r.content[column]));column++;break;
  }
  case 'row-up':case 'row-down':{
   const target=row+(operation==='row-up'?-1:1);
   if(target<0||target>=rows.length||isHeader(grid[row])!==isHeader(grid[target]))return null;
   swap(rows,row,target);row=target;break;
  }
  case 'column-left':case 'column-right':{
   const target=column+(operation==='column-left'?-1:1);if(target<0||target>=grid[0].length)return null;
   for(const r of rows)swap(r.content,column,target);column=target;break;
  }
 }
 return {table:{...table,content:rows},row,column};
}

// Conversion is intentionally limited to one paragraph per cell, without
// embedded tabs. Cell formatting is removed, but all inline marks and atoms
// are retained; complex tables are rejected instead of flattening silently.
export type TableSeparator='\t'|';'|',';
const supportedSeparator=(s:TableSeparator)=>s==='\t'||s===';'||s===',';
export function tableToParagraphs(table:PMNode,separator:TableSeparator='\t'):PMNode[]|null{
 if(!supportedSeparator(separator))return null;
 const grid=simpleGrid(table);if(!grid)return null;
 if(grid.some(r=>r.some(c=>c.content?.length!==1||c.content![0].type!=='paragraph'||c.content![0].content?.some(n=>n.text?.includes(separator)))))return null;
 // One output paragraph cannot carry two different paragraph layouts.
 // Reject that conversion rather than silently apply the first cell's layout.
 const layoutKey=(attrs:PMNode['attrs'])=>JSON.stringify(attrs??{},(_key,value:unknown)=>{
  if(value&&typeof value==='object'&&!Array.isArray(value)){
   const obj=value as Record<string,unknown>;
   return Object.fromEntries(Object.keys(obj).sort().map(k=>[k,obj[k]]));
  }
  return value;
 });
 if(grid.some(row=>row.some(cell=>layoutKey(cell.content![0].attrs)!==layoutKey(row[0].content![0].attrs))))return null;
 return grid.map(row=>{
  const parts:PMNode[]=[];
  row.forEach((c,i)=>{if(i)parts.push({type:'text',text:separator});parts.push(...(c.content![0].content??[]));});
  return {type:'paragraph',attrs:{...row[0].content![0].attrs},content:parts};
 });
}
export function paragraphsToTable(paragraphs:PMNode[],separator:TableSeparator='\t'):PMNode|null{
 if(!supportedSeparator(separator))return null;
 if(!paragraphs.length||paragraphs.length>500||paragraphs.some(p=>p.type!=='paragraph'))return null;
 // Preflight the tab count and shape before splitting large text nodes or
 // creating cell/paragraph objects. Stop at the existing supported limits.
 let expectedWidth:number|undefined;
 for(const p of paragraphs){
  let width=1;
  for(const node of p.content??[]){
   if(node.type!=='text'||!node.text)continue;
   // Removing a structural delimiter must not silently erase the only
   // character carrying a comment, bookmark or revision identity.
   if(node.text.includes(separator)&&node.marks?.some(m=>['bookmark','comment','insertion','deletion'].includes(m.type)))return null;
   let offset=0;
   while((offset=node.text.indexOf(separator,offset))!==-1){
    if(++width>100)return null;
    offset++;
   }
  }
  if(width<2||width*paragraphs.length>10000||(expectedWidth!==undefined&&width!==expectedWidth))return null;
  expectedWidth=width;
 }
 const rows=paragraphs.map(p=>{
  const cells:PMNode[][]=[[]];
  for(const node of p.content??[]){
   if(node.type!=='text'||!node.text?.includes(separator)){cells.at(-1)!.push(node);continue;}
   const parts=node.text.split(separator);parts.forEach((part,i)=>{if(i)cells.push([]);if(part)cells.at(-1)!.push({...node,text:part});});
  }
  return cells.map(content=>({type:'tableCell',content:[{type:'paragraph',attrs:{...p.attrs},content}]}));
 });
 const width=rows[0].length;
 if(width<2||width>100||rows.length*width>10000||rows.some(r=>r.length!==width))return null;
 return {type:'table',content:rows.map(content=>({type:'tableRow',content}))};
}
