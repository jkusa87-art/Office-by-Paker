/** Validated table-level layout properties, separate from cell/row formatting. */
export type TableAlignment='left'|'center'|'right';
export type TableWidthMode='fixed'|'percent';
export type TableLayout={
 tableAlign?:TableAlignment|null; tableWidthMode?:TableWidthMode|null; tableWidth?:number|null;
 tableIndent?:number|null; tableAutoFit?:boolean|null; tableRTL?:boolean|null; tableSpacing?:number|null;
 tableKeepNext?:boolean|null; tableKeepTogether?:boolean|null; tableBefore?:number|null; tableAfter?:number|null;
};
export const tableAlign=(v:unknown):TableAlignment|null=>v==='left'||v==='center'||v==='right'?v:null;
export const tableWidthMode=(v:unknown):TableWidthMode|null=>v==='fixed'||v==='percent'?v:null;
function integer(v:unknown,lo:number,hi:number):number|null{
 const n=typeof v==='number'||typeof v==='string'&&/^\d+$/.test(v)?Number(v):NaN;
 return Number.isSafeInteger(n)&&n>=lo&&n<=hi?n:null;
}
/** Fixed lengths are stored in twips. Percentages use 1/50 percentage point (OOXML pct). */
export function tableWidthValue(v:unknown,mode:unknown):number|null{
 return mode==='fixed'?integer(v,15,113385):mode==='percent'?integer(v,50,5000):null;
}
export function tableTwips(v:unknown):number|null{return integer(v,0,7200);}
export function tablePreferredPercent(v:unknown):number|null{
 if(typeof v!=='string')return null;
 const p=/^(\d+(?:\.\d+)?)%$/.exec(v.trim());
 return tableWidthValue(p?Math.round(Number(p[1])*50):v,'percent');
}
export function tableLayout(raw:Record<string,unknown>|null|undefined):TableLayout{
 if(!raw)return {};
 const mode=tableWidthMode(raw.tableWidthMode),width=tableWidthValue(raw.tableWidth,mode);
 return {
  ...(tableAlign(raw.tableAlign)?{tableAlign:tableAlign(raw.tableAlign)}:{}),
  ...(mode&&width!=null?{tableWidthMode:mode,tableWidth:width}:{}),
  ...(tableTwips(raw.tableIndent)!=null?{tableIndent:tableTwips(raw.tableIndent)}:{}),
  ...(raw.tableAutoFit===true?{tableAutoFit:true}:{}),
  ...(raw.tableRTL===true?{tableRTL:true}:{}),
  ...(tableTwips(raw.tableSpacing)!=null?{tableSpacing:tableTwips(raw.tableSpacing)}:{}),
  ...(raw.tableKeepNext===true?{tableKeepNext:true}:{}),
  ...(raw.tableKeepTogether===true?{tableKeepTogether:true}:{}),
  ...(tableTwips(raw.tableBefore)!=null?{tableBefore:tableTwips(raw.tableBefore)}:{}),
  ...(tableTwips(raw.tableAfter)!=null?{tableAfter:tableTwips(raw.tableAfter)}:{}),
 };
}
export const TABLE_LAYOUT_DATA={
 tableAlign:'data-table-align',tableWidthMode:'data-table-width-mode',tableWidth:'data-table-width',
 tableIndent:'data-table-indent',tableAutoFit:'data-table-autofit',tableRTL:'data-table-rtl',
 tableSpacing:'data-table-spacing',tableKeepNext:'data-table-keep-next',tableKeepTogether:'data-table-keep-together',
 tableBefore:'data-table-before',tableAfter:'data-table-after',
} as const;
export type TableLayoutKey=keyof typeof TABLE_LAYOUT_DATA;
export function tableLayoutData(raw: Record<string,unknown>|TableLayout|undefined):Record<string,string>{
 const a=tableLayout(raw as Record<string,unknown>),out:Record<string,string>={};
 for(const [key,name] of Object.entries(TABLE_LAYOUT_DATA)){
  const value=a[key as TableLayoutKey];
  if(value!=null)out[name]=value===true?'1':String(value);
 }
 return out;
}
/** Only values from the numeric/enum whitelist appear in emitted HTML. */
export function tableLayoutHtml(raw:TableLayout):string{
 return Object.entries(tableLayoutData(raw)).map(([k,v])=>' '+k+'="'+v+'"').join('');
}
export function tableLayoutFromData(el:Element):TableLayout{
 const a:Record<string,unknown>={};
 for(const [key,name] of Object.entries(TABLE_LAYOUT_DATA))a[key]=el.getAttribute(name);
 for(const key of ['tableAutoFit','tableRTL','tableKeepNext','tableKeepTogether'])a[key]=a[key]==='1';
 return tableLayout(a);
}
export function tableLayoutCss(raw:TableLayout):Record<string,string>{
 const a=tableLayout(raw as Record<string,unknown>),css:Record<string,string>={};
 if(a.tableWidth!=null)css['--paker-table-width']=a.tableWidthMode==='percent'?a.tableWidth/50+'%':a.tableWidth/20+'pt';
 if(a.tableIndent!=null)css['--paker-table-indent']=a.tableIndent/20+'pt';
 // Word measures half the gap on each side of a cell.
 if(a.tableSpacing!=null)css['--paker-table-spacing']=a.tableSpacing/10+'pt';
 if(a.tableBefore!=null)css['--paker-table-before']=a.tableBefore/20+'pt';
 if(a.tableAfter!=null)css['--paker-table-after']=a.tableAfter/20+'pt';
 return css;
}
export function tableLayoutStyle(a:TableLayout):string{return Object.entries(tableLayoutCss(a)).map(([p,v])=>p+':'+v).join(';');}
export function tableAvailableWidth(a:TableLayout,available:number):number{
 const space=Math.max(1,available-(a.tableAlign==='center'||a.tableAlign==='right'?0:(a.tableIndent??0)/15));
 if(a.tableWidth!=null)return Math.max(1,Math.min(space,a.tableWidthMode==='percent'?space*a.tableWidth/5000:a.tableWidth/15));
 return space;
}
/** Scale columns proportionally to an explicitly preferred table width. */
export function layoutColumnWidths(a:TableLayout,widths:number[],available:number):number[]{
 if(a.tableWidth==null)return widths;
 const max=Math.max(...widths),relative=widths.map(w=>w/max),sum=relative.reduce((x,y)=>x+y,0),target=tableAvailableWidth(a,available);
 return relative.map(w=>Math.max(1,w*target/sum));
}
