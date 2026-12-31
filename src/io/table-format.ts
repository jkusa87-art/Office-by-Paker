/** Format values shared by the editor and native Writer import/export. */
export const CELL_SIDES=['top','right','bottom','left'] as const;
export type CellSide=typeof CELL_SIDES[number];
export type CellPadding=Partial<Record<CellSide,number>>; // twips
export type CellBorder={style:'none'|'single'|'double'|'dashed'|'dotted';size:number;color:string}; // eighths of a point
export type CellBorders=Partial<Record<CellSide,CellBorder>>;
export const defaultCellBorder:CellBorder={style:'single',size:4,color:'999999'};
export const noCellBorder:CellBorder={style:'none',size:0,color:'auto'};
export const DOCX_CELL_PADDING:Required<CellPadding>={top:60,right:100,bottom:60,left:100};
export const ODT_CELL_PADDING:Required<CellPadding>={top:57,right:57,bottom:57,left:57};
export function cellVAlign(v:unknown):'top'|'center'|'bottom'|null{
  return v==='top'||v==='center'||v==='bottom'?v:v==='middle'?'center':null;
}
export function cellDirection(v:unknown):'horizontal-tb'|'vertical-rl'|null{
  return v==='horizontal-tb'||v==='vertical-rl'?v:null;
}
export function paddingValue(v:unknown):number|null{
  const n=typeof v==='number'||typeof v==='string'&&/^\d+$/.test(v)?Number(v):NaN;
  return Number.isInteger(n)&&n>=0&&n<=7200?n:null;
}
export function paddingData(p:CellPadding):string{
  return CELL_SIDES.map(s=>paddingValue(p[s])??'-').join(',');
}
export function parsePadding(v:unknown):CellPadding|null{
  if(typeof v!=='string')return null;const p=v.split(',');if(p.length!==4)return null;
  const out:CellPadding={};
  for(let i=0;i<4;i++){if(p[i]==='-')continue;const n=paddingValue(p[i]);if(n==null)return null;out[CELL_SIDES[i]]=n;}
  return Object.keys(out).length?out:null;
}
export function normalPadding(v:unknown):CellPadding|null{
  if(!v||typeof v!=='object')return null;const o:CellPadding={};
  for(const s of CELL_SIDES){const n=paddingValue((v as CellPadding)[s]);if(n!=null)o[s]=n;}
  return Object.keys(o).length?o:null;
}
export function normalBorder(b:unknown):CellBorder|null{
  if(!b||typeof b!=='object')return null;
  const {style,size,color}=b as CellBorder;
  if(style==='none')return {...noCellBorder};
  if(!['single','double','dashed','dotted'].includes(style)||!Number.isInteger(size)||size<1||size>96||
      typeof color!=='string'||!(/^[0-9a-f]{6}$/i.test(color)||color==='auto'))return null;
  return {style,size,color:color==='auto'?color:color.toUpperCase()};
}
export function normalBorders(v:unknown):CellBorders|null{
  if(!v||typeof v!=='object')return null;const o:CellBorders={};
  for(const s of CELL_SIDES){const b=normalBorder((v as CellBorders)[s]);if(b)o[s]=b;}
  return Object.keys(o).length?o:null;
}
export function bordersData(b:CellBorders):string{
  return CELL_SIDES.map(s=>{const v=normalBorder(b[s]);return v?[v.style,v.size,v.color].join(':'):'-';}).join(',');
}
export function parseBorders(v:unknown):CellBorders|null{
  if(typeof v!=='string')return null;const p=v.split(',');if(p.length!==4)return null;
  const o:CellBorders={};
  for(let i=0;i<4;i++){
    if(p[i]==='-')continue;
    const fields=p[i].split(':');if(fields.length!==3)return null;
    const [style,size,color]=fields;
    // The packed HTML representation is decimal, not JavaScript number syntax.
    // Even a disabled edge must have a complete and valid serialized record.
    if(!/^\d+$/.test(size)||Number(size)>96||!(/^[0-9a-f]{6}$/i.test(color)||color==='auto'))return null;
    const b=normalBorder({style,size:Number(size),color});if(!b)return null;o[CELL_SIDES[i]]=b;
  }
  return Object.keys(o).length?o:null;
}
export function customBorders(b:CellBorders):CellBorders|null{
  const o:CellBorders={};for(const s of CELL_SIDES){const edge=b[s];if(edge&&!(edge.style==='single'&&edge.size===4&&edge.color==='999999'))o[s]=edge;}
  return Object.keys(o).length?o:null;
}
export function borderCss(b:CellBorder):string{
  return b.style==='none'?'none':`${b.size/8}pt ${b.style==='single'?'solid':b.style} ${b.color==='auto'?'#000000':'#'+b.color}`;
}
export function rowHeight(v:unknown):number|null{
  const n=typeof v==='number'||typeof v==='string'&&/^\d+$/.test(v)?Number(v):NaN;
  return Number.isInteger(n)&&n>0&&n<=31680?n:null;
}
