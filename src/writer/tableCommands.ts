import { tableLayout, tableTwips, tableWidthValue, type TableAlignment, type TableWidthMode } from '../io/table-layout';
import type {Editor} from '@tiptap/core';
import type {Node as PMNode} from '@tiptap/pm/model';
import {Selection, type Transaction} from '@tiptap/pm/state';
import {CellSelection} from '@tiptap/pm/tables';
import {closeHistory} from '@tiptap/pm/history';
import {CELL_SIDES,normalPadding,normalBorders,paddingValue,rowHeight,normalBorder,noCellBorder,defaultCellBorder,type CellSide,type CellPadding,type CellBorders} from '../io/table-format';
import {dialog,toast} from '../ui';

type Target={pos:number;node:PMNode};
type Capture={doc:PMNode;selection:Selection;cells:Target[];rows:Target[]};
function capture(ed:Editor):Capture|null{
 if(ed.isDestroyed||!ed.isEditable)return null;
 const {doc,selection}=ed.state;
 const cells:Target[]=[],rows=new Map<number,Target>();
 const add=(node:PMNode,pos:number)=>{
  if(node.type.name!=='tableCell'&&node.type.name!=='tableHeader')return;
  cells.push({node,pos});
  const p=doc.resolve(pos);
  if(p.depth>0&&p.parent.type.name==='tableRow'){
   const rp=p.before(p.depth);rows.set(rp,{pos:rp,node:p.parent});
  }
 };
 if(selection instanceof CellSelection)selection.forEachCell(add);
 else{
  // Reject arbitrary text selections crossing cell boundaries; rectangular
  // multi-cell selections use the table plugin's CellSelection explicitly.
  const a=selection.$from,b=selection.$to;
  for(let d=a.depth;d>0;d--){
   const n=a.node(d);
   if(n.type.name!=='tableCell'&&n.type.name!=='tableHeader')continue;
   if(b.depth<d||b.before(d)!==a.before(d))return null;
   add(n,a.before(d));break;
  }
 }
 return cells.length?{doc,selection,cells,rows:[...rows.values()]}:null;
}
function current(ed:Editor,root:HTMLElement,c:Capture):boolean{
 return !ed.isDestroyed&&ed.isEditable&&root.isConnected&&ed.state.doc===c.doc&&ed.state.selection.eq(c.selection);
}
function apply(ed:Editor,root:HTMLElement,c:Capture,targets:Target[],attrs:(node:PMNode)=>Record<string,unknown>):boolean{
 if(!current(ed,root,c)||!targets.length)return false;
 const tr:Transaction=ed.state.tr;
 for(const {node,pos} of targets){
  const next={...node.attrs,...attrs(node)};
  if(JSON.stringify(next)!==JSON.stringify(node.attrs))tr.setNodeMarkup(pos,undefined,next);
 }
 if(!tr.docChanged)return true;
 tr.setSelection(Selection.fromJSON(tr.doc,c.selection.toJSON()));
 ed.view.dispatch(closeHistory(tr));
 return true;
}
const pt=(value:string):number|null=>{
 const t=value.trim().replace(',','.');
 if(!/^\d+(?:\.\d+)?$/.test(t))return null;
 const n=Number(t);return Number.isFinite(n)?n:null;
};
const names:Record<CellSide,string>={top:'Góra',right:'Prawa',bottom:'Dół',left:'Lewa'};
const KEEP='Bez zmian';
function shared<T>(targets:Target[],get:(node:PMNode)=>T):T|undefined{
 const first=get(targets[0].node);
 return targets.every(t=>Object.is(get(t.node),first))?first:undefined;
}
const kept=(s:string)=>s.trim()===KEEP;
export async function editCellPadding(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c)return false;
 const result=await dialog(root,'Marginesy komórek',CELL_SIDES.map(side=>{
  const old=shared(c.cells,node=>normalPadding(node.attrs.cellPadding)?.[side]??null);
  return {label:names[side]+' (pt; puste = domyślne; Bez zmian = zachowaj)',value:old===undefined?KEEP:old===null?'':String(old/20)};
 }));
 if(!result||!current(ed,root,c))return false;
 const changes:Partial<Record<CellSide,number|null>>={};
 for(let i=0;i<4;i++){
  const raw=result[i].trim();if(kept(raw))continue;
  if(!raw){changes[CELL_SIDES[i]]=null;continue;}
  const n=pt(raw);const v=n===null?null:paddingValue(Math.round(n*20));
  if(v===null){toast(root,'Nieprawidłowy margines komórki.');return false;}
  changes[CELL_SIDES[i]]=v;
 }
 return apply(ed,root,c,c.cells,node=>{
  const padding:CellPadding={...normalPadding(node.attrs.cellPadding)};
  for(const side of CELL_SIDES){
   if(!(side in changes))continue;
   if(changes[side]===null)delete padding[side];else padding[side]=changes[side]!;
  }
  return {cellPadding:Object.keys(padding).length?padding:null};
 });
}
export async function editCellBorders(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c)return false;
 // A user can choose any side after opening the dialog. Do not initialize
 // the other controls from the first cell's *top* side and overwrite an
 // unrelated selected edge. Neutral controls apply only explicit edits.
 const result=await dialog(root,'Obramowanie krawędzi komórek',[
  {label:'Krawędź',value:'Góra',options:CELL_SIDES.map(s=>names[s])},
  {label:'Styl',value:KEEP,options:[KEEP,'Domyślny','Brak','Ciągły','Podwójny','Przerywany','Kropkowany']},
  {label:'Grubość (pt; Bez zmian = zachowaj)',value:KEEP},
  {label:'Kolor (#RRGGBB, auto; Bez zmian = zachowaj)',value:KEEP}
 ]);
 if(!result||!current(ed,root,c))return false;
 const side=CELL_SIDES.find(s=>names[s]===result[0]);
 const style=({Ciągły:'single',Podwójny:'double',Przerywany:'dashed',Kropkowany:'dotted'} as const)[result[1] as 'Ciągły'|'Podwójny'|'Przerywany'|'Kropkowany'];
 const keepStyle=result[1]===KEEP,reset=result[1]==='Domyślny',off=result[1]==='Brak';
 const keepSize=kept(result[2]),keepColor=kept(result[3]);
 const n=pt(result[2]),size=n===null?null:Math.round(n*8),color=result[3].trim().replace(/^#/,'');
 if(!side||(!keepStyle&&!reset&&!off&&!style)||(!reset&&!off&&(!keepSize&&(size===null||size<1||size>96)||!keepColor&&!(/^[0-9a-f]{6}$/i.test(color)||color==='auto')))){
  toast(root,'Nieprawidłowe obramowanie komórki.');return false;
 }
 if(keepStyle&&keepSize&&keepColor)return true;
 return apply(ed,root,c,c.cells,node=>{
  const edges:CellBorders=node.attrs.bd==='none'?Object.fromEntries(CELL_SIDES.map(s=>[s,{...noCellBorder}])):{...normalBorders(node.attrs.cellBorders)};
  if(reset)delete edges[side];else if(off)edges[side]={...noCellBorder};else {
   const old=edges[side]??defaultCellBorder;
   // Merely resizing/recoloring must not make a disabled border visible.
   if(keepStyle&&old.style==='none')return {};
   const base=old.style==='none'?defaultCellBorder:old;
   edges[side]=normalBorder({style:keepStyle?base.style:style,size:keepSize?base.size:size,color:keepColor?base.color:color})!;
  }
  return {bd:null,cellBorders:Object.keys(edges).length?edges:null};
 });
}
export async function editCellDirection(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c)return false;
 const old=shared(c.cells,n=>n.attrs.cellDirection??null);
 const result=await dialog(root,'Kierunek tekstu komórek',[{label:'Kierunek',value:old===undefined?KEEP:old==='vertical-rl'?'Pionowy':old==='horizontal-tb'?'Poziomy':'Domyślny',options:[KEEP,'Domyślny','Poziomy','Pionowy']}]);
 if(!result||!current(ed,root,c)||![KEEP,'Domyślny','Poziomy','Pionowy'].includes(result[0]))return false;
 if(result[0]===KEEP)return true;
 return apply(ed,root,c,c.cells,()=>({cellDirection:result[0]==='Pionowy'?'vertical-rl':result[0]==='Poziomy'?'horizontal-tb':null}));
}
export async function editTableRowHeight(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c||!c.rows.length)return false;
 const oldHeight=shared(c.rows,n=>rowHeight(n.attrs.rowHeight));
 const oldMode=shared(c.rows,n=>n.attrs.rowHeightMode==='exact'?'Dokładna':'Minimalna');
 const result=await dialog(root,'Wysokość zaznaczonych wierszy',[
  {label:'Wysokość (pt; puste = automatyczna; Bez zmian = zachowaj)',value:oldHeight===undefined?KEEP:oldHeight===null?'':String(oldHeight/20)},
  {label:'Tryb',value:oldMode??KEEP,options:[KEEP,'Minimalna','Dokładna']}
 ]);
 if(!result||!current(ed,root,c))return false;
 const keepHeight=kept(result[0]),automatic=!result[0].trim();
 const n=pt(result[0]),h=n===null?null:rowHeight(Math.round(n*20));
 if((!keepHeight&&!automatic&&h===null)||![KEEP,'Minimalna','Dokładna'].includes(result[1])){toast(root,'Nieprawidłowa wysokość wiersza.');return false;}
 return apply(ed,root,c,c.rows,node=>{
  const height=keepHeight?rowHeight(node.attrs.rowHeight):automatic?null:h;
  return {rowHeight:height,rowHeightMode:height===null?null:result[1]===KEEP?node.attrs.rowHeightMode==='exact'?'exact':'minimum':result[1]==='Dokładna'?'exact':'minimum'};
 });
}
export async function editTableRowSplit(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c||!c.rows.length)return false;
 const old=shared(c.rows,n=>n.attrs.rowSplit===true);
 const result=await dialog(root,'Podział wierszy między stronami',[{label:'Podział',value:old===undefined?KEEP:old?'Zezwalaj':'Nie zezwalaj',options:[KEEP,'Zezwalaj','Nie zezwalaj']}]);
 if(!result||!current(ed,root,c)||![KEEP,'Zezwalaj','Nie zezwalaj'].includes(result[0]))return false;
 if(result[0]===KEEP)return true;
 return apply(ed,root,c,c.rows,()=>({rowSplit:result[0]==='Zezwalaj'?true:null}));
}

/** Single-step undo; fail closed if the modal's original table/selection changed. */
export async function editTableLayout(ed:Editor,root:HTMLElement):Promise<boolean>{
 if(ed.isDestroyed||!ed.isEditable)return false;
 const {doc,selection}=ed.state;
 const tableAt=($p:typeof selection.$from):Target|null=>{
  for(let d=$p.depth;d>0;d--)if($p.node(d).type.name==='table')return {node:$p.node(d),pos:$p.before(d)};
  if($p.nodeAfter?.type.name==='table')return {node:$p.nodeAfter,pos:$p.pos};
  return null;
 };
 const left=tableAt(selection.$from),right=tableAt(selection.$to);
 if(!left||!right||left.pos!==right.pos)return false;
 const a=tableLayout(left.node.attrs);
 const aligns={Domyślne:null,Lewo:'left',Środek:'center',Prawo:'right'} as const;
 const modes={Domyślna:null,'Stała (pt)':'fixed','Względna (%)':'percent'} as const;
 const bool=(v:unknown)=>v===true?'Tak':'Nie';
 const length=(v:number|null|undefined)=>v==null?'':String(v/20);
 const result=await dialog(root,'Układ tabeli',[
  {label:'Wyrównanie tabeli',options:Object.keys(aligns),value:Object.keys(aligns).find(k=>aligns[k as keyof typeof aligns]===a.tableAlign)??'Domyślne'},
  {label:'Tryb szerokości',options:Object.keys(modes),value:Object.keys(modes).find(k=>modes[k as keyof typeof modes]===a.tableWidthMode)??'Domyślna'},
  {label:'Wartość szerokości (pt lub %)',value:a.tableWidth==null?'':String(a.tableWidth/(a.tableWidthMode==='percent'?50:20))},
  {label:'Wcięcie od lewej (pt; puste = domyślne)',value:length(a.tableIndent)},
  {label:'Automatyczna szerokość kolumn (DOCX)',options:['Tak','Nie'],value:bool(a.tableAutoFit)},
  {label:'Kolejność komórek od prawej do lewej',options:['Tak','Nie'],value:bool(a.tableRTL)},
  {label:'Połowa odstępu między komórkami (pt, DOCX)',value:length(a.tableSpacing)},
  {label:'Z tabelą zachowaj kolejny blok (ODT)',options:['Tak','Nie'],value:bool(a.tableKeepNext)},
  {label:'Nie dziel tabeli pomiędzy wierszami (ODT)',options:['Tak','Nie'],value:bool(a.tableKeepTogether)},
  {label:'Odstęp przed tabelą (pt, ODT)',value:length(a.tableBefore)},
  {label:'Odstęp po tabeli (pt, ODT)',value:length(a.tableAfter)},
 ]);
 if(!result||ed.isDestroyed||!ed.isEditable||!root.isConnected||ed.state.doc!==doc||!selection.eq(ed.state.selection))return false;
 if(!Object.prototype.hasOwnProperty.call(aligns,result[0])||!Object.prototype.hasOwnProperty.call(modes,result[1])||
    [4,5,7,8].some(i=>!['Tak','Nie'].includes(result[i]))){toast(root,'Nieprawidłowy układ tabeli.');return false;}
 const align=aligns[result[0] as keyof typeof aligns] as TableAlignment|null,mode=modes[result[1] as keyof typeof modes] as TableWidthMode|null;
 const width=mode?tableWidthValue(Math.round((pt(result[2])??NaN)*(mode==='percent'?50:20)),mode):null;
 if(mode&&width==null){toast(root,'Nieprawidłowa szerokość tabeli.');return false;}
 const lengths=[3,6,9,10].map(i=>result[i].trim()?tableTwips(Math.round((pt(result[i])??NaN)*20)):null);
 if([3,6,9,10].some((i,j)=>result[i].trim()&&lengths[j]===null)){toast(root,'Nieprawidłowe wcięcie lub odstęp tabeli.');return false;}
 const next={...left.node.attrs,tableAlign:align,tableWidthMode:mode,tableWidth:width,tableIndent:lengths[0],
  tableAutoFit:result[4]==='Tak'?true:null,tableRTL:result[5]==='Tak'?true:null,tableSpacing:lengths[1],
  tableKeepNext:result[7]==='Tak'?true:null,tableKeepTogether:result[8]==='Tak'?true:null,tableBefore:lengths[2],tableAfter:lengths[3]};
 if(JSON.stringify(next)===JSON.stringify(left.node.attrs))return true;
 const tr=ed.state.tr.setNodeMarkup(left.pos,undefined,next);
 tr.setSelection(Selection.fromJSON(tr.doc,selection.toJSON()));
 ed.view.dispatch(closeHistory(tr));
 return true;
}

