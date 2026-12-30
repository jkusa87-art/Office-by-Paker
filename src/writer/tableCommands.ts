import type {Editor} from '@tiptap/core';
import type {Node as PMNode} from '@tiptap/pm/model';
import {Selection, type Transaction} from '@tiptap/pm/state';
import {CellSelection} from '@tiptap/pm/tables';
import {closeHistory} from '@tiptap/pm/history';
import {CELL_SIDES,normalPadding,normalBorders,paddingValue,rowHeight,normalBorder,noCellBorder,type CellSide,type CellPadding,type CellBorders} from '../io/table-format';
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
export async function editCellPadding(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c)return false;
 const old=normalPadding(c.cells[0].node.attrs.cellPadding);
 const result=await dialog(root,'Marginesy komórek',CELL_SIDES.map(side=>({label:names[side]+' (pt; puste = domyślne)',value:old?.[side]==null?'':String(old[side]!/20)})));
 if(!result||!current(ed,root,c))return false;
 const padding:CellPadding={};
 for(let i=0;i<4;i++){
  if(!result[i].trim())continue;
  const n=pt(result[i]);const v=n===null?null:paddingValue(Math.round(n*20));
  if(v===null){toast(root,'Nieprawidłowy margines komórki.');return false;}
  padding[CELL_SIDES[i]]=v;
 }
 return apply(ed,root,c,c.cells,()=>({cellPadding:Object.keys(padding).length?padding:null}));
}
export async function editCellBorders(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c)return false;
 const border=normalBorders(c.cells[0].node.attrs.cellBorders)?.top;
 const result=await dialog(root,'Obramowanie krawędzi komórek',[
  {label:'Krawędź',value:'Góra',options:CELL_SIDES.map(s=>names[s])},
  {label:'Styl',value:'Ciągły',options:['Domyślny','Brak','Ciągły','Podwójny','Przerywany','Kropkowany']},
  {label:'Grubość (pt)',value:String(border?.size?border.size/8:0.5)},
  {label:'Kolor (#RRGGBB lub auto)',value:border?.color&&border.color!=='auto'?'#'+border.color:'auto'}
 ]);
 if(!result||!current(ed,root,c))return false;
 const side=CELL_SIDES.find(s=>names[s]===result[0]);
 const style=({Brak:'none',Ciągły:'single',Podwójny:'double',Przerywany:'dashed',Kropkowany:'dotted'} as Record<string,string>)[result[1]];
 const reset=result[1]==='Domyślny';
 const n=pt(result[2]);
 const color=result[3].trim().replace(/^#/,'');
 const value=style==='none'?normalBorder(noCellBorder):normalBorder({style,size:n===null?0:Math.round(n*8),color});
 if(!side||(!reset&&!value)){toast(root,'Nieprawidłowe obramowanie komórki.');return false;}
 return apply(ed,root,c,c.cells,node=>{
  const edges:CellBorders=node.attrs.bd==='none'?Object.fromEntries(CELL_SIDES.map(s=>[s,{...noCellBorder}])):{...normalBorders(node.attrs.cellBorders)};
  if(reset)delete edges[side];else edges[side]=value!;
  return {bd:null,cellBorders:Object.keys(edges).length?edges:null};
 });
}
export async function editCellDirection(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c)return false;
 const result=await dialog(root,'Kierunek tekstu komórek',[{label:'Kierunek',value:c.cells[0].node.attrs.cellDirection==='vertical-rl'?'Pionowy':'Poziomy',options:['Poziomy','Pionowy']}]);
 if(!result||!['Poziomy','Pionowy'].includes(result[0]))return false;
 return apply(ed,root,c,c.cells,()=>({cellDirection:result[0]==='Pionowy'?'vertical-rl':'horizontal-tb'}));
}
export async function editTableRowHeight(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c||!c.rows.length)return false;
 const old=c.rows[0].node.attrs;
 const result=await dialog(root,'Wysokość zaznaczonych wierszy',[
  {label:'Wysokość (pt; puste = automatyczna)',value:old.rowHeight?String(old.rowHeight/20):''},
  {label:'Tryb',value:old.rowHeightMode==='exact'?'Dokładna':'Minimalna',options:['Minimalna','Dokładna']}
 ]);
 if(!result||!current(ed,root,c))return false;
 const automatic=!result[0].trim();
 const n=pt(result[0]),h=n===null?null:rowHeight(Math.round(n*20));
 if((!automatic&&h===null)||!['Minimalna','Dokładna'].includes(result[1])){toast(root,'Nieprawidłowa wysokość wiersza.');return false;}
 return apply(ed,root,c,c.rows,()=>({rowHeight:automatic?null:h,rowHeightMode:automatic?null:result[1]==='Dokładna'?'exact':'minimum'}));
}
export async function editTableRowSplit(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed);if(!c||!c.rows.length)return false;
 const result=await dialog(root,'Podział wierszy między stronami',[{label:'Podział',value:c.rows.every(r=>r.node.attrs.rowSplit===true)?'Zezwalaj':'Nie zezwalaj',options:['Zezwalaj','Nie zezwalaj']}]);
 if(!result||!['Zezwalaj','Nie zezwalaj'].includes(result[0]))return false;
 return apply(ed,root,c,c.rows,()=>({rowSplit:result[0]==='Zezwalaj'?true:null}));
}
