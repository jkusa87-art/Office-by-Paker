import type {Editor} from '@tiptap/core';
import {Fragment, type Node as ModelNode} from '@tiptap/pm/model';
import {CellSelection,TableMap} from '@tiptap/pm/tables';
import {AllSelection,Selection,TextSelection} from '@tiptap/pm/state';
import {toast} from '../ui';
import {transformTable,tableToParagraphs,paragraphsToTable,type TableOperation,type TableSeparator} from './tableOperationsModel';

function context(editor:Editor){
 const {selection}=editor.state;
 const $from=selection instanceof CellSelection?selection.$anchorCell:selection.$from;
 let depth=$from.depth;
 while(depth>0&&$from.node(depth).type.name!=='table')depth--;
 if(!depth)return null;
 const table=$from.node(depth),start=$from.start(depth),map=TableMap.get(table);
 let cellPos:number;
 if(selection instanceof CellSelection)cellPos=$from.pos;
 else{
  let d=$from.depth;while(d>depth&&!['tableCell','tableHeader'].includes($from.node(d).type.name))d--;
  if(d<=depth)return null;cellPos=$from.before(d);
 }
 const relative=cellPos-start;
 if(!map.map.includes(relative))return null;
 const rect=map.findCell(relative);
 return {table,start,map,depth,$from,row:rect.top,column:rect.left,cellPos};
}
function live(editor:Editor){return !editor.isDestroyed&&editor.isEditable;}
function changingAllowed(editor:Editor,root:HTMLElement){
 if(!live(editor))return false;
 if((editor.storage as any).trackChanges?.enabled){toast(root,'Wyłącz śledzenie zmian przed przebudową tabeli.');return false;}
 return true;
}
export function selectTablePart(editor:Editor,part:'row'|'column'|'all'){
 if(editor.isDestroyed)return false;
 const c=context(editor);if(!c)return false;
 const {map,start,row,column}=c;
 const first=part==='column'?column:part==='row'?row*map.width:0;
 const last=part==='column'?(map.height-1)*map.width+column:part==='row'?(row+1)*map.width-1:map.map.length-1;
 if(!map.map[first]||!map.map[last])return false;
 const $a=editor.state.doc.resolve(start+map.map[first]),$b=editor.state.doc.resolve(start+map.map[last]);
 if(!$a.nodeAfter||!$b.nodeAfter||!['tableCell','tableHeader'].includes($a.nodeAfter.type.name)||!['tableCell','tableHeader'].includes($b.nodeAfter.type.name))return false;
 const selection=part==='column'?CellSelection.colSelection($a,$b):part==='row'?CellSelection.rowSelection($a,$b):new CellSelection($a,$b);
 editor.view.dispatch(editor.state.tr.setSelection(selection).scrollIntoView());editor.view.focus();return true;
}
function replaceTable(editor:Editor,c:NonNullable<ReturnType<typeof context>>,node:ModelNode,row:number,column:number){
 const {tr}=editor.state;
 const parent=c.$from.node(c.depth-1),index=c.$from.index(c.depth-1);
 if(!parent.canReplace(index,index+1,Fragment.from(node)))return false;
 tr.replaceWith(c.start-1,c.start-1+c.table.nodeSize,node);
 const map=TableMap.get(node),pos=c.start+map.map[row*map.width+column];
 tr.setSelection(Selection.near(tr.doc.resolve(pos+1),1)).scrollIntoView();editor.view.dispatch(tr);editor.view.focus();return true;
}
export function operateTable(editor:Editor,root:HTMLElement,op:TableOperation){
 if(!changingAllowed(editor,root))return false;
 const c=context(editor);if(!c)return false;
 // The actual DOM includes current total table width or row heights, even
 // when the doc has automatic widths. clientWidth ignores browser zoom.
 let measure: number|undefined;
 if(op==='equal-width'||op==='equal-height'){
  const dom=editor.view.nodeDOM(c.start-1);
  const el=dom instanceof HTMLElement?(dom.matches('table')?dom:dom.querySelector('table')):null;
  if(!el)return false;
  if(op==='equal-width')measure=el.clientWidth;
  else if(el instanceof HTMLTableElement){measure=Array.from(el.rows).reduce((max,r)=>Math.max(max,r.offsetHeight),0)*15;}
 }
 const result=transformTable(c.table.toJSON(),c,op,measure);
 if(!result){toast(root,'Nie można wykonać tej operacji w bieżącym układzie tabeli.');return false;}
 return replaceTable(editor,c,editor.schema.nodeFromJSON(result.table),result.row,result.column);
}
export function convertTableToText(editor:Editor,root:HTMLElement,separator:TableSeparator='\t'){
 if(!changingAllowed(editor,root))return false;
 const c=context(editor);if(!c)return false;
 const source=tableToParagraphs(c.table.toJSON(),separator);
 if(!source){toast(root,'Do konwersji potrzebna jest prostokątna tabela bez scaleń, wybranego separatora w komórkach i wieloakapitowych komórek oraz ze zgodnym układem akapitów w każdym wierszu.');return false;}
 const nodes=Fragment.fromArray(source.map(n=>editor.schema.nodeFromJSON(n)));
 const parent=c.$from.node(c.depth-1),index=c.$from.index(c.depth-1);
 if(!parent.canReplace(index,index+1,nodes))return false;
 const tr=editor.state.tr.replaceWith(c.start-1,c.start-1+c.table.nodeSize,nodes);
 tr.setSelection(Selection.near(tr.doc.resolve(c.start),1)).scrollIntoView();editor.view.dispatch(tr);editor.view.focus();return true;
}
export function convertTextToTable(editor:Editor,root:HTMLElement,separator:TableSeparator='\t'){
 if(!changingAllowed(editor,root))return false;
 const {selection,doc}=editor.state;
 let first:number,last:number,from:number,to:number,base=0,parent=doc;
 if(selection instanceof AllSelection){first=0;last=doc.childCount-1;from=0;to=doc.content.size;}
 else{
  // Akapity fragmentu pionowego lub poziomego leżą o poziom głębiej.
  base=selection.$from.depth===2&&selection.$to.depth===2&&selection.$from.node(1).type.name==='pageSection'&&selection.$from.before(1)===selection.$to.before(1)?1:0;
  if(!(selection instanceof TextSelection)||selection.empty||selection.$from.depth!==base+1||selection.$to.depth!==base+1){toast(root,'Zaznacz pełne akapity do konwersji.');return false;}
  const {$from,$to}=selection;first=$from.index(base);last=$to.index(base);parent=$from.node(base);
  if($from.pos!==$from.start(base+1)||$to.pos!==$to.end(base+1)){toast(root,'Zaznacz pełne akapity do konwersji.');return false;}
  from=$from.before(base+1);to=$to.after(base+1);
 }
 const source=paragraphsToTable(Array.from({length:last-first+1},(_,i)=>parent.child(first+i).toJSON()),separator);
 if(!source){toast(root,'Zaznacz pełne wiersze z jednakową liczbą kolumn rozdzielonych wybranym separatorem.');return false;}
 const table=editor.schema.nodeFromJSON(source);
 if(!parent.canReplace(first,last+1,Fragment.from(table)))return false;
 const tr=editor.state.tr.replaceWith(from,to,table);
 tr.setSelection(Selection.near(tr.doc.resolve(from+1),1)).scrollIntoView();editor.view.dispatch(tr);editor.view.focus();return true;
}
