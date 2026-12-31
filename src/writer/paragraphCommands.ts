import type {Editor} from '@tiptap/core';
import type {Node as PMNode} from '@tiptap/pm/model';
import {Selection} from '@tiptap/pm/state';
import {closeHistory} from '@tiptap/pm/history';
import {dialog,toast} from '../ui';
import {askParagraphBorder} from './objects';

type Key='pbd'|'direction'|'pbg'|'widowControl'|'contextualSpacing';
type Value=string|boolean|null;
type Target={pos:number;node:PMNode};
type Capture={doc:PMNode;selection:Selection;targets:Target[]};
function capture(ed:Editor,root:HTMLElement):Capture|null{
 if(ed.isDestroyed||!ed.isEditable||!root.isConnected)return null;
 const {doc,selection}=ed.state;
 const targets=new Map<number,Target>();
 for(const {$from,$to} of selection.ranges)doc.nodesBetween($from.pos,$to.pos,(node,pos)=>{
  if(node.type.name!=='paragraph'&&node.type.name!=='heading')return true;
  targets.set(pos,{pos,node});return false;
 });
 return targets.size?{doc,selection,targets:[...targets.values()]}:null;
}
function current(ed:Editor,root:HTMLElement,c:Capture):boolean{
 return !ed.isDestroyed&&ed.isEditable&&root.isConnected&&ed.state.doc===c.doc&&ed.state.selection.eq(c.selection);
}
function apply(ed:Editor,root:HTMLElement,c:Capture,key:Key,value:Value):boolean{
 if(!current(ed,root,c))return false;
 const tr=ed.state.tr;
 for(const {pos,node} of c.targets){
  if(node.attrs[key]!==value)tr.setNodeMarkup(pos,undefined,{...node.attrs,[key]:value});
 }
 if(!tr.docChanged)return true;
 tr.setSelection(Selection.fromJSON(tr.doc,c.selection.toJSON()));
 ed.view.dispatch(closeHistory(tr));
 return true;
}
async function choose(ed:Editor,root:HTMLElement,key:Key,title:string,choices:ReadonlyArray<readonly [string,Value]>):Promise<boolean>{
 const c=capture(ed,root);if(!c)return false;
 const initial=c.targets[0].node.attrs[key];
 const same=c.targets.every(t=>t.node.attrs[key]===initial);
 const value=same?choices.find(([,v])=>v===initial)?.[0]??'Bez zmian':'Bez zmian';
 const result=await dialog(root,title,[{label:title,value,options:['Bez zmian',...choices.map(([label])=>label)]}]);
 if(!result||!current(ed,root,c))return false;
 if(result[0]==='Bez zmian')return true;
 const chosen=choices.find(([label])=>label===result[0]);
 return chosen?apply(ed,root,c,key,chosen[1]):false;
}
export async function editParagraphFrame(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed,root);if(!c)return false;
 const value=await askParagraphBorder(root,c.targets[0].node.attrs.pbd);
 return value!==undefined&&apply(ed,root,c,'pbd',value);
}
export function editParagraphDirection(ed:Editor,root:HTMLElement){
 return choose(ed,root,'direction','Kierunek akapitu',[['Domyślny',null],['Od lewej do prawej','ltr'],['Od prawej do lewej','rtl']]);
}
export function editParagraphWidows(ed:Editor,root:HTMLElement){
 return choose(ed,root,'widowControl','Kontrola wdów i sierot',[['Domyślna',null],['Włączona',true],['Wyłączona',false]]);
}
export function editParagraphContextSpacing(ed:Editor,root:HTMLElement){
 return choose(ed,root,'contextualSpacing','Odstępy akapitów tego samego stylu',[['Domyślne',null],['Nie dodawaj odstępu',true],['Zachowaj odstęp',false]]);
}
export async function editParagraphBackground(ed:Editor,root:HTMLElement):Promise<boolean>{
 const c=capture(ed,root);if(!c)return false;
 const old=c.targets[0].node.attrs.pbg;
 const same=c.targets.every(t=>t.node.attrs.pbg===old);
 const result=await dialog(root,'Tło akapitu',[
  {label:'Operacja',value:'Bez zmian',options:['Bez zmian','Ustaw kolor','Usuń tło']},
  {label:'Kolor (#RRGGBB)',value:same&&typeof old==='string'?old:'#ffff00'}
 ]);
 if(!result||!current(ed,root,c))return false;
 if(result[0]==='Bez zmian')return true;
 if(result[0]==='Usuń tło')return apply(ed,root,c,'pbg',null);
 const color=result[1].trim();
 if(result[0]!=='Ustaw kolor'||!/^#[0-9a-f]{6}$/i.test(color)){toast(root,'Nieprawidłowy kolor tła akapitu.');return false;}
 return apply(ed,root,c,'pbg',color.toLowerCase());
}
