import {Extension} from '@tiptap/core';
import {Plugin} from '@tiptap/pm/state';
import type {EditorView} from '@tiptap/pm/view';
import {TABLE_LAYOUT_DATA,tableLayoutFromData,tableLayoutData,tableLayoutCss,tableLayoutStyle,type TableLayoutKey,type TableLayout} from '../io/table-layout';

const keys=Object.keys(TABLE_LAYOUT_DATA) as TableLayoutKey[];
const cssKeys=['--paker-table-width','--paker-table-indent','--paker-table-spacing','--paker-table-before','--paker-table-after'];
function sync(view:EditorView):void{
 view.state.doc.descendants((node,pos)=>{
  if(node.type.name!=='table')return;
  // The resizable table extension uses a node-view wrapper, not renderHTML,
  // so apply the same safe attributes to the actual live table as well.
  const dom=view.nodeDOM(pos);
  if(!(dom instanceof HTMLElement))return;
  const table=dom.tagName==='TABLE'?dom:dom.querySelector('table');
  if(!(table instanceof HTMLTableElement))return;
  const data=tableLayoutData(node.attrs),css=tableLayoutCss(node.attrs as TableLayout);
  for(const name of Object.values(TABLE_LAYOUT_DATA)){
   if(name in data){if(table.getAttribute(name)!==data[name])table.setAttribute(name,data[name]);}else if(table.hasAttribute(name))table.removeAttribute(name);
  }
  for(const key of cssKeys){
   if(key in css){if(table.style.getPropertyValue(key)!==css[key])table.style.setProperty(key,css[key]);}else if(table.style.getPropertyValue(key))table.style.removeProperty(key);
  }
 });
}
export const TableLayoutFormat=Extension.create({
 name:'tableLayoutFormat',
 addGlobalAttributes(){
  const attributes=Object.fromEntries(keys.map(key=>[key,{
   default:null,
   parseHTML:(el:HTMLElement)=>tableLayoutFromData(el)[key]??null,
   renderHTML:(attrs:Record<string,unknown>)=>{
    const data=tableLayoutData(attrs),name=TABLE_LAYOUT_DATA[key];
    const out:Record<string,string>={};
    if(name in data)out[name]=data[name];
    // Tiptap merges style strings from independent attribute renderers.
    if(key==='tableWidth'){const style=tableLayoutStyle(attrs as TableLayout);if(style)out.style=style;}
    return out;
   },
  }]));
  return [{types:['table'],attributes}];
 },
 addProseMirrorPlugins(){
  return [new Plugin({
   view(view){sync(view);return {update(next,previous){if(!next.state.doc.eq(previous.doc))sync(next);}};},
  })];
 },
});
