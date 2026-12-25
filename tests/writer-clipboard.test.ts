import {readFileSync} from 'node:fs';
import {afterEach,it,expect,vi} from 'vitest';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';

afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();localStorage.clear();
  vi.unstubAllGlobals();vi.restoreAllMocks();
});
for (const proto of [Text.prototype,Range.prototype] as any[]) {
  proto.getClientRects=()=>[new DOMRect()];
  proto.getBoundingClientRect=()=>new DOMRect();
}
async function setup(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
  vi.stubGlobal('ClipboardEvent',class extends Event {});
  const root=document.body.appendChild(document.createElement('main'));
  await mountWriter(root,null);
  const doc=root.querySelector<HTMLElement>('.doc')!;
  const ed=(doc as HTMLElement & {editor:Editor}).editor;
  function paste(text:string,html='',image=false){
    const files=image?[new File(['test'],'preview.png',{type:'image/png'})]:[];
    const clipboardData={files,getData:(t:string)=>t==='text/plain'?text:t==='text/html'?html:''};
    doc.dispatchEvent(Object.assign(new Event('paste',{bubbles:true,cancelable:true}),{clipboardData}));
  }
  async function menu(plain=false){
    const search=root.querySelector<HTMLInputElement>('.menusearch')!;
    search.value=plain?'Wklej bez formatowania':'Wklej';
    search.dispatchEvent(new Event('input'));
    search.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}));
    await new Promise(r=>setTimeout(r,20));
  }
  return {ed,doc,paste,menu};
}
const tsv='Kod\tOpis\r\n0012\t"A\nB"\r\n';
const table='<table><tr><td bgcolor="#ffcc00">A</td><td style="background-color:#112233">B</td></tr><tr><td>1</td><td>2</td></tr></table>';

it('pastes a Calc text block as editable cells with line breaks',async()=>{
  const {doc,paste}=await setup();
  paste(tsv);
  expect(doc.querySelectorAll('td')).toHaveLength(4);
  expect(doc.querySelectorAll('td')[2].textContent).toBe('0012');
  expect(doc.querySelectorAll('td')[3].querySelector('br')).toBeTruthy();
});
it('keeps plain text blank paragraphs and avoids forced tables',async()=>{
  const {ed}=await setup();
  ed.view.pasteText('A\tB\n\nC\tD');
  expect(ed.state.doc.childCount).toBe(3);
  expect(ed.state.doc.firstChild?.type.name).toBe('paragraph');
});
it('prefers editable HTML cells to the preview image',async()=>{
  const {doc,paste}=await setup();
  paste('A\tB\n1\t2',table,true);
  expect(doc.querySelectorAll('td')).toHaveLength(4);
});
it('retains Calc fills from HTML',async()=>{
  const {doc,paste}=await setup();
  paste('',table);
  const cells=doc.querySelectorAll('td');
  expect(cells[0].style.backgroundColor).toBe('rgb(255, 204, 0)');
  expect(cells[1].style.backgroundColor).toBe('rgb(17, 34, 51)');
});
it('copies a document table as tabular clipboard text',async()=>{
  const {ed}=await setup();
  ed.commands.setContent(table);
  ed.commands.setNodeSelection(0);
  expect(ed.view.serializeForClipboard(ed.state.selection.content()).text).toBe('A\tB\n1\t2');
});
it('uses text clipboard access when rich clipboard API is unavailable',async()=>{
  const {menu,ed}=await setup();
  vi.stubGlobal('navigator',{userAgent:navigator.userAgent,platform:navigator.platform,clipboard:{readText:async()=> 'Tekst testowy'}});
  await menu();
  expect(ed.getText()).toContain('Tekst testowy');
});
it('reads tabular text through the paste menu',async()=>{
  const {menu,doc}=await setup();
  vi.stubGlobal('navigator',{userAgent:navigator.userAgent,platform:navigator.platform,clipboard:{read:async()=>[],readText:async()=>tsv}});
  await menu();
  expect(doc.querySelectorAll('td')).toHaveLength(4);
});

it('imports Calc header text color and paragraph alignment',async()=>{
  const {doc,paste}=await setup();
  const html=process.env.OBP_CALC_HTML ? readFileSync('../wizard145.html','utf8') :
    '<table><tr><td bgcolor="#2B6CB0" align="center"><b><font color="#FFFFFF">Data</font></b></td></tr></table>';
  paste('',html);
  const cell=doc.querySelector('td')!;
  expect(cell.style.backgroundColor).toBe('rgb(43, 108, 176)');
  expect(cell.querySelector('p')!.style.textAlign).toBe('center');
  expect(cell.querySelector('span')?.style.color).toBe('rgb(255, 255, 255)');
  if(process.env.OBP_CALC_HTML){
    expect(doc.querySelectorAll('td')).toHaveLength(20);
    expect(doc.textContent).toContain('29.02.2028');
    expect(doc.textContent).toContain('0012');
  }
});
it('preserves empty placeholders for merged cells when copying to Calc',async()=>{
  const {ed}=await setup();
  ed.commands.setContent('<table><tr><td colspan="2">AB</td></tr><tr><td>1</td><td>2</td></tr></table>');
  ed.commands.setNodeSelection(0);
  expect(ed.view.serializeForClipboard(ed.state.selection.content()).text).toBe('AB\t\n1\t2');
});
it('menu paste as plain text does not infer a table',async()=>{
  const {menu,doc}=await setup();
  vi.stubGlobal('navigator',{userAgent:navigator.userAgent,platform:navigator.platform,clipboard:{readText:async()=>tsv}});
  await menu(true);
  expect(doc.querySelector('table')).toBeNull();
  expect(doc.textContent).toContain('0012');
});
it('menu inserts an image when only PNG data is offered',async()=>{
  const {menu,doc}=await setup();
  const data={types:['image/png'],getType:async()=>new Blob(['test'],{type:'image/png'})};
  vi.stubGlobal('navigator',{userAgent:navigator.userAgent,platform:navigator.platform,clipboard:{read:async()=>[data]}});
  await menu();
  await vi.waitFor(()=>expect(doc.querySelector<HTMLImageElement>('img[src]')?.src).toMatch(/^data:image\/png/));
});
it('pastes a spreadsheet into an existing table without nesting tables',async()=>{
  const {ed,doc,paste}=await setup();
  ed.commands.setContent(table);
  ed.commands.setTextSelection(4);
  paste(tsv);
  expect(doc.querySelectorAll('table')).toHaveLength(1);
  expect(doc.querySelectorAll('td')[2].textContent).toBe('0012');
});
it('discards a delayed clipboard read after the user edits the document',async()=>{
  const {menu,ed}=await setup();
  let resolve!:(s:string)=>void;
  vi.stubGlobal('navigator',{userAgent:navigator.userAgent,platform:navigator.platform,clipboard:{
    readText:()=>new Promise<string>(r=>{resolve=r;})
  }});
  await menu(true);
  ed.commands.setContent('<p>Nowa treść</p>');
  resolve('Stary tekst');
  await new Promise(r=>setTimeout(r,5));
  expect(ed.getText()).toBe('Nowa treść');
});
