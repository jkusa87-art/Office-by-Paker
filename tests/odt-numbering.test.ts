import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import JSZip from 'jszip';
import {readFileSync,writeFileSync} from 'node:fs';
import {createExtensions} from '../src/writer/extensions';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';

function json(content:string){
  const ed=new Editor({extensions:createExtensions(),content});
  try {return ed.getJSON() as any;} finally {ed.destroy();}
}
const item=(t:string,attrs='')=>'<text:list-item '+attrs+'><text:p>'+t+'</text:p></text:list-item>';
const list=(body:string,attrs='')=>'<text:list text:style-name="L2" '+attrs+'>'+body+'</text:list>';
async function fixture(body:string,modify=(s:string)=>s){
  const z=await JSZip.loadAsync(await exportOdt(json('<p>MARK</p>')));
  const xml=await z.file('content.xml')!.async('string');
  z.file('content.xml',modify(xml.replace(/<text:p[^>]*>MARK<\/text:p>/,body)));
  const div=document.createElement('div');
  div.innerHTML=(await importOdt(await z.generateAsync({type:'uint8array'}))).html;
  return div;
}
it('keeps explicit first numbers and alphabetic types in Writer',async()=>{
  const data=await exportOdt(json('<ol start="4" type="a"><li><p>Alfa</p></li><li><p>Beta</p></li></ol>'));
  if(process.env.OBP_LIST_SAMPLE)writeFileSync('../list199.odt',data);
  const bytes=process.env.OBP_LIST_COMPARE?readFileSync('../lo199/list199.odt'):data;
  const content=json((await importOdt(bytes)).html).content[0];
  expect(content.attrs.start).toBe(4);
  expect(content.attrs.type).toBe('a');
});
it('does not turn a list header into a numbered item',async()=>{
  const div=await fixture(list('<text:list-header><text:p>Plan</text:p></text:list-header>'+item('A')));
  expect(div.firstElementChild?.textContent).toBe('Plan');
  expect(div.querySelectorAll('li')).toHaveLength(1);
});
it('honors a restart inside an ordered list',async()=>{
  const div=await fixture(list(item('A')+item('B','text:start-value="7"')+item('C')));
  expect(Array.from(div.querySelectorAll('ol'),x=>x.start)).toEqual([1,7]);
});
it('continues a named earlier list even with an unrelated list in between',async()=>{
  const div=await fixture(list(item('A','text:start-value="5"'),'xml:id="first"')+list(item('B'))+list(item('C'),'text:continue-list="first"'));
  expect(div.querySelectorAll('ol')[2].start).toBe(6);
});
it('continues numbering across intervening paragraphs',async()=>{
  const div=await fixture(list(item('A')+item('B'))+'<text:p>Opis</text:p>'+list(item('C'),'text:continue-numbering="true"'));
  expect(div.querySelectorAll('ol')[1].start).toBe(3);
});
it('uses a style-level starting number',async()=>{
  const div=await fixture(list(item('A')),x=>x.replace('list-level-style-number text:level="1"','list-level-style-number text:level="1" text:start-value="9"'));
  expect(div.querySelector('ol')!.start).toBe(9);
});
it('inherits the correct mixed list level without a repeated style name',async()=>{
  const inner='<text:list>'+item('B')+'</text:list>';
  const div=await fixture(list('<text:list-item><text:p>A</text:p>'+inner+'</text:list-item>'),
    x=>x.replace(/<text:list-level-style-number text:level="2".*?<\/text:list-level-style-number>/,'<text:list-level-style-bullet text:level="2" text:bullet-char="•"/>'));
  expect(div.querySelector('ol li ul')?.textContent).toBe('B');
});
it('does not mutate nested list styles during export',async()=>{
  const doc=json('<ol data-ls="legal"><li><p>A</p><ol><li><p>B</p></li></ol></li></ol>');
  const old=JSON.stringify(doc);
  await exportOdt(doc);
  expect(JSON.stringify(doc)).toBe(old);
});
it('preserves numbered-paragraph contents and counters across ordinary paragraphs',async()=>{
  const para=(body:string,attrs='')=>'<text:numbered-paragraph text:list-id="same" text:level="1" text:style-name="L2" '+attrs+'><text:p>'+body+'</text:p></text:numbered-paragraph>';
  const div=await fixture(para('A','text:start-value="4"')+'<text:p>Opis</text:p>'+para('B'));
  expect(div.textContent).toBe('AOpisB');
  expect(Array.from(div.querySelectorAll('ol'),x=>x.start)).toEqual([4,5]);
});
it('recovers list style when only the continuation target is given',async()=>{
  const div=await fixture(list(item('A'),'xml:id="ref"')+'<text:list text:continue-list="ref">'+item('B')+'</text:list>');
  expect(div.querySelectorAll('ol')[1]?.start).toBe(2);
});
it.each(['A','i','I'])('retains explicit single level style %s',async type=>{
  const data=await exportOdt(json('<ol type="'+type+'"><li><p>Alfa</p></li></ol>'));
  const content=json((await importOdt(data)).html).content[0];
  expect(content.attrs.type).toBe(type);
});
