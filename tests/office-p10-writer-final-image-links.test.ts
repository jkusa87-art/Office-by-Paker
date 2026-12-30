import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
const PNG='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
it('DOCX and ODT export and reimport external and local hyperlinks attached to images',async()=>{
 const links=['https://example.com/image?x=1&y=2','#Bookmark'];
 const doc={type:'doc',content:[{type:'paragraph',content:links.map((href,i)=>({type:'image',attrs:{src:PNG,alt:`pic${i}`,width:40,height:40},marks:[{type:'link',attrs:{href}}]}))}]};
 for (const [save,open,path,element] of [[exportDocx,importDocx,'word/document.xml','w:hyperlink'],[exportOdt,importOdt,'content.xml','draw:a']] as const){
  const bytes=await save(doc,'Linked images');const xml=await (await JSZip.loadAsync(bytes)).file(path)!.async('string');
  expect(xml.match(new RegExp('<'+element+'(?:\\s|>)','g'))).toHaveLength(2);
  const root=document.createElement('div');root.innerHTML=(await open(bytes)).html;
  expect(Array.from(root.querySelectorAll('a img'),img=>[img.parentElement?.getAttribute('href'),img.getAttribute('alt')])).toEqual(links.map((link,i)=>[link,`pic${i}`]));
 }
});
