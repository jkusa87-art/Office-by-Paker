import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
it('uses distinct native Word style IDs for different custom style names',async()=>{
 const p=(sname:string,text:string)=>({type:'paragraph',attrs:{sname},content:[{type:'text',text}]});
 const json={type:'doc',content:[p('A-B','first'),p('AB','second'),p('A-B','third'),p('!!!','fourth')]};
 const blob=await exportDocx(json,'X');
 const zip=await JSZip.loadAsync(blob);
 const xml=await zip.file('word/document.xml')!.async('string');
 const style=(s:string)=>Array.from(s.matchAll(/<w:pStyle w:val="([^"]+)"\s*\/>/g),m=>m[1]).filter(x=>x.startsWith('S_'));
 const ids=style(xml);
 expect(ids).toHaveLength(4);expect(ids[0]).toBe(ids[2]);expect(new Set(ids).size).toBe(3);
 const imported=await importDocx(blob);
 expect(imported.html).toContain('data-sname="A-B"');
 expect(imported.html).toContain('data-sname="AB"');
 expect(imported.html).toContain('data-sname="!!!"');
});