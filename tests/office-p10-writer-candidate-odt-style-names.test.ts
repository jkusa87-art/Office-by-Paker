import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
it('ODT uses distinct custom style identifiers without stripping display-name punctuation',async()=>{
 const names=['A-B','AB','A-B','Title & "special"','A_20_B','Standard'];
 const bytes=await exportOdt({type:'doc',content:names.map((sname,i)=>({type:'paragraph',attrs:{sname},content:[{type:'text',text:`p${i}`}]}))},'Styles');
 const zip=await JSZip.loadAsync(bytes),styles=await zip.file('styles.xml')!.async('string');
 const ids=Array.from(styles.matchAll(/style:name="(PakerNamed\d+)"/g),m=>m[1]);
 expect(ids).toHaveLength(5);expect(new Set(ids).size).toBe(5);
 const root=document.createElement('div');root.innerHTML=(await importOdt(bytes)).html;
 expect(Array.from(root.querySelectorAll('p')).map(p=>p.dataset.sname)).toEqual(names);
});
