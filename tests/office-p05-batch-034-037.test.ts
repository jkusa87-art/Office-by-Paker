import {afterEach,it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {colorToHex} from '../src/io/util';
import {newDeck,makeTable} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import JSZip from 'jszip';

const editors:Editor[]=[];
afterEach(()=>{editors.splice(0).forEach(ed=>ed.destroy());document.body.replaceChildren();});
function editor(content:string){const ed=new Editor({extensions:createExtensions(),content});editors.push(ed);return ed;}
function colors(ed:Editor){
 const out:string[]=[];
 ed.state.doc.descendants(n=>{if(n.type.name==='tableCell'||n.type.name==='tableHeader')out.push(String(n.attrs.bg??'').toUpperCase());});
 return out;
}
it('P05-034 basic named HTML colors remain editable cell backgrounds after DOCX and ODT round trips',async()=>{
 expect(colorToHex(' YeLLoW ')).toBe('FFFF00');
 expect(colorToHex('transparent')).toBeNull();
 expect(colorToHex('constructor')).toBeNull();
 const ed=editor('<table><tr><td bgcolor="yellow"><p>One</p></td><td style="background-color:navy"><p>Two</p></td></tr></table>');
 const expected=['#FFFF00','#000080'];
 expect(colors(ed)).toEqual(expected);
 expect(colors(editor((await importDocx(await exportDocx(ed.getJSON() as any))).html))).toEqual(expected);
 expect(colors(editor((await importOdt(await exportOdt(ed.getJSON() as any))).html))).toEqual(expected);
});
it('P05-035 PPTX and ODP reject table objects lacking rows instead of exporting them as rectangles',async()=>{
 const deck=newDeck(),t=makeTable(1,1);
 deck.slides[0].els=[t];
 t.cells=[];
 await expect(exportOdp(deck)).rejects.toThrow(/brak wierszy/);
 await expect(exportPptx(deck)).rejects.toThrow(/brak wierszy/);
 delete t.cells;
 await expect(exportOdp(deck)).rejects.toThrow(/brak wierszy/);
 await expect(exportPptx(deck)).rejects.toThrow(/brak wierszy/);
 t.cells=[['']];
 expect((await importOdp(await exportOdp(deck))).slides[0].els[0].cells).toEqual([['']]);
 expect((await importPptx(await exportPptx(deck))).slides[0].els[0].cells).toEqual([['']]);
});
it('P05-036 ODP nested slide table cannot be silently flattened or lost',async()=>{
 const deck=newDeck(),t=makeTable(1,1);t.cells=[['Parent']];
 deck.slides[0].els=[t];
 const zip=await JSZip.loadAsync(await exportOdp(deck));
 const xml=await zip.file('content.xml')!.async('string');
 expect(xml).toContain('<text:p>Parent</text:p>');
 zip.file('content.xml',xml.replace('<text:p>Parent</text:p>','<text:p>Parent</text:p><table:table table:name="Nested"><table:table-row><table:table-cell><text:p>Child</text:p></table:table-cell></table:table-row></table:table>'));
 await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/zagnieżdżona tabela ODP/);
});
it('P05-037 multiline PPTX table cells preserve CRLF and CR as separate editable paragraphs',async()=>{
 const deck=newDeck(),t=makeTable(1,2);
 t.cells=[['A\r\nB\rC','D\nE']];
 deck.slides[0].els=[t];
 const back=await importPptx(await exportPptx(deck));
 expect(back.slides[0].els[0].cells).toEqual([['A\nB\nC','D\nE']]);
 const od=await importOdp(await exportOdp(back));
 expect(od.slides[0].els[0].cells).toEqual([['A\nB\nC','D\nE']]);
});
