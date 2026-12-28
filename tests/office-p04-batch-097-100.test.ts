import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,newSheet,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {newDeck} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';

function book(){
 const wb=newWorkbook(),other=newSheet('Dane 2');other.visibility='hidden';wb.sheets.push(other,newSheet('Trzeci'));
 wb.names=[{name:'MyRef',ref:"'Dane 2'!A1:B2"}];
 return wb;
}
it('P04-097 SHEET returns the current or referenced sheet number without evaluating the cell',async()=>{
 const wb=book();setCell(wb.sheets[1],0,0,{f:'1/0'});
 const cases:[string,number|string][]=[['SHEET()',1],['SHEET("DANE 2")',2],["SHEET('Dane 2'!A1)",2],['SHEET(MyRef)',2],['SHEET("Missing")','#N/D!'],['SHEET(Missing!A1)','#ADR!']];
 cases.forEach(([f],i)=>setCell(wb.sheets[0],i,2,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,v],i)=>{const x=e.value(0,i,2);expect(typeof v==='number'?x:String(x)).toBe(v);});};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P04-098 SHEETS counts hidden sheets and validates single-sheet references',async()=>{
 const wb=book();
 const cases:[string,number|string][]=[['SHEETS()',3],['SHEETS(MyRef)',1],['SHEETS(A1:XFD1048576)',1],['SHEETS(Missing!A1)','#ADR!'],['SHEETS("Dane 2")','#ADR!']];
 cases.forEach(([f],i)=>setCell(wb.sheets[0],i,2,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,v],i)=>{const x=e.value(0,i,2);expect(typeof v==='number'?x:String(x)).toBe(v);});};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P04-099 empty embedded ODP images do not silently become empty editable image objects',async()=>{
 const deck=newDeck();
 deck.media.m='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a+ZkAAAAASUVORK5CYII=';
 deck.slides[0].els=[{id:'image',type:'image',x:10,y:20,w:200,h:100,img:'m'}];
 const zip=await JSZip.loadAsync(await exportOdp(deck));
 const path=Object.keys(zip.files).find(p=>p.startsWith('Pictures/')&&!zip.files[p].dir)!;
 expect(path).toBeTruthy();zip.file(path,new Uint8Array());
 await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/pusty plik osadzony/);
});
it('P04-100 ODP rejects a negative object extent without forbidding negative positions',async()=>{
 const deck=newDeck();deck.slides[0].els=[{id:'shape',type:'rect',x:-10,y:20,w:200,h:100,fill:'#aaaaaa'}];
 const bytes=await exportOdp(deck);
 expect((await importOdp(bytes)).slides[0].els[0].x).toBeCloseTo(-10,1);
 const zip=await JSZip.loadAsync(bytes),xml=await zip.file('content.xml')!.async('string');
 const broken=xml.replace(/(<draw:custom-shape\b[^>]*svg:width=")[^"]+(")/,'$1-2cm$2');
 expect(broken).not.toBe(xml);zip.file('content.xml',broken);
 await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/wymiary obiektu ODP/);
});
