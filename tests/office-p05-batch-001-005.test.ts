import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,newSheet,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {newDeck} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
async function formulas(cases:[string,number|string|boolean][]) {
 const wb=newWorkbook(), other=newSheet('Dane 2'); wb.sheets.push(other);
 setCell(other,0,0,{f:'1/0'});setCell(other,1,0,{v:12});
 wb.names=[{name:'MyRef',ref:"'Dane 2'!A1"}];
 cases.forEach(([f],i)=>setCell(wb.sheets[0],i,2,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,want],i)=>{const v=e.value(0,i,2);expect(typeof want==='string'?String(v):v).toBe(want);});};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-001 ISREF recognizes actual references without evaluating referenced errors',async()=>{
 await formulas([['ISREF(MyRef)',true],["ISREF('Dane 2'!A1:B2)",true],['ISREF(A1:XFD1048576)',true],['ISREF(Missing!A1)',false],['ISREF("A1")',false],['ISREF(1+2)',false]]);
});
it('P05-002 ISFORMULA checks actual cell metadata including error-valued formulas',async()=>{
 await formulas([['ISFORMULA(MyRef)',true],["ISFORMULA('Dane 2'!A2)",false],['ISFORMULA(A1)',false],["ISFORMULA('Dane 2'!A1:B2)",true]]);
});
it('P05-003 N converts numbers and booleans but not numeric strings and propagates errors',async()=>{
 await formulas([['N(12.5)',12.5],['N(TRUE())',1],['N(FALSE())',0],['N("12")',0],['N(A1)',0],['N(1/0)','#DZIEL/0!']]);
});
it('P05-004 T preserves text, clears nontext and propagates errors',async()=>{
 await formulas([['T("001")','001'],['T(12)',''],['T(TRUE())',''],['T(A1)',''],['T(1/0)','#DZIEL/0!']]);
});
it('P05-005 ODP refuses a native embedded chart without a usable image preview',async()=>{
 const deck=newDeck();deck.slides[0].els=[{id:'shape',type:'rect',x:10,y:20,w:200,h:100}];
 const zip=await JSZip.loadAsync(await exportOdp(deck));
 const xml=await zip.file('content.xml')!.async('string');
 const frame='<draw:frame svg:x="1cm" svg:y="1cm" svg:width="4cm" svg:height="3cm"><draw:object xlink:href="./Object 1"/></draw:frame>';
 const changed=xml.replace('</draw:page>',frame+'</draw:page>');expect(changed).not.toBe(xml);
 zip.file('content.xml',changed);
 zip.file('Object 1/content.xml','<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:body><office:chart/></office:body></office:document-content>');
 await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/osadzony obiekt ODP/);
});
