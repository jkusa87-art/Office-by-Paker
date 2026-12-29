import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {changeIndent} from '../src/writer/paragraph';
import {openSlideWizard} from '../src/slides/wizard';

it('P07-078: inclusive percentile interpolation avoids overflowing opposite-sign differences',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:-1e308});setCell(sh,1,0,{v:1e308});
 const cases:[string,number][]=[['PERCENTILE(A1:A2,0.5)',0],['PERCENTILE(A1:A2,0.25)',-5e307],['QUARTILE(A1:A2,3)',5e307],['PERCENTILE(A1:A2,0)',-1e308],['PERCENTILE(A1:A2,1)',1e308]];
 cases.forEach(([f],i)=>setCell(sh,i,1,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,want],i)=>expect(e.value(0,i,1)).toBe(want));};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P07-079: XLOOKUP supports explicitly omitted optional arguments, including reverse search',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [1,2,2].forEach((v,i)=>setCell(sh,i,0,{v}));[10,20,30].forEach((v,i)=>setCell(sh,i,1,{v}));
 const cases:[string,number|string][]=[['XLOOKUP(2,A1:A3,B1:B3,,,-1)',30],['XLOOKUP(2,A1:A3,B1:B3,,,)',20],['XLOOKUP(9,A1:A3,B1:B3,,0,1)','#N/D!'],['XLOOKUP(9,A1:A3,B1:B3,"missing",,1)','missing']];
 cases.forEach(([f],i)=>setCell(sh,i,3,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,want],i)=>{const v=e.value(0,i,3);expect(typeof want==='number'?v:String(v)).toBe(want);});};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P07-080: NPV rejects missing mandatory cash flows and singular discount rates',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 const cases:[string,number|string][]=[['NPV(0.1)','#ARG!'],['NPV()','#ARG!'],['NPV(-1,100)','#DZIEL/0!'],['NPV(0,20,30)',50],['NPV(0.1,110)',100]];
 cases.forEach(([f],i)=>setCell(sh,i,0,{f}));const e=new Evaluator(wb);
 cases.forEach(([,want],i)=>{const v=e.value(0,i,0);if(typeof want==='number')expect(v as number).toBeCloseTo(want,10);else expect(String(v)).toBe(want);});
});
it('P07-081: paragraph indentation never reverses direction with imported out-of-bounds values',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p data-il="15">A</p><p data-il="-2">B</p>'});
 const read=()=>{const out:number[]=[];ed.state.doc.descendants(n=>{if(n.type.name==='paragraph')out.push(n.attrs.indentLeft);});return out;};
 try{ed.commands.selectAll();expect(read()).toEqual([15,-2]);changeIndent(ed,1);expect(read()).toEqual([15,null]);ed.commands.undo();expect(read()).toEqual([15,-2]);changeIndent(ed,-1);expect(read()).toEqual([12,-2]);ed.commands.undo();expect(read()).toEqual([15,-2]);}finally{ed.destroy();}
});
it('P07-082: presentation wizard renders custom theme labels and IDs literally',()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));const apply=vi.fn();
 const id='theme" value="wrong',name='<b>Motyw & kolor</b>';
 try{openSlideWizard(root,[{id,name}],apply);const sel=root.querySelector<HTMLSelectElement>('#p-theme')!;
 expect(sel.options.length).toBe(2);expect(sel.options[1].value).toBe(id);expect(sel.options[1].textContent).toBe(name);expect(sel.querySelector('b')).toBeNull();
 sel.value=id;root.querySelector<HTMLButtonElement>('[data-x="draft"]')!.click();expect(apply).toHaveBeenCalledWith(expect.objectContaining({themeId:id}));
 }finally{window.dispatchEvent(new Event('paker:leave'));root.remove();vi.unstubAllGlobals();}
});
