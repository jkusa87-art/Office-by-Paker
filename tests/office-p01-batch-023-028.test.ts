import {afterEach,expect,it} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {readRules,writeRules,condFor,validationAt,validateInput} from '../src/sheets/rules';
import {dialog} from '../src/ui';
import {makeTable,tableEdit} from '../src/slides/model';

const xml=(s:string)=>new DOMParser().parseFromString(s,'application/xml');
const empty=()=>newWorkbook().sheets[0];
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();});

it('P01-023: conditional formatting retains separate ranges without filling gaps',()=>{
 const sh=empty();
 readRules(xml('<worksheet><conditionalFormatting sqref=" A1:A2  C4:C5 "><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>3</formula></cfRule></conditionalFormatting></worksheet>'),null,sh);
 expect(sh.cf).toHaveLength(2);
 expect(condFor(sh,0,0,4)?.op).toBe('gt');
 expect(condFor(sh,4,2,4)?.op).toBe('gt');
 expect(condFor(sh,2,1,4)).toBeUndefined();
 expect(writeRules([sh]).sheetXml[0]).toContain('sqref="C4:C5"');
});

it('P01-024: data validation applies to every disjoint range, not just the first',()=>{
 const sh=empty();
 readRules(xml('<worksheet><dataValidations><dataValidation type="whole" operator="between" sqref="A1 A3:C4"><formula1>1</formula1><formula2>5</formula2></dataValidation></dataValidations></worksheet>'),null,sh);
 expect(sh.dv).toHaveLength(2);
 expect(validateInput(validationAt(sh,3,2)!,'6')).toBeTruthy();
 expect(validateInput(validationAt(sh,3,2)!,'4')).toBeNull();
 expect(validationAt(sh,1,0)).toBeUndefined();
 expect(writeRules([sh]).sheetXml[0]).toContain('sqref="A3:C4"');
});

it('P01-025: overlapping formatting honors the explicit XLSX priority',()=>{
 const sh=empty();
 readRules(xml('<worksheet><conditionalFormatting sqref="A1"><cfRule type="cellIs" priority="5" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="A1:A2"><cfRule type="cellIs" priority="1" operator="equal"><formula>5</formula></cfRule></conditionalFormatting></worksheet>'),null,sh);
 expect(condFor(sh,0,0,5)?.op).toBe('eq');
 expect(condFor(sh,0,0,6)?.op).toBe('gt');
});

it('P01-026: literal contains searches export wildcard characters escaped and numeric text quoted',()=>{
 const sh=empty();
 sh.cf=[{r1:0,c1:0,r2:0,c2:0,op:'contains',v1:'*?~"'},
        {r1:1,c1:0,r2:1,c2:0,op:'contains',v1:'007'}];
 const d=xml('<worksheet>'+writeRules([sh]).sheetXml[0]+'</worksheet>');
 const formulas=Array.from(d.getElementsByTagName('formula')).map(f=>f.textContent);
 expect(formulas).toEqual(['NOT(ISERROR(SEARCH("~*~?~~""",A1)))','NOT(ISERROR(SEARCH("007",A2)))']);
});

it('P01-027: common dialogs are keyboard accessible and cancel cleanly on navigation',async()=>{
 const root=document.body.appendChild(document.createElement('main'));
 const origin=root.appendChild(document.createElement('button'));origin.focus();
 const p=dialog(root,'Opcje',[{label:'Wybór',value:'a',options:['a','b']}]);
 const form=root.querySelector('form')!;
 expect(form.getAttribute('aria-modal')).toBe('true');
 expect(document.activeElement).toBe(form.querySelector('select'));
 const key=(key:string,shiftKey=false)=>document.activeElement!.dispatchEvent(new KeyboardEvent('keydown',{key,shiftKey,bubbles:true,cancelable:true}));
 key('Tab',true);expect(document.activeElement).toBe(form.querySelector('.primary'));
 key('Tab');expect(document.activeElement).toBe(form.querySelector('select'));
 key('Escape');expect(await p).toBeNull();expect(document.activeElement).toBe(origin);
 const next=dialog(root,'Opcje',[]);window.dispatchEvent(new Event('paker:leave'));
 expect(await next).toBeNull();expect(root.querySelector('.modal-bg')).toBeNull();
});

it('P01-028: invalid table editing indices and deletion of the last row/column leave content and geometry unchanged',()=>{
 const t=makeTable(2,2);
 const before=JSON.stringify(t);
 tableEdit(t,'delRow',-1);tableEdit(t,'delCol',2);tableEdit(t,'addRow',99);tableEdit(t,'addCol',0.5);
 expect(JSON.stringify(t)).toBe(before);
 const single=makeTable(1,1);const original=JSON.stringify(single);
 tableEdit(single,'delRow');tableEdit(single,'delCol');expect(JSON.stringify(single)).toBe(original);
 tableEdit(t,'addRow',2);expect(t.cells).toHaveLength(3);
});
