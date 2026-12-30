// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,setCell,type Workbook} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {NUMBER_FORMATS,isEditableNumberFormat} from '../src/sheets/numberFormats';
import {formatValue} from '../src/sheets/format';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
it('exposes usable scientific, 12-hour, ISO, millisecond and custom number formats in the spreadsheet UI',async()=>{
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:12.345});
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem(draft,JSON.stringify({wb,si:0}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const read=():Workbook=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb;};
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 const value=()=>root.querySelector<HTMLTableCellElement>('td[data-r="0"][data-c="0"]')!.textContent;
 const select=root.querySelector<HTMLSelectElement>('#numfmt')!;
 for(const fmt of ['0.00E+00','h:mm AM/PM','yyyy-mm-dd','hh:mm:ss.000'])expect([...select.options].some(o=>o.value===fmt)).toBe(true);
 select.value='0.00E+00';select.dispatchEvent(new Event('change',{bubbles:true}));
 expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('0.00E+00');expect(value()).toBe('1,23E+01');
 click('fmtcells');
 const custom=()=>root.querySelector<HTMLInputElement>('#fc-numfmt')!;
 const submit=()=>root.querySelector<HTMLFormElement>('.cell-format')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 custom().value='0.000 "kg"';submit();
 expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('0.000 "kg"');expect(value()).toBe('12,345 kg');
 const sections='0.000 "szt.";(0.000);"zero";@';
 click('fmtcells');custom().value=sections;submit();
 expect(custom()).toBeNull();expect(read().sheets[0].cells['0,0'].s?.fmt).toBe(sections);expect(value()).toBe('12,345 szt.');
 // Undo the supported section format to preserve the original clear-format undo contract.
 click('undo');expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('0.000 "kg"');expect(value()).toBe('12,345 kg');
 // P12-093 implements simple threshold formats: the previously rejected
 // expression now renders, saves and can be undone through the actual UI.
 click('fmtcells');custom().value='[>10]0;0.00';submit();
 expect(custom()).toBeNull();expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('[>10]0;0.00');expect(value()).toBe('12');
 click('undo');expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('0.000 "kg"');expect(value()).toBe('12,345 kg');
 // Unsupported bracket tokens and broken quoting remain blocked.
 click('fmtcells');custom().value='[>10][Unsupported]0;0';submit();
 expect(custom()).toBeTruthy();expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('0.000 "kg"');expect(value()).toBe('12,345 kg');
 custom().value='0;"unterminated';submit();
 expect(custom()).toBeTruthy();expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('0.000 "kg"');
 custom().value='General';submit();
 expect(read().sheets[0].cells['0,0'].s?.fmt).toBeUndefined();expect(value()).toBe('12,345');
 click('undo');expect(read().sheets[0].cells['0,0'].s?.fmt).toBe('0.000 "kg"');
});
it('recognizes supported section and threshold formats while rejecting unsupported codes',()=>{
 for(const [fmt] of NUMBER_FORMATS)if(fmt)expect(isEditableNumberFormat(fmt),fmt).toBe(true);
 expect(isEditableNumberFormat('0.000 "kg"')).toBe(true);
 expect(isEditableNumberFormat('0.00E+00')).toBe(true);
 expect(isEditableNumberFormat('0;0')).toBe(true);
 const sections='0.000 "szt.";(0.000);"zero";@';
 expect(isEditableNumberFormat(sections)).toBe(true);
 expect(formatValue(-12.345,sections)).toBe('(12,345)');
 expect(formatValue(0,sections)).toBe('zero');
 expect(formatValue('abc',sections)).toBe('abc');
 expect(isEditableNumberFormat('0;[Red](0)')).toBe(false);
 expect(isEditableNumberFormat('[>10]0')).toBe(true);
 expect(formatValue(12,'[>10]0')).toBe('12');
 expect(formatValue(5,'[>10]0')).toBe('########');
 expect(isEditableNumberFormat('[>10]0;0.00')).toBe(true);
 expect(formatValue(5,'[>10]0;0.00')).toBe('5,00');
 expect(isEditableNumberFormat('[>10][Unsupported]0;0')).toBe(false);
 expect(isEditableNumberFormat('hello')).toBe(false);
 expect(isEditableNumberFormat('0 "unterminated')).toBe(false);
 expect(formatValue(12.345,'0.000 "kg"')).toBe('12,345 kg');
});
