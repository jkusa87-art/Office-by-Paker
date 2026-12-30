// @vitest-environment jsdom
import {expect,it} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {copyWorkbookSheets} from '../src/sheets/copyWorkbook';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {calcHtml} from '../src/writer/clipboard';
import {resizeImageBox} from '../src/slides/model';

it('P11-033: copy workbook tabs with collision-safe references, protection, notes and independent cell objects',async()=>{
 const source:Workbook={sheets:['Data','Data (2)','Sum'].map(newSheet)};
 source.sheets[0].cells['0,0']={v:7,s:{b:true},note:'source'};
 source.sheets[0].protect=true;
 source.sheets[1].cells['0,0']={v:11};source.sheets[1].visibility='hidden';
 source.sheets[2].cells['0,0']={f:"Data!A1+'Data (2)'!A1"};
 source.sheets[2].cells['0,1']={f:'A1*2'};
 const target:Workbook={sheets:[newSheet('Data')]};target.sheets[0].cells['0,0']={v:100};
 const result:Workbook={sheets:[...target.sheets,...copyWorkbookSheets(source,target)]};
 expect(result.sheets.map(s=>s.name)).toEqual(['Data','Data (3)','Data (2)','Sum']);
 expect(source.sheets[0].cells['0,0']).not.toBe(result.sheets[1].cells['0,0']);
 expect(result.sheets[1].protect).toBe(true);
 expect(result.sheets[1].cells['0,0'].note).toBe('source');
 expect(result.sheets[2].visibility).toBe('hidden');
 expect(new Evaluator(result).value(3,0,0)).toBe(18);
 expect(new Evaluator(result).value(3,0,1)).toBe(36);
 expect(target.sheets).toHaveLength(1);
 for(const [save,open] of [[exportXlsx,importXlsx],[exportOds,importOds]] as const){
  const back=await open(await save(result));expect(new Evaluator(back).value(3,0,1)).toBe(36);
 }
});
it('copy refuses unsupported dependencies instead of binding a source reference to an unrelated target',()=>{
 const source:Workbook={sheets:[newSheet('A')]},target:Workbook={sheets:[newSheet('Other')]};
 source.sheets[0].cells['0,0']={f:'Other!A1'};
 expect(()=>copyWorkbookSheets(source,target)).toThrow();
 source.sheets[0].cells['0,0']={f:'INDIRECT("Other!A1")'};
 expect(()=>copyWorkbookSheets(source,target)).toThrow();
 source.sheets[0].cells['0,0']={f:'1'};source.names=[{name:'Sales',ref:'A!A1'}];
 expect(()=>copyWorkbookSheets(source,target)).toThrow();expect(target.sheets).toHaveLength(1);
});
it('P11-034: materialize clipboard paragraph styling without relying on a styled TD',()=>{
 const dom=document.createElement('div');dom.innerHTML=calcHtml('<table><tr><td><p style="color:#123456;font-size:18pt">A <b>B</b></p><p>C</p></td></tr></table>');
 const ps=dom.querySelectorAll('p');expect(ps[0].querySelector('span')?.style.color).toBe('rgb(18, 52, 86)');
 expect(ps[0].querySelector<HTMLElement>('b span')?.style.fontSize).toBe('18pt');
 expect(ps[1].querySelector('span')).toBeNull();
});
it('P11-035: image resize rejects invalid handle or overflowing result without returning broken coordinates',()=>{
 const original={x:1,y:2,w:100,h:50};
 expect(resizeImageBox(original,'southwest',10,10)).toBeNull();
 expect(resizeImageBox({x:0,y:0,w:1e-300,h:100},'e',Number.MAX_VALUE,0)).toBeNull();
 expect(resizeImageBox(original,'se',100,50)).toEqual({x:1,y:2,w:200,h:100});
});
