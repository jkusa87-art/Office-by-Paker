import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import type {PMNode} from '../src/io/util';
import {newDeck,blankSlide,makeTable,distributeTable} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

it('P04-028/029 extra round-trip checks for XLSX and ODS',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  [10,20,30].forEach((v,r)=>setCell(sh,r,0,{v}));
  ['LARGE(A1:A3,1.9)','SMALL(A1:A3,2.9)','ROW(C4:D8)','COLUMN(C4:D8)'].forEach((f,r)=>setCell(sh,r,1,{f}));
  for(const copy of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
    const e=new Evaluator(copy);
    expect([0,1,2,3].map(r=>e.value(0,r,1))).toEqual([30,20,4,3]);
  }
});

it('P04-030 extra round-trip checks for contents and figure lists in DOCX and ODT',async()=>{
  const t=(text:string):PMNode=>({type:'text',text});
  const doc:PMNode={type:'doc',content:[
    {type:'heading',attrs:{level:1},content:[t('Sales'),{type:'hardBreak'},t('2026')]},
    {type:'paragraph',content:[t('Rysunek 1'),{type:'hardBreak'},t('Plan')]},
    {type:'toc'},{type:'lof'}
  ]};
  for(const opened of [await importDocx(await exportDocx(doc)),await importOdt(await exportOdt(doc))]){
    const parsed=new DOMParser().parseFromString(opened.html,'text/html');
    const paragraphs=Array.from(parsed.querySelectorAll('p')).map(p=>p.textContent);
    expect(paragraphs).toContain('Sales 2026');
    expect(paragraphs).toContain('Rysunek 1 Plan');
  }
});

it('P04-031 extra round-trip checks for normalized tables in PPTX and ODP',async()=>{
  const d=newDeck(),table=makeTable(2,2);
  d.slides=[blankSlide()];
  table.cells=[[],['A','B','C']];
  distributeTable(table,'columns');distributeTable(table,'rows');
  d.slides[0].els.push(table);
  for(const copy of [await importPptx(await exportPptx(d)),await importOdp(await exportOdp(d))]){
    const restored=copy.slides[0].els.find(el=>el.type==='table')!;
    expect(restored.cells).toEqual([['','',''],['A','B','C']]);
    expect(restored.colW).toHaveLength(3);
    for(const w of restored.colW!)expect(w).toBeCloseTo(1/3);
  }
});
