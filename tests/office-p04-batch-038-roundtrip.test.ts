import {it,expect} from 'vitest';
import {newDeck,blankSlide,newId} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {normalizePage,defaultPage} from '../src/io/page';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import type {PMNode} from '../src/io/util';

it('P04-038 transparent rectangular shapes remain shapes, not text boxes, in PPTX and ODP',async()=>{
  const d=newDeck();d.slides=[blankSlide()];
  d.slides[0].els.push(
    {id:newId(),type:'rect',x:10,y:15,w:140,h:80,line:'#123456',lineW:2,alt:'Outline'},
    {id:newId(),type:'text',x:180,y:15,w:140,h:80,paras:[{runs:[{t:'Actual textbox'}]}]}
  );
  for(const copy of [await importPptx(await exportPptx(d)),await importOdp(await exportOdp(d))]){
    const [shape,box]=copy.slides[0].els;
    expect(shape.type).toBe('rect');
    expect(shape.fill).toBeUndefined();
    expect(shape.line).toBe('#123456');
    expect(shape.lineW).toBeCloseTo(2,1);
    expect(shape.alt).toBe('Outline');
    expect(box.type).toBe('text');
    expect(box.paras?.[0].runs[0].t).toBe('Actual textbox');
  }
});

it('P04-034/036 supplementary XLSX/ODS round-trip for exact MATCH and annuity calculations',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'Z'});setCell(sh,1,0,{v:'>A'});
  setCell(sh,0,1,{f:'MATCH(">A",A1:A2,0)'});
  setCell(sh,1,1,{f:'PMT(1E-18,12,1200)'});
  for(const copy of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
    const e=new Evaluator(copy);
    expect(e.value(0,0,1)).toBe(2);
    expect(e.value(0,1,1)).toBeCloseTo(-100,9);
  }
});

it('P04-037 supplementary DOCX/ODT round-trip keeps the complete last Unicode character',async()=>{
  const watermark='a'.repeat(58)+'😀';
  const page=normalizePage({...defaultPage(),watermark:watermark+'Z'});
  const doc:PMNode={type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Text'}]}]};
  for(const opened of [await importDocx(await exportDocx(doc,'Test',page)),await importOdt(await exportOdt(doc,'Test',page))]){
    expect(opened.page?.watermark).toBe(watermark);
  }
});
