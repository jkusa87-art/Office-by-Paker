import {afterEach,expect,it,vi} from 'vitest';
import {writeFileSync} from 'node:fs';
import {mountSheets} from '../src/sheets/sheetapp';
import {guessKind,openTableWizard,tableValue} from '../src/sheets/wizard';
import {formatValue} from '../src/sheets/format';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import type {Workbook} from '../src/sheets/model';
import * as ai from '../src/ai/core';

const draft='obp.sheets.draft.v1';
afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  localStorage.removeItem(draft);
  vi.restoreAllMocks();vi.unstubAllGlobals();
});

async function create(rows='0',sum='',manual='',title=''){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({...ai.defaultSettings(),key:'test',consent:true});
  vi.spyOn(ai,'ask').mockResolvedValue(JSON.stringify({
    columns:[{name:'Data',kind:'date'},{name:'Kwota',kind:'money',sum:true},{name:'Rabat',kind:'percent'},
      {name:'Ilość',kind:'num'},{name:'Kod',kind:'text'}],
    rows:[['29.02.2028','1 234,50 zł','12,5%','2,75','0012'],['2028-03-01','-34,50 PLN',0.23,1.5,'=2+2']]
  }));
  const root=document.body.appendChild(document.createElement('main'));
  await mountSheets(root,null);
  root.querySelector<HTMLButtonElement>('#tblwiz')!.click();
  const field=(id:string)=>root.querySelector<HTMLInputElement>('#t-'+id)!;
  field('pre').value=manual?'own':'ai';
  field('cols').value=manual;
  field('title').value=title;
  field('rows').value=rows;
  field('sum').value=sum;
  root.querySelector<HTMLButtonElement>('[data-x=go]')!.click();
  await vi.waitFor(()=>expect(root.querySelector('#t-pre')).toBeNull());
  window.dispatchEvent(new Event('pagehide'));
  return JSON.parse(localStorage.getItem(draft)!).wb as Workbook;
}
it('writes calendar dates as sortable serials',async()=>{
  const {cells}= (await create()).sheets[0];
  expect(cells['1,0'].v).toBe(Date.UTC(2028,1,29)/86400000+25569);
});
it('sums Polish currency strings as numbers',async()=>{
  const wb=await create();
  expect(new Evaluator(wb).value(0,3,1)).toBe(1200);
});
it('stores explicit percentages as fractions without rounding their display',async()=>{
  const {cells}=(await create()).sheets[0];
  expect(cells['1,2'].v).toBe(0.125);
  expect(formatValue(0.125,cells['1,2'].s?.fmt)).toMatch(/^12,50?%$/);
  expect(cells['2,2'].v).toBe(0.23);
});
it('preserves fractional quantities',async()=>{
  const {cells}=(await create()).sheets[0];
  expect(cells['1,3'].v).toBe(2.75);
  expect(formatValue(1.5,cells['2,3'].s?.fmt)).toBe('1,5');
});
it('respects manual total selection over model suggestions',async()=>{
  const {cells}=(await create('0','Ilość')).sheets[0];
  expect(cells['3,1']?.f).toBeUndefined();
  expect(cells['3,3'].f).toBe('SUM(D2:D3)');
});
it('does not sum similarly named columns when an exact name exists',async()=>{
  const {cells}=(await create('2','Kwota','Opis, Kwota, Kwota brutto')).sheets[0];
  expect(cells['3,2']?.f).toBeUndefined();
});
it('avoids a phantom totals row in a header-only table',async()=>{
  expect((await create('0','','Opis, Kwota')).sheets[0].cells['1,0']).toBeUndefined();
});
it('rejects fractional row counts, then creates the corrected whole number of rows with valid totals',async()=>{
  const apply=vi.fn();
  openTableWizard(document.body,apply);
  const field=(id:string)=>document.querySelector<HTMLInputElement>('#t-'+id)!;
  field('pre').value='own';
  field('cols').value='Opis, Kwota';
  field('rows').value='2.5';
  document.querySelector<HTMLButtonElement>('[data-x=go]')!.click();
  await new Promise(resolve=>setTimeout(resolve,0));
  expect(apply).not.toHaveBeenCalled();
  expect(document.querySelector('#t-pre')).toBeTruthy();
  field('rows').value='2';
  document.querySelector<HTMLButtonElement>('[data-x=go]')!.click();
  await vi.waitFor(()=>expect(apply).toHaveBeenCalledTimes(1));
  document.body.replaceChildren();
  const {cells}=(await create('2','','Opis, Kwota')).sheets[0];
  expect(cells['3,1']?.f).toBe('SUM(B2:B3)');
});
it('recognizes percentage markers despite punctuation normalization',()=>{
  expect(guessKind('Udział (%)')).toBe('percent');
});
it('distinguishes a time of day from hours worked',async()=>{
  const {cells}=(await create('1','','Godzina, Liczba godzin')).sheets[0];
  expect(cells['1,0'].s?.fmt).toBe('hh:mm');
  expect(cells['1,1'].s?.fmt).not.toBe('hh:mm');
});
it('round trips typed values and totals in spreadsheets',async()=>{
  const wb=await create();
  const x=await exportXlsx(wb),o=await exportOds(wb);
  if(process.env.OBP_TABLE_SAMPLE){
    writeFileSync('../wizard145.xlsx',x);
    writeFileSync('../wizard145.ods',o);
  }
  for(const copy of [await importXlsx(x),await importOds(o)]){
    const cells=copy.sheets[0].cells;
    expect(cells['1,4'].v).toBe('0012');
    expect(cells['2,4'].v).toBe('=2+2');
    expect(new Evaluator(copy).value(0,3,1)).toBe(1200);
  }
});

it('does not place a new table across an existing merge on a blank sheet',async()=>{
  const sh={name:'Arkusz1',cells:{},merges:[{r1:0,c1:0,r2:0,c2:1}],colW:{}};
  localStorage.setItem(draft,JSON.stringify({wb:{sheets:[sh]}}));
  const wb=await create('1','','Kod, Opis');
  expect(wb.sheets).toHaveLength(2);
  expect(wb.sheets[0].cells).toEqual({});
});
it('avoids sheet name collisions differing only in case',async()=>{
  const sh={name:'Arkusz1',cells:{'0,0':{v:1}},merges:[],colW:{}};
  localStorage.setItem(draft,JSON.stringify({wb:{sheets:[sh]}}));
  const wb=await create('1','','Kod, Opis','ARKUSZ1');
  expect(wb.sheets[1].name).toBe('ARKUSZ1 2');
});
it('keeps the form open if columns would be outside the editable grid',async()=>{
  const apply=vi.fn();
  openTableWizard(document.body,apply);
  document.querySelector<HTMLTextAreaElement>('#t-cols')!.value=Array(16385).fill('X').join(',');
  document.querySelector<HTMLButtonElement>('[data-x=go]')!.click();
  await new Promise(resolve=>setTimeout(resolve,0));
  expect(apply).not.toHaveBeenCalled();
  expect(document.querySelector('#t-cols')).toBeTruthy();
});
it('converts clock times but preserves invalid inputs and identifiers',()=>{
  expect(tableValue('12:30','time')).toBe(12.5/24);
  expect(tableValue('31.02.2028','date')).toBe('31.02.2028');
  expect(tableValue('=1+2','num')).toBe('=1+2');
  expect(tableValue('0001','text')).toBe('0001');
});
