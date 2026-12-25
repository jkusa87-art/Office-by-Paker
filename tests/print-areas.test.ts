import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {readFileSync,writeFileSync} from 'node:fs';
import {newSheet} from '../src/sheets/model';
import {importOds,exportOds} from '../src/sheets/ods';
import {importXlsx,exportXlsx} from '../src/sheets/xlsx';
import {printTable} from '../src/sheets/printTable';

const areas=[{r1:1,c1:1,r2:2,c2:2},{r1:4,c1:4,r2:4,c2:4}];
async function source(){
  const sh=newSheet("Jan O'Neil");
  sh.cells={'0,0':{v:'PRIVATE'},'1,1':{v:'FIRST'},'2,2':{v:'SECOND'},'4,4':{v:'THIRD'},'3,3':{v:'HIDDEN'}};
  const zip=await JSZip.loadAsync(await exportOds({sheets:[sh]}));
  const xml=await zip.file('content.xml')!.async('string');
  zip.file('content.xml',xml.replace('<table:table table:name=',`<table:table table:print-ranges="'Jan O''Neil'.B2:'Jan O''Neil'.C3 'Jan O''Neil'.E5:'Jan O''Neil'.E5" table:name=`));
  const data=await zip.generateAsync({type:'uint8array'});
  if(process.env.OBP_RANGE_SAMPLE)writeFileSync('../ranges241.ods',data);
  return importOds(data);
}
it('prints only designated ODS rectangles',async()=>{
  const sh=(await source()).sheets[0];
  const html=printTable(sh,(r,c)=>sh.cells[r+','+c]?.v??null);
  expect(html).not.toMatch(/PRIVATE|HIDDEN/);
  expect(html).toMatch(/FIRST.*SECOND.*THIRD/);
  expect(html.match(/<table /g)).toHaveLength(2);
});
it.each(['ods','xlsx'])('retains ranges after rename and saving %s',async format=>{
  const wb=await source();
  wb.sheets[0].name="Rok, O'Brien";
  wb.sheets.unshift(newSheet('Other'));
  const data=format==='ods'?await exportOds(wb):await exportXlsx(wb);
  if(process.env.OBP_RANGE_EXPORT)writeFileSync('../out241.'+format,data);
  const reopened=await (format==='ods'?importOds:importXlsx)(data);
  expect(reopened.sheets[1].printAreas).toEqual(areas);
  expect(reopened.sheets[0].printAreas).toBeUndefined();
});
it.runIf(!!process.env.OBP_RANGE_CALC)('reads Calc XLSX print definitions',async()=>{
  const wb=await importXlsx(readFileSync('../lo241/ranges241.xlsx'));
  expect(wb.sheets[0].printAreas).toEqual(areas);
});
it('preserves excluded ODS sheets across save', async()=>{
  const sh=newSheet('Excluded'); sh.printAreas=[]; sh.cells['0,0']={v:'private'};
  const saved=await importOds(await exportOds({sheets:[sh]}));
  expect(printTable(saved.sheets[0],()=> 'private')).toBe('');
});
it.each(['hidden','veryHidden'] as const)('omits %s XLSX worksheets from print',async visibility=>{
  const sh=newSheet('Private'); sh.visibility=visibility; sh.cells['0,0']={v:'private'};
  const saved=await importXlsx(await exportXlsx({sheets:[newSheet('Visible'),sh]}));
  expect(saved.sheets[1].visibility).toBe(visibility);
  expect(printTable(saved.sheets[1],()=> 'private')).toBe('');
});
it('clips merged areas and skips outside images',()=>{
  const sh=newSheet('Crop'); sh.printAreas=[areas[0]];
  sh.merges=[{r1:1,c1:1,r2:20,c2:20}];
  sh.images=[{r:4,c:4,dx:0,dy:0,w:25,h:25,src:'data:image/png;base64,AAAA'}];
  const html=printTable(sh,()=> null);
  expect(html).toContain('colspan="2" rowspan="2"');
  expect(html).not.toContain('<img');
});
it('enforces a shared budget for disjoint print areas',()=>{
  const sh=newSheet('Large'); sh.printAreas=Array(2).fill({r1:0,c1:0,r2:999,c2:500});
  expect(()=>printTable(sh,()=>null)).toThrow(/zakres wydruku/);
});
it.runIf(!!process.env.OBP_RANGE_CALC)('keeps both areas after Calc converts Office exports both ways',async()=>{
  for(const wb of [await importXlsx(readFileSync('../lo241/out241.xlsx')),await importOds(readFileSync('../lo241/out241.ods'))]){
    expect(wb.sheets[1].printAreas).toEqual(areas);
  }
});
