import {it,expect,afterEach,vi} from 'vitest';
import {newSheet,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {exportOds,importOds} from '../src/sheets/ods';

afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren(); localStorage.clear(); vi.unstubAllGlobals();
});
const key='obp.sheets.draft.v1';
function sample(){
  const sh=newSheet('Data');
  sh.images=[{r:4,c:4,dx:3,dy:7,w:32,h:32,src:'data:image/png;base64,AAAA'}];
  sh.cells={'2,2':{v:2},'3,2':{v:3},'4,2':{v:4}};
  sh.charts=[{id:'one',type:'line',title:'Values',r1:2,c1:2,r2:4,c2:2,x:540,y:150,w:300,h:200}];
  return sh;
}
async function mount(sh:Sheet,start=1,end=start){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem(key,JSON.stringify({wb:{sheets:[sh],names:[{name:"Sales",ref:"Data!$C$3:$C$5"}]},sel:{ar:start,ac:start,fr:end,fc:end}}));
  const root=document.body.appendChild(document.createElement('main'));
  await mountSheets(root,null);
  return (id:string):Sheet=>{
    root.querySelector<HTMLButtonElement>('#'+id)!.click();
    window.dispatchEvent(new Event('pagehide'));
    return JSON.parse(localStorage.getItem(key)!).wb.sheets[0];
  };
}
it('moves images with inserted rows and restores anchors on undo and redo',async()=>{
  const click=await mount(sample(),1,2);
  expect(click('addrow').images![0]).toMatchObject({r:6,c:4,dx:3,dy:7});
  expect(click('undo').images![0].r).toBe(4);
  expect(click('redo').images![0].r).toBe(6);
});
it('keeps hidden columns aligned with their data and moves pictures',async()=>{
  const sh=sample(); sh.hiddenCols={3:true};
  const click=await mount(sh);
  const added=click('addcol');
  expect(added.hiddenCols).toEqual({4:true});
  expect(added.images![0].c).toBe(5);
  expect(click('delcol').images![0].c).toBe(4);
});
it('retains the picture at the first surviving row if its anchor is deleted',async()=>{
  const click=await mount(sample(),3,5);
  expect(click('delrow').images![0]).toMatchObject({r:3,dy:7});
});
it('moves the chart by actual deleted widths, skipping hidden columns',async()=>{
  const sh=sample(); sh.colW={1:130}; sh.hiddenCols={2:true};
  const click=await mount(sh,1,2);
  expect(click('delcol').charts![0].x).toBe(410);
});
it('tracks the source range and position of a chart across inserted rows',async()=>{
  const click=await mount(sample(),3);
  const chart=click('addrow').charts![0];
  expect(chart).toMatchObject({r1:2,r2:5,y:174});
});
it('drops single-cell merges left by column deletion',async()=>{
  const sh=sample(); sh.merges=[{r1:0,c1:0,r2:0,c2:1}];
  const click=await mount(sh);
  expect(click('delcol').merges).toEqual([]);
});
it('keeps blank merges in ODS',async()=>{
  const sh=newSheet('Empty'); sh.merges=[{r1:2,c1:3,r2:5,c2:7}];
  const bytes=await exportOds({sheets:[sh]});
  if(process.env.OBP_EMPTY_EXPORT) (await import('node:fs')).writeFileSync('../empty262.ods',bytes);
  expect((await importOds(bytes)).sheets[0].merges).toEqual(sh.merges);
});
it('adjusts named data references on insertion',async()=>{
  const click=await mount(sample(),2);
  click('addrow');
  expect(JSON.parse(localStorage.getItem(key)!).wb.names[0].ref).toBe('Data!$C$4:$C$6');
});
it('does not chart unrelated values when the whole source column disappears',async()=>{
  const sh=sample(); sh.cells['2,3']={v:999};
  const click=await mount(sh,2);
  click('delcol');
  expect(document.querySelector('.chart-body')!.textContent).toContain('Brak danych');
  click('undo');
  expect(document.querySelector('.chart-body')!.textContent).not.toContain('Brak danych');
});
it.runIf(!!process.env.OBP_EMPTY_CALC)('keeps empty merged rectangles through LibreOffice Calc',async()=>{
  const bytes=(await import('node:fs')).readFileSync('../lo241/empty262.ods');
  expect((await importOds(bytes)).sheets[0].merges).toEqual([{r1:2,c1:3,r2:5,c2:7}]);
});
it('saves edited chart data ranges to XLSX without losing the image offset',async()=>{
  const sh=sample();
  const click=await mount(sh,1);
  click('addrow');
  const moved=click('addcol');
  const {exportXlsx,importXlsx}=await import('../src/sheets/xlsx');
  const bytes=await exportXlsx({sheets:[moved]});
  const result=(await importXlsx(bytes)).sheets[0];
  expect(result.images?.[0]).toMatchObject({r:5,c:5,dx:3,dy:7});
  expect(result.charts?.[0]).toMatchObject({r1:3,r2:5,c1:3,c2:3,x:636,y:174});
});
