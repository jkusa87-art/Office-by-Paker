import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newDeck,type El} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';

it('P04-076 exports a rectangular slide table even when an older draft has unequal row lengths',async()=>{
 const deck=newDeck();
 const table:El={id:'table',type:'table',x:10,y:20,w:200,h:100,cells:[['A'],['B','C','D']],colW:[0.2,0.3,0.5]};
 deck.slides[0].els=[table];
 const original=JSON.stringify(deck);
 for(const [save,load] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
  const copy=await load(await save(deck));
  const result=copy.slides[0].els[0];
  expect(result.cells).toEqual([['A','',''],['B','C','D']]);
  expect(result.colW).toHaveLength(3);
  expect(result.colW![2]).toBeCloseTo(0.5,2);
 }
 expect(JSON.stringify(deck)).toBe(original);
});

it('P04-077 saving a slide with missing or empty image data fails rather than silently dropping the image',async()=>{
 const deck=newDeck();
 deck.slides[0].els=[{id:'image',type:'image',x:10,y:20,w:200,h:100,img:'missing'}];
 for(const save of [exportPptx,exportOdp]){
  await expect(save(deck)).rejects.toThrow(/obrazu/);
  deck.media.missing='data:image/png;base64,';
  await expect(save(deck)).rejects.toThrow(/obrazu/);
  delete deck.media.missing;
 }
 deck.media.missing='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a+ZkAAAAASUVORK5CYII=';
 expect((await importPptx(await exportPptx(deck))).slides[0].els[0].type).toBe('image');
 expect((await importOdp(await exportOdp(deck))).slides[0].els[0].type).toBe('image');
});

it('P04-078 ROWS/COLUMNS use reference geometry and do not convert broken references to one',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'1/0'});
 const cases:[string,number|string][]=[['ROWS(A1:A1048576)',1048576],['COLUMNS(A1:XFD1)',16384],['ROWS(A1)',1],['ROWS(#REF!)','#ADR!'],['COLUMNS(Missing!A1:B2)','#ADR!'],['ROWS()','#ARG!'],['COLUMNS(A1,B1)','#ARG!'],['ROWS(SEQUENCE(3,2))',3]];
 cases.forEach(([f],i)=>setCell(sh,i,1,{f}));
 const ev=new Evaluator(wb);
 cases.forEach(([,value],i)=>{const actual=ev.value(0,i,1);expect(typeof value==='number'?actual:String(actual)).toBe(value)});
});

it('P04-079 normalizes slide table CSS colors to legal ODF color values and preserves them after reimport',async()=>{
 const deck=newDeck();
 deck.slides[0].els=[{id:'table',type:'table',x:10,y:20,w:200,h:100,cells:[['A'],['B']],hdr:true,fill:'rgb(12, 34, 56)',line:'rgb(90, 100, 110)',lineW:2}];
 const bytes=await exportOdp(deck);
 const zip=await JSZip.loadAsync(bytes);
 const xml=await zip.file('content.xml')!.async('string');
 expect(xml).toContain('fo:background-color="#0c2238"');
 expect(xml).toContain('fo:border="2pt solid #5a646e"');
 const el=(await importOdp(bytes)).slides[0].els[0];
 expect(el.fill?.toLowerCase()).toBe('#0c2238');
 expect(el.line?.toLowerCase()).toBe('#5a646e');
});
