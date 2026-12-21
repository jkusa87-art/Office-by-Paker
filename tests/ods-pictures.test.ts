import { test, expect } from 'vitest';
import JSZip from 'jszip';
import { importOds, exportOds } from '../src/sheets/ods';
import { newSheet } from '../src/sheets/model';

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQLykCAAG7AQb9xsCFAAAAAElFTkSuQmCC';
const image = '<draw:image xlink:href="./Pictures/a%20b.png"/>';
async function fixture(shapes: string, cells = '') {
  const zip = new JSZip();
  zip.file('Pictures/a b.png', png, {base64:true});
  zip.file('content.xml', `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"
    xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
    <office:automatic-styles>
      <style:style style:name="a" style:family="table-row"><style:table-row-properties style:row-height="30px"/></style:style>
      <style:style style:name="b" style:family="table-column"><style:table-column-properties style:column-width="100px"/></style:style>
    </office:automatic-styles>
    <office:body><office:spreadsheet><table:table table:name="Test">
      <table:shapes>${shapes}</table:shapes><table:table-column table:style-name="b"/>
      <table:table-row table:style-name="a"><table:table-cell/>${cells}</table:table-row>
    </table:table></office:spreadsheet></office:body></office:document-content>`);
  return (await importOds(await zip.generateAsync({type:'uint8array'}))).sheets[0];
}

test('ODS grouped, linked and alternate images preserve their dimensions', async () => {
  const sheet = await fixture(`<draw:g><draw:frame svg:width="25px"><draw:image xlink:href="bad.emf"/>${image}</draw:frame>
    <draw:frame><draw:object xlink:href="missing"/>${image}</draw:frame></draw:g>`,
    `<table:table-cell><draw:a><draw:frame svg:height="42px" svg:x="-4px" svg:y="-9px">${image}</draw:frame></draw:a></table:table-cell>`);
  expect(sheet.images).toMatchObject([
    {r:0,c:1,w:42,h:42,dx:-4,dy:-9},
    {r:0,c:0,w:25,h:25},
    {r:0,c:0,w:1,h:1},
  ]);
  const back = await importOds(await exportOds({sheets:[sheet]}));
  expect(back.sheets[0].images).toContainEqual(sheet.images![0]);
});

test('ODS absolute positions use real sizes then skip long default runs', async () => {
  const sheet = await fixture(`<draw:frame svg:x="97px" svg:y="27px">${image}</draw:frame>
    <draw:frame svg:x="57705px" svg:y="144033px">${image}</draw:frame>`);
  expect(sheet.images).toMatchObject([{c:0,r:0,dx:97,dy:27},{c:601,r:6001,dx:5,dy:3}]);
});

test('ODS saves vector pictures under an SVG file name', async () => {
  const sheet = newSheet('Test');
  const src = 'data:image/svg+xml;base64,' + btoa('<svg xmlns="http://www.w3.org/2000/svg"/>');
  sheet.images = [{src,r:0,c:0,dx:0,dy:0,w:70,h:45}];
  const bytes = await exportOds({sheets:[sheet]});
  expect((await JSZip.loadAsync(bytes)).file('Pictures/img1.svg')).not.toBeNull();
  expect((await importOds(bytes)).sheets[0].images).toEqual(sheet.images);
});

test('ODS charts and conditional rules survive quoted sheet names', async () => {
  const sheet = newSheet("Sprzedaż O'Brien & Syn");
  const rect = {r1:0,c1:0,r2:1,c2:1};
  sheet.cells = {'0,0':{v:'A'},'0,1':{v:2},'1,0':{v:'B'},'1,1':{v:5}};
  sheet.charts = [{...rect,id:'1',type:'line',title:'Trend',x:80,y:50,w:300,h:200}];
  sheet.cf = [{...rect,op:'gt',v1:'1',b:true}];
  sheet.scales = [{...rect,colors:['#ffffff','#ff0000']}];
  const back = (await importOds(await exportOds({sheets:[sheet]}))).sheets[0];
  expect(back.charts?.[0]).toMatchObject({...rect,title:'Trend'});
  expect(back.cf?.[0]).toMatchObject({...rect,op:'gt',b:true});
  expect(back.scales).toEqual(sheet.scales);
});
test('page anchored images skip collapsed ODS axes',async()=>{
  const sh=newSheet('Data');
  sh.hidden={0:true}; sh.hiddenCols={0:true};
  sh.rowH={0:60}; sh.colW={0:150};
  const zip=await JSZip.loadAsync(await exportOds({sheets:[sh]}));
  zip.file('Pictures/a b.png',png,{base64:true});
  const xml=await zip.file('content.xml')!.async('string');
  zip.file('content.xml',xml.replace(/<table:table table:name="Data"[^>]*>/,m=>m+'<table:shapes><draw:frame svg:x="3px" svg:y="6px">'+image+'</draw:frame></table:shapes>'));
  const back=await importOds(await zip.generateAsync({type:'uint8array'}));
  expect(back.sheets[0].images?.[0]).toMatchObject({c:1,r:1,dx:3,dy:6});
});
test('retains images anchored inside merged cells at the same visual position',async()=>{
  const sh=newSheet('Data');
  sh.merges=[{r1:0,c1:0,r2:2,c2:2}]; sh.cells['0,0']={v:'A'};
  sh.rowH={0:60}; sh.colW={0:150};
  sh.images=[{src:'data:image/png;base64,'+png,r:1,c:1,dx:3,dy:6,w:20,h:30}];
  const bytes=await exportOds({sheets:[sh]});
  if(process.env.OBP_MERGED_EXPORT) (await import('node:fs')).writeFileSync('../merged259.ods',bytes);
  const back=await importOds(bytes);
  expect(back.sheets[0].images?.[0]).toMatchObject({c:0,r:0,dx:153,dy:66,w:20,h:30});
});
test('cell-anchored charts do not count collapsed dimensions twice',async()=>{
  const sh=newSheet('Data');
  sh.hidden={0:true}; sh.hiddenCols={0:true}; sh.rowH={0:60}; sh.colW={0:150};
  sh.cells={'0,0':{v:'A'},'0,1':{v:'Y'},'1,0':{v:'B'},'1,1':{v:5}};
  sh.charts=[{id:'one',type:'line',title:'Trend',r1:0,c1:0,r2:1,c2:1,x:51,y:30,w:300,h:200}];
  const zip=await JSZip.loadAsync(await exportOds({sheets:[sh]}));
  let xml=await zip.file('content.xml')!.async('string');
  const frame=xml.match(/<draw:frame[^]*?<\/draw:frame>/)![0];
  xml=xml.replace(frame,'').replace(/(<text:p>5<\/text:p>)/,'$1'+frame);
  zip.file('content.xml',xml);
  const back=await importOds(await zip.generateAsync({type:'uint8array'}));
  expect(back.sheets[0].charts?.[0]).toMatchObject({x:51,y:30});
});
test.runIf(!!process.env.OBP_MERGED_CALC)('Calc preserves the merged image and its offsets',async()=>{
  const back=await importOds((await import('node:fs')).readFileSync('../lo241/merged259.ods'));
  expect(back.sheets[0].images?.[0]).toMatchObject({c:0,r:0,dx:153,dy:66,w:20,h:30});
});
