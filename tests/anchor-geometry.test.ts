import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newSheet} from '../src/sheets/model';
import {pxToCell} from '../src/sheets/xlsx-chart';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';

const unit=9525;
function sample(){
  const sh=newSheet('Data');
  sh.cells={'0,0':{v:'Label'},'0,1':{v:'Value'},'1,0':{v:'A'},'1,1':{v:12}};
  sh.charts=[{id:'one',type:'column',title:'Data',r1:0,c1:0,r2:1,c2:1,x:150,y:110,w:400,h:260}];
  sh.rowH={0:80,2:90};
  return sh;
}
it('exports row anchors using actual row heights',()=>{
  expect(pxToCell(sample(),150,110)).toMatchObject({r:1,ro:6*unit});
});
it('skips hidden rows and columns when locating the printed chart',()=>{
  const sh=sample(); sh.hidden={0:true}; sh.hiddenCols={0:true};
  expect(pxToCell(sh,50,27)).toEqual({r:1,c:1,co:2*unit,ro:3*unit});
});
it('does not cap wide source sheets at column 301',()=>{
  expect(pxToCell(sample(),48+450*96+1,24)).toMatchObject({c:450,co:unit});
});
async function fixture(kind:'absolute'|'twoCell',image=false){
  const sh=sample();
  if(image){
    delete sh.charts;
    sh.images=[{r:0,c:0,dx:0,dy:0,w:400,h:260,src:'data:image/png;base64,iVBORw0KGgo='}];
  }
  const zip=await JSZip.loadAsync(await exportXlsx({sheets:[sh]}));
  const file=zip.file(/^xl\/drawings\/drawing\d+\.xml$/)[0];
  const xml=(await file.async('string')).replaceAll('oneCellAnchor',kind+'Anchor');
  const at=(tag:string,r:number,c:number)=>`<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  zip.file(file.name,kind==='absolute'?xml.replace(/<xdr:from>.*?<\/xdr:from>/,`<xdr:pos x="${102*unit}" y="${86*unit}"/>`):
    xml.replace(/<xdr:from>.*?<xdr:ext [^>]+\/>/,at('from',1,1)+at('to',6,5)));
  return (await importXlsx(await zip.generateAsync({type:'uint8array'}))).sheets[0];
}
it('reads absolute chart offsets from the sheet origin',async()=>{
  expect((await fixture('absolute')).charts?.[0]).toMatchObject({x:150,y:110,w:400,h:260});
});
it('reads absolute picture positions rather than pinning to A1',async()=>{
  expect((await fixture('absolute',true)).images?.[0]).toMatchObject({r:1,c:1,dx:6,dy:6});
});
it('resizes two-cell anchors across tall rows',async()=>{
  expect((await fixture('twoCell')).charts?.[0]).toMatchObject({x:144,y:104,w:384,h:186});
});
it('uses the same dimensions for two-cell pictures',async()=>{
  expect((await fixture('twoCell',true)).images?.[0]).toMatchObject({w:384,h:186});
});
it('writes and reads a chart below an expanded first row',async()=>{
  const data=await exportXlsx({sheets:[sample()]});
  if(process.env.OBP_ANCHOR_EXPORT) (await import('node:fs')).writeFileSync('../chart251.xlsx',data);
  const reopened=await importXlsx(data);
  expect(reopened.sheets[0].charts?.[0]).toMatchObject({x:150,y:110});
});
it.runIf(!!process.env.OBP_ANCHOR_CALC)('keeps the chart at B2 after Calc rewrites the workbook',async()=>{
  const data=(await import('node:fs')).readFileSync('../lo241/chart251.xlsx');
  const sh=(await importXlsx(data)).sheets[0];
  const chart=sh.charts![0];
  expect(pxToCell(sh,chart.x,chart.y)).toMatchObject({r:1,c:1});
  expect(Math.abs(chart.y-110)).toBeLessThan(1);
});
