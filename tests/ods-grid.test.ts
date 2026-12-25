import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook} from '../src/sheets/model';
import {exportOds,importOds} from '../src/sheets/ods';

async function fixture(xml:string){
  const zip=await JSZip.loadAsync(await exportOds(newWorkbook()));
  const content=(await zip.file('content.xml')!.async('string'))
    .replace('</office:automatic-styles>',`<style:style style:name="B" style:family="table-cell"><style:text-properties fo:font-weight="700"/></style:style>
    <style:style style:name="C" style:family="table-cell"><style:table-cell-properties fo:background-color="#11aa22"/></style:style>
    <style:style style:name="H" style:family="table-row"><style:table-row-properties style:min-row-height="1cm"/></style:style></office:automatic-styles>`)
    .replace(/<table:table table:name="[^"]*">[\s\S]*?<\/table:table>/,'<table:table table:name="Test" table:protected="1">'+xml+'</table:table>');
  zip.file('content.xml',content);
  return (await importOds(await zip.generateAsync({type:'uint8array'}))).sheets[0];
}
it('keeps distant cell addresses and compresses blank rows',async()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  sh.cells['1550,220']={v:'Koniec',note:'Adres'};
  sh.merges.push({r1:2,c1:1,r2:3,c2:2});
  const data=await exportOds(wb);
  const zip=await JSZip.loadAsync(data);
  expect(await zip.file('content.xml')!.async('string')).toContain('number-rows-repeated="1546"');
  const back=(await importOds(data)).sheets[0];
  expect(back.cells['1550,220']).toMatchObject({v:'Koniec',note:'Adres'});
  expect(back.merges).toEqual(sh.merges);
});
it('preserves repeated annotations, styles, heights and boolean attributes',async()=>{
  const sh=await fixture(`<table:table-column table:default-cell-style-name="B"/><table:table-column table:default-cell-style-name="C"/>
  <table:table-row table:style-name="H"><table:table-cell table:number-columns-repeated="2" office:value-type="boolean" office:boolean-value="1"/></table:table-row>
  <table:table-row table:default-cell-style-name="C"><table:table-cell table:number-columns-repeated="2"><office:annotation><text:p>Opis</text:p></office:annotation></table:table-cell></table:table-row>
  <table:table-row><table:table-cell table:style-name="B" table:number-columns-repeated="3"/></table:table-row>`);
  expect(sh.protect).toBe(true);
  expect(sh.cells['0,0']).toMatchObject({v:true,s:{b:true}});
  expect(sh.cells['0,1'].s?.bg).toBe('#11aa22');
  expect(sh.rowH?.[0]).toBe(38);
  expect(sh.cells['1,0'].s?.bg).toBe('#11aa22');
  expect(sh.cells['1,1'].note).toBe('Opis');
  expect(sh.cells['2,2'].s?.b).toBe(true);
});
it('repeats horizontal merges and bounds malformed space counts',async()=>{
  const sh=await fixture('<table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-spanned="2"><text:p>A<text:s text:c="-1"/>B</text:p></table:table-cell><table:covered-table-cell/></table:table-row>');
  expect(sh.merges[1]).toEqual({r1:1,c1:0,r2:1,c2:1});
  expect(sh.cells['1,0'].v).toBe('A B');
});
it('keeps images anchored to text cells, including encoded package paths',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  sh.cells['0,0']={v:'Logo'};
  sh.images=[{r:0,c:0,dx:1,dy:2,w:60,h:40,src:'data:image/png;base64,AQID'}];
  const zip=await JSZip.loadAsync(await exportOds(wb));
  zip.file('Pictures/a b.png',await zip.file('Pictures/img1.png')!.async('uint8array'));
  zip.remove('Pictures/img1.png');
  zip.file('content.xml',(await zip.file('content.xml')!.async('string')).replace('Pictures/img1.png','./Pictures/a%20b.png'));
  const back=(await importOds(await zip.generateAsync({type:'uint8array'}))).sheets[0];
  expect(back.cells['0,0'].v).toBe('Logo');
  expect(back.images?.[0]).toMatchObject({r:0,c:0,src:sh.images[0].src});
});

it('retains a validation range past 200 repeated rows',async()=>{
  const wb=newWorkbook();
  wb.sheets[0].dv=[{kind:'whole',min:1,max:10,r1:0,c1:0,r2:0,c2:0}];
  const zip=await JSZip.loadAsync(await exportOds(wb));
  zip.file('content.xml',(await zip.file('content.xml')!.async('string')).replace('<table:table-row>', '<table:table-row table:number-rows-repeated="350">'));
  const sh=(await importOds(await zip.generateAsync({type:'uint8array'}))).sheets[0];
  expect(sh.dv?.[0]).toMatchObject({kind:'whole',min:1,max:10,r2:349});
});

it.each([
  ['float','','Brak pomiaru'],['percentage','value="1e999"','za dużo'],
  ['currency','value="0x12"','18 PLN?'],['float','value="NaN"','n/d'],
  ['boolean','boolean-value="maybe"','nie ustalono'],['boolean','','brak'],
  ['date','date-value="2027-02-29"','29.02.2027'],
  ['date','date-value="2024-04-31T12:30:00"','31 kwietnia'],
  ['time','time-value="P2DT"','błędny czas'],
  ['time','time-value="PT'+'9'.repeat(320)+'H"','za długo'],
  ['custom','', 'tekst dostawcy'],
])('preserves displayed %s instead of fabricating a value for %s',async(type,attribute,text)=>{
  const sh=await fixture('<table:table-row><table:table-cell office:value-type="'+type+'" '+(attribute?'office:'+attribute:'')+'><text:p>'+text+'</text:p></table:table-cell></table:table-row>');
  expect(sh.cells['0,0']?.v).toBe(text);
});

it('keeps zero, false, scientific notation, leap dates and timezone offsets',async()=>{
  const sh=await fixture(`<table:table-row>
    <table:table-cell office:value-type="float" office:value="0"/>
    <table:table-cell office:value-type="boolean" office:boolean-value=" 0 "/>
    <table:table-cell office:value-type="boolean" office:boolean-value=" true "/>
    <table:table-cell office:value-type="float" office:value=" -1.25e+2 "/>
    <table:table-cell office:value-type="date" office:date-value="2028-02-29T01:00:00+02:00"/>
    <table:table-cell office:value-type="time" office:time-value="-P1DT12H"/>
    <table:table-cell office:value-type="float"/>
    <table:table-cell office:value-type="date" office:date-value="2027-02-29"/>
  </table:table-row>`);
  expect([0,1,2,3,4,5,6,7].map(i=>sh.cells['0,'+i]?.v)).toEqual([
    0,false,true,-125,Date.parse('2028-02-28T23:00:00Z')/86400000+25569,-1.5,undefined,'2027-02-29'
  ]);
});
