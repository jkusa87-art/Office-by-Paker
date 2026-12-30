import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,setCell,usedRange,parseInput} from '../src/sheets/model';
import {formatValue} from '../src/sheets/format';
import {exportOds,importOds} from '../src/sheets/ods';

it('P12-046: ODS currency values without a data format retain the currency code in their display while explicit styles win',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:12.5});
  setCell(sh,0,1,{v:15,s:{fmt:'0.0 "USD"'}});
  const zip=await JSZip.loadAsync(await exportOds(wb)),path='content.xml';
  const xml=(await zip.file(path)!.async('string'))
    .replace('office:value-type="float" office:value="12.5"','office:value-type="currency" office:currency="EUR" office:value="12.5"')
    .replace('office:value-type="float" office:value="15"','office:value-type="currency" office:currency="EUR" office:value="15"');
  zip.file(path,xml);
  const out=await importOds(await zip.generateAsync({type:'uint8array'}));
  const check=(copy:typeof wb)=>{
    const a=copy.sheets[0].cells['0,0'],b=copy.sheets[0].cells['0,1'];
    expect(a.v).toBe(12.5);expect(formatValue(a.v as number,a.s?.fmt)).toBe('12,50 EUR');
    expect(b.v).toBe(15);expect(formatValue(b.v as number,b.s?.fmt)).toBe('15,0 USD');
  };
  check(out);check(await importOds(await exportOds(out)));
});

it('P12-047: explicit blank and covered ODS cells inherit their column style and retain it after reopening',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,1,{v:'anchor'});sh.merges=[{r1:0,c1:1,r2:0,c2:2}];
  setCell(sh,1,0,{v:'text ID',s:{fmt:'@',b:true}});
  const zip=await JSZip.loadAsync(await exportOds(wb)),path='content.xml';
  let xml=await zip.file(path)!.async('string');
  const definition=/<style:style style:name="(ce\d+)" style:family="table-cell"[^>]*>.*?<\/style:style>/s.exec(xml);
  expect(definition).not.toBeNull();
  const style=definition![1];
  xml=xml.replace(/<table:table-column\/>/g,`<table:table-column table:default-cell-style-name="${style}"/>`);
  zip.file(path,xml);
  const out=await importOds(await zip.generateAsync({type:'uint8array'}));
  const check=(copy:typeof wb)=>{
    const a=copy.sheets[0].cells['0,0'],c=copy.sheets[0].cells['0,2'];
    expect(a?.s).toMatchObject({fmt:'@',b:true});expect(c?.s).toMatchObject({fmt:'@',b:true});
    expect(a.v).toBeUndefined();expect(c.v).toBeUndefined();
    expect(parseInput('00123',a)?.v).toBe('00123');
  };
  check(out);check(await importOds(await exportOds(out)));
});

it('P12-048: usedRange accepts real sparse workbook addresses only, including style-only cells',()=>{
  const sh=newWorkbook().sheets[0];
  setCell(sh,1,2,{v:7});setCell(sh,4,5,{s:{b:true}});
  for(const k of ['999999,','01,1000','8,9,10','1e6,3','3,1e3','1048576,0','8,16384','-1,1000','4.5,800','Infinity,1'])sh.cells[k]={v:9};
  expect(usedRange(sh)).toEqual({rows:5,cols:6});
  setCell(sh,1048575,16383,{v:1});expect(usedRange(sh)).toEqual({rows:1048576,cols:16384});
});
