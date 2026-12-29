import {it,expect} from 'vitest';
import {newWorkbook,newSheet} from '../src/sheets/model';
import {importXlsx,exportXlsx} from '../src/sheets/xlsx';
import JSZip from 'jszip';
it('P08-004 resolves theme, indexed and tinted worksheet tab colors without confusing cell colors',async()=>{
  const wb=newWorkbook();wb.sheets[0].tabColor='#123456';
  wb.sheets.push({...newSheet('Indexed'),tabColor:'#123456'},{...newSheet('Tinted'),tabColor:'#123456'});
  const zip=await JSZip.loadAsync(await exportXlsx(wb));
  const colors=['<tabColor theme="4"/>','<tabColor indexed="3"/>','<tabColor rgb="FF000000" tint="0.5"/>'];
  for(let i=0;i<colors.length;i++){
    const p='xl/worksheets/sheet'+(i+1)+'.xml';
    zip.file(p,(await zip.file(p)!.async('string')).replace('<tabColor rgb="FF123456"/>',colors[i]));
  }
  zip.file('xl/theme/theme1.xml','<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Test"><a:accent1><a:srgbClr val="A1B2C3"/></a:accent1></a:clrScheme></a:themeElements></a:theme>');
  const back=await importXlsx(await zip.generateAsync({type:'uint8array'}));
  expect(back.sheets.map(s=>s.tabColor)).toEqual(['#A1B2C3','#00FF00','#808080']);
  expect((await importXlsx(await exportXlsx(back))).sheets.map(s=>s.tabColor)).toEqual(['#A1B2C3','#00FF00','#808080']);
});
