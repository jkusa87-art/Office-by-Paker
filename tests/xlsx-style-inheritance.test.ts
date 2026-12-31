import { expect, test } from 'vitest';
import JSZip from 'jszip';
import { newWorkbook } from '../src/sheets/model';
import { formatValue } from '../src/sheets/format';
import { importXlsx, exportXlsx } from '../src/sheets/xlsx';

async function fixture() {
  const wb = newWorkbook();
  const zip = await JSZip.loadAsync(await exportXlsx(wb));
  const path = 'xl/worksheets/sheet1.xml';
  const sheet = await zip.file(path)!.async('string');
  const row = Array.from({length:8},(_,i) => `<c s="${i}"><v>1.5</v></c>`).join('');
  zip.file(path, sheet.replace(/<sheetData>.*?<\/sheetData>/, '<sheetData><row>'+row+'</row></sheetData>'));
  zip.file('xl/theme/theme1.xml', `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    <a:themeElements><a:clrScheme><a:dk1><a:sysClr val="windowText" lastClr="112233"/></a:dk1>
    <a:accent1><a:srgbClr val="008000"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`);
  zip.file('xl/styles.xml', `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <fonts><font/><font><b/><color theme="1"/></font><font><color indexed="10"/></font></fonts>
    <fills><fill/><fill><patternFill patternType="solid"><fgColor theme="4" tint="0.5"/></patternFill></fill></fills>
    <borders><border/><border><bottom style="medium"><color indexed="0"/></bottom></border></borders>
    <cellStyleXfs><xf fontId="1" borderId="1" fillId="1" numFmtId="10"><alignment horizontal="right" wrapText="1"/></xf></cellStyleXfs>
    <cellXfs>
      <xf/><xf xfId="0"/><xf xfId="0" fontId="2" fillId="0" applyFont="false" applyFill="0"/>
      <xf xfId="0" fontId="2" borderId="0" fillId="0" numFmtId="0"><alignment horizontal="left"/></xf>
      <xf numFmtId="20"/><xf numFmtId="21"/><xf numFmtId="45"/><xf numFmtId="46"/>
    </cellXfs>
    <colors><indexedColors><rgbColor rgb="FF123456"/></indexedColors></colors></styleSheet>`);
  return importXlsx(await zip.generateAsync({type:'uint8array'}));
}

test('XLSX uses named base styles, theme luminance and palette overrides', async () => {
  const wb = await fixture();
  const cells = wb.sheets[0].cells;
  const inherited = {b:true,color:'#112233',bg:'#40ff40',bd:'b',bw:'medium',bc:'#123456',align:'right',wrap:true,fmt:'0.00%'};
  // `raw` wskazuje zachowany oryginalny zapis wypełnienia i ramki.
  expect({...cells['0,1'].s,raw:undefined}).toEqual({...inherited,raw:undefined});
  expect({...cells['0,2'].s,raw:undefined}).toEqual({...inherited,raw:undefined});
  expect(cells['0,3'].s).toEqual({color:'#ff0000',align:'left'});
  const back = await importXlsx(await exportXlsx(wb));
  expect({...back.sheets[0].cells['0,1'].s,raw:undefined}).toEqual({...inherited,raw:undefined});
});

test('XLSX built-in clock formats and elapsed time stay distinct', async () => {
  const cells = (await fixture()).sheets[0].cells;
  expect([4,5,6,7].map(c => formatValue(1.5, cells['0,'+c].s?.fmt))).toEqual(['12:00','12:00:00','00:00','36:00:00']);
});
