import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newSheet} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportOds,importOds,excelToOdf,odfToExcel} from '../src/sheets/ods';
import {dataUriToBytes,sizeToPt} from '../src/io/util';

it('P11-025 refuses explicit ODF cross-sheet ranges instead of silently evaluating on one sheet',async()=>{
 expect(odfToExcel('of:=SUM([$Data.A1:$DATA.A2])')).toBe('SUM(Data!A1:A2)');
 expect(odfToExcel('of:=SUM([.A1:$Data.A2])','Data')).toBe('SUM(A1:A2)');
 expect(()=>odfToExcel('of:=SUM([$Data.A1:$Other.A2])')).toThrow(/różne arkusze/);
 const sheet=newSheet('Data');sheet.cells['0,0']={f:'SUM(A2:A3)'};
 const zip=await JSZip.loadAsync(await exportOds({sheets:[sheet,newSheet('Other')]}));
 const path='content.xml',xml=await zip.file(path)!.async('string');
 const changed=xml.replace('of:=SUM([.A2:.A3])','of:=SUM([$Data.A2:$Other.A3])');
 expect(changed).not.toBe(xml);
 zip.file(path,changed);
 await expect(importOds(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/różne arkusze/);
});
it('P11-026 keeps double quotes inside apostrophe-quoted sheet names through ODS conversion and round trip',async()=>{
 const data=newSheet('A"B'),summary=newSheet('Summary');
 data.cells['0,0']={v:19};data.cells['1,0']={v:23};
 const f='SUM(\'A"B\'!A1:A2)&" units"';
 summary.cells['0,0']={f};
 expect(odfToExcel(excelToOdf(f))).toBe(f);
 const wb=await importOds(await exportOds({sheets:[data,summary]}));
 expect(wb.sheets[1].cells['0,0'].f).toBe(f);
 expect(new Evaluator(wb).value(1,0,0)).toBe('42 units');
});
it('P11-027 supports absolute CSS font sizes without guessing relative units or overflow',()=>{
 expect(sizeToPt('1in')).toBe(72);
 expect(sizeToPt('2.54cm')).toBeCloseTo(72);
 expect(sizeToPt('25.4mm')).toBeCloseTo(72);
 expect(sizeToPt('6pc')).toBe(72);
 expect(sizeToPt('101.6q')).toBeCloseTo(72);
 expect(sizeToPt('16px')).toBe(12);
 expect(sizeToPt('1em')).toBeNull();
 expect(sizeToPt('0cm')).toBeNull();
});
it('P11-028 accepts UTF-8 data URI image parameters while preserving exact SVG bytes',()=>{
 const svg='<svg xmlns="http://www.w3.org/2000/svg"><text>Łódź</text></svg>';
 const uri='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(svg);
 const decoded=dataUriToBytes(uri)!;
 expect(decoded.mime).toBe('image/svg+xml');
 expect(new TextDecoder().decode(decoded.bytes)).toBe(svg);
 const base64=dataUriToBytes('data:image/svg+xml;charset=UTF-8;base64,PHN2Zy8+');
 expect(new TextDecoder().decode(base64!.bytes)).toBe('<svg/>');
 expect(dataUriToBytes('data:image/svg+xml;charset=utf-8,%ZZ')).toBeNull();
});
