import {expect,it} from 'vitest';
import {newSheet} from '../src/sheets/model';
import {readRules,writeRules} from '../src/sheets/rules';

const xml=(s:string)=>new DOMParser().parseFromString(s,'application/xml');
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';

it('P02-078 imports conditional styles and validation from namespace-prefixed XLSX XML',()=>{
 const sh=newSheet('Rules');
 const sheet=xml('<s:worksheet xmlns:s="'+ns+'" xmlns:other="urn:other"><other:conditionalFormatting sqref="Z9"><other:cfRule type="containsBlanks"/></other:conditionalFormatting><s:conditionalFormatting sqref="A1"><s:cfRule type="cellIs" dxfId="0" operator="equal" priority="1"><s:formula>7</s:formula></s:cfRule></s:conditionalFormatting><s:dataValidations><s:dataValidation type="whole" sqref="B2" operator="between"><s:formula1>1</s:formula1><s:formula2>9</s:formula2></s:dataValidation></s:dataValidations></s:worksheet>');
 const styles=xml('<s:styleSheet xmlns:s="'+ns+'"><s:dxfs><s:dxf><s:font><s:b/><s:color rgb="FFFF0000"/></s:font></s:dxf></s:dxfs></s:styleSheet>');
 readRules(sheet,styles,sh);
 expect(sh.cf).toEqual([{r1:0,c1:0,r2:0,c2:0,op:'eq',v1:'7',v2:undefined,b:true,color:'#ff0000',bg:undefined}]);
 expect(sh.dv).toEqual([{r1:1,c1:1,r2:1,c2:1,kind:'whole',min:1,max:9}]);
});

it('P02-079 exports normalized RGB rules and matching valid palette counts instead of malformed XML attributes',()=>{
 const sh=newSheet('Rules'), rect={r1:0,c1:0,r2:1,c2:1};
 sh.cf=[{...rect,op:'eq',v1:'7',color:'#abc',bg:'#12" bogus="1',b:true}];
 sh.scales=[{...rect,colors:['#abc','bad','#123456']},{...rect,colors:['bad']},{...rect,colors:['#123456']}];
 const {dxfs,sheetXml}=writeRules([sh]);
 const doc=xml('<root>'+dxfs+sheetXml[0]+'</root>');
 expect(doc.getElementsByTagName('parsererror')).toHaveLength(0);
 expect(doc.querySelector('dxf font color')?.getAttribute('rgb')).toBe('FFAABBCC');
 expect(doc.querySelector('dxf fill')).toBeNull();
 const scales=[...doc.querySelectorAll('colorScale')];
 expect(scales).toHaveLength(3);
 expect(scales.map(s=>[...s.querySelectorAll('color')].map(c=>c.getAttribute('rgb')))).toEqual([['FFAABBCC','FF123456'],['FF2B6CB0','FF2B6CB0'],['FF123456','FF123456']]);
 for(const s of scales)expect(s.querySelectorAll('cfvo')).toHaveLength(s.querySelectorAll('color').length);
});
