import {expect,it} from 'vitest';
import {parseSeparated} from '../src/io/delimited';
import {newSheet} from '../src/sheets/model';
import {readRules,sparkSvg} from '../src/sheets/rules';

const xml=(s:string)=>new DOMParser().parseFromString(s,'application/xml');
const rule=(op='equal')=>xml('<worksheet><conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="0" priority="1" operator="'+op+'"><formula>1</formula></cfRule></conditionalFormatting></worksheet>');
const styles=(contents:string)=>xml('<styleSheet><dxfs count="1"><dxf>'+contents+'</dxf></dxfs></styleSheet>');

it('P02-073 rejects trailing characters after a closed quoted field without breaking escaped quotes or empty cells',()=>{
 for(const s of ['"a"b,c','""x,y','"a" "b"'])expect(()=>parseSeparated(s,',')).toThrow('Niepoprawny znak');
 expect(parseSeparated('"a""b",""\r\n"c",d',',')).toEqual([['a"b',''],['c','d']]);
 expect(parseSeparated('"a"\t"b"','\t')).toEqual([['a','b']]);
});

it('P02-074 uses foreground color for a solid differential fill',()=>{
 const sh=newSheet('Rules');
 readRules(rule(),styles('<fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FF0000FF"/></patternFill></fill>'),sh);
 expect(sh.cf?.[0]?.bg).toBe('#ff0000');
});

it('P02-075 explicit false bold attributes do not turn conditional cells bold',()=>{
 for(const val of ['0','false','off','1','true']){
  const sh=newSheet('Rules');readRules(rule(),styles('<font><b val="'+val+'"/></font>'),sh);
  expect(sh.cf?.[0]?.b).toBe(val==='1'||val==='true');
 }
 const sh=newSheet('Rules');readRules(rule(),styles('<font><b/></font>'),sh);expect(sh.cf?.[0]?.b).toBe(true);
});

it('P02-076 unsupported conditional operators cannot resolve inherited object properties',()=>{
 for(const op of ['constructor','toString','__proto__','invalid']){
  const sh=newSheet('Rules');readRules(rule(op),null,sh);expect(sh.cf??[]).toEqual([]);
 }
 const sh=newSheet('Rules');readRules(rule(),null,sh);expect(sh.cf?.[0]?.op).toBe('eq');
});

it('P02-077 a line sparkline with one numeric sample renders a visible dot at its actual position',()=>{
 const svg=xml(sparkSvg([null,null,7], 'line','#123456'));
 const dot=svg.querySelector('circle');expect(dot?.getAttribute('cx')).toBe('98.0');expect(dot?.getAttribute('fill')).toBe('#123456');
 expect(xml(sparkSvg([7],'line','#123456')).querySelector('circle')?.getAttribute('cx')).toBe('50.0');
 expect(xml(sparkSvg([1,2],'line','#123456')).querySelector('polyline')).not.toBeNull();
});
