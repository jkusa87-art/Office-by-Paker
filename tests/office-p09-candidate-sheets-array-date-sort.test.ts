import {it,expect} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {dateToSerial} from '../src/sheets/format';
import {readChartData,chartSvg} from '../src/sheets/chart';
function calc(f:string) {
 const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};
 return new Evaluator(wb).value(0,0,0);
}
function grid(f:string,source:(string|number|boolean|null)[][],height:number,width:number){
 const wb=newWorkbook(),sh=wb.sheets[0];
 source.forEach((row,r)=>row.forEach((v,c)=>{if(v!==null)sh.cells[r+','+c]={v};}));
 sh.cells['10,0']={f};
 const ev=new Evaluator(wb);
 return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>{
  const v=ev.value(0,r+10,c);return v===null||typeof v==='string'||typeof v==='number'||typeof v==='boolean'?v:String(v);
 }));
}
it('checks DATE result after normalizing month and day',()=>{
 expect(String(calc('DATE(9999,13,1)'))).toBe('#LICZBA!');
 expect(String(calc('DATE(9999,12,32)'))).toBe('#LICZBA!');
 expect(calc('DATE(2025,13,1)')).toBe(dateToSerial(new Date(Date.UTC(2026,0,1))));
});
it('extracts whole calendar day before sub-millisecond rounding',()=>{
 const next=dateToSerial(new Date(Date.UTC(2026,0,1))),v=next-0.000000003;
 expect(calc(`YEAR(${v})`)).toBe(2025);expect(calc(`MONTH(${v})`)).toBe(12);expect(calc(`DAY(${v})`)).toBe(31);
 expect(calc(`WEEKDAY(${v},2)`)).toBe(3);expect(calc(`WEEKDAY(${v},)`)).toBe(4);
 expect(calc(`EDATE(${v},1)`)).toBe(dateToSerial(new Date(Date.UTC(2026,0,31))));
 expect(calc(`EOMONTH(${v},0)`)).toBe(next-1);
});
it('uses default optional SEQUENCE arguments even with explicit empty slots',()=>{
 expect(grid('SEQUENCE(,3,,2)',[],1,3)).toEqual([[1,3,5]]);
 expect(grid('SEQUENCE(2,,5,3)',[],2,1)).toEqual([[5],[8]]);
 expect(String(calc('SEQUENCE(1,1,1,1,9)'))).toBe('#ARG!');
 expect(String(calc('SEQUENCE()'))).toBe('#ARG!');
});
it('uses omitted SORT index or direction defaults and refuses extra arguments',()=>{
 expect(grid('SORT(A1:A3,,-1)',[[2],[4],[1]],3,1)).toEqual([[4],[2],[1]]);
 expect(grid('SORT(A1:A3,1,)',[[2],[4],[1]],3,1)).toEqual([[1],[2],[4]]);
 expect(grid('SORT(A1:A3,1,1,0,5)',[[2],[4],[1]],1,1)).toEqual([['#ARG!']]);
});
it('SORT keeps numbers before text and blanks last, without coercion to strings',()=>{
 const source=[[10],['2'],[2],[null],['A'],[false]];
 expect(grid('SORT(A1:A6)',source,6,1)).toEqual([[2],[10],['2'],['A'],[false],[null]]);
 expect(grid('SORT(A1:A6,1,-1)',source,6,1)).toEqual([[false],['A'],['2'],[10],[2],[null]]);
});
it('UNIQUE compares text without case and retains first spelling and value types',()=>{
 const source=[['Alpha'],['ALPHA'],['Beta'],['beta'],[1],['1']];
 expect(grid('UNIQUE(A1:A6)',source,4,1)).toEqual([['Alpha'],['Beta'],[1],['1']]);
 expect(grid('UNIQUE(A1:A6,FALSE,TRUE)',source,2,1)).toEqual([[1],['1']]);
});
it('FILTER explicitly omitted empty fallback retains the default no-result error',()=>{
 expect(grid('FILTER(A1:A2,B1:B2,)',[[3,false],[7,false]],1,1)).toEqual([['#N/D!']]);
 expect(grid('FILTER(A1:A2,B1:B2,"")',[[3,false],[7,false]],1,1)).toEqual([['']]);
});
it('explicitly omitted WRAPROWS and WRAPCOLS padding returns default error',()=>{
 const source=[[1],[2],[3]];
 expect(grid('WRAPROWS(A1:A3,2,)',source,2,2)).toEqual([[1,2],[3,'#N/D!']]);
 expect(grid('WRAPCOLS(A1:A3,2,)',source,2,2)).toEqual([[1,3],[2,'#N/D!']]);
});
it('maps wildcard search match inside expanded case-folded characters to original position',()=>{
 expect(calc('SEARCH("\u0307?","İB",1)')).toBe(1);
 expect(calc('SEARCH("B","İB",1)')).toBe(2);
 expect(calc('SEARCH("B?","İBC",1)')).toBe(2);
});
it('line, area and scatter charts omit missing measurements but retain genuine zeroes',()=>{
 const dataRows=[['A',5],['B',null],['C',0],['D',7]];
 const data=readChartData((r,c)=>dataRows[r]?.[c],{r1:0,c1:0,r2:3,c2:1,type:'line'});
 expect(data.series[0].missing).toEqual([false,true,false,false]);
 const line=chartSvg({type:'line',title:''},data,440,260);
 expect(line.match(/<circle /g)).toHaveLength(3);expect(line.match(/<polyline /g)).toHaveLength(1);
 expect(line).toContain('C = 0');expect(line).not.toContain('B = 0');
 const area=chartSvg({type:'area',title:''},data,440,260);
 expect(area.match(/<polygon /g)).toHaveLength(1);
 const xyRows=[[10,5],[20,null],[30,0],[40,7]];
 const xy=readChartData((r,c)=>xyRows[r]?.[c],{r1:0,c1:0,r2:3,c2:1,type:'scatter'});
 const scatter=chartSvg({type:'scatter',title:''},xy,440,260);
 expect(scatter.match(/<circle /g)).toHaveLength(3);
 expect(scatter).toContain('30 ; 0');expect(scatter).not.toContain('20 ; 0');
});
