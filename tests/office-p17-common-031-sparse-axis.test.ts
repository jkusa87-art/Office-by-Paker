import {describe,expect,it} from 'vitest';
import {sparseAxis,columns,rows} from '../src/sheets/axisGeometry';
import {newSheet} from '../src/sheets/model';

describe('P17-031 sparse axis positions and hit testing',()=>{
 it('does not allocate arrays proportional to a million-row worksheet, with exact offsets of hidden and custom rows',()=>{
  const a=sparseAxis(24,1048576,{100:36,1048575:45},{1:true,2:true,500000:true});
  expect(a.exceptionCount).toBe(5);expect(a.offset(3)).toBe(24);expect(a.locate(24)).toEqual({index:3,delta:0});
  expect(a.offset(1048576)).toBe(1048576*24-72+12+21);
  expect(a.size(500000)).toBe(0);
 });
 it('matches dense reference offsets and hit testing across custom, hidden and trailing hidden cells',()=>{
  for(let sample=0;sample<12;sample++){
   const h:Record<number,boolean>={},sizes:Record<number,number>={},dense=[0],limit=1000;
   for(let i=0;i<limit;i++){if((i*37+sample)%43===0)sizes[i]=i%79+1;if((i*53+sample)%41===0)h[i]=true;dense.push(dense[i]+(h[i]?0:sizes[i]??24));}
   const axis=sparseAxis(24,limit,sizes,h);
   for(let i=0;i<=limit;i++){
    expect(axis.offset(i)).toBe(dense[i]);
    if(dense[i]===dense[limit])continue;
    let expected=i;while(expected<limit&&dense[expected+1]===dense[i])expected++;
    expect(axis.locate(dense[i])).toEqual({index:expected,delta:0});
   }
   let last=limit-1;while(h[last])last--;
   expect(axis.locate(dense[limit]+500)).toEqual({index:last,delta:sizes[last]??24});
  }
 });
 it('preserves axis wrapper limits and preview priority; hidden rows remain hidden',()=>{
  const sh=newSheet('A');sh.colW[50]=100;sh.hiddenCols={51:true};sh.rowH={100:55};sh.hidden={101:true};
  const ca=columns(sh),ra=rows(sh);expect(ca.offset(52)).toBe(50*96+100);expect(ra.offset(102)).toBe(100*24+55);
  const a=sparseAxis(24,100,{5:40,7:60},{7:true},{index:5,size:24});expect(a.size(5)).toBe(24);expect(a.size(7)).toBe(0);expect(a.offset(8)).toBe(168);
  const all=sparseAxis(24,2,{}, {0:true,1:true});expect(all.locate(100)).toEqual({index:0,delta:0});
 });
});
