import {it,expect} from 'vitest';
import {noteOdfFormat,noteFormatFromOdf,noteRestartFromWord,noteRestartFromOdf,notePositionFromOdf} from '../src/io/note-format';
import {mountBorders} from '../src/sheets/borders';
import type {Sheet} from '../src/sheets/model';

it('P18-008: unknown note enumerations never resolve inherited object properties',()=>{
 for(const lookup of [noteOdfFormat,noteFormatFromOdf,noteRestartFromWord,noteRestartFromOdf,notePositionFromOdf]){
  for(const key of ['constructor','__proto__','toString','valueOf',null,42])expect(lookup(key)).toBeUndefined();
 }
 expect(noteOdfFormat('upperRoman')).toBe('I');
 expect(noteFormatFromOdf('a')).toBe('lowerLetter');
 expect(noteRestartFromWord('eachSect')).toBe('section');
 expect(noteRestartFromOdf('document')).toBe('continuous');
 expect(notePositionFromOdf('text')).toBe('beneathText');
});

it('P18-009: sparse border state counts canonical cells only, even after recovery of alias keys',()=>{
 const bg=document.createElement('div');
 bg.innerHTML='<div id="fc-bd"></div><select id="fc-bc"></select><select id="fc-bw"></select><span id="fc-caption"></span>';
 const sh:Sheet={name:'A',cells:{'0,0':{s:{bd:'t'}},'00,0':{s:{bd:'t'}}},colW:{},merges:[]};
 // One top boundary, a tall selection forces the sparse path. The alias
 // must not count the same top edge twice and change a true state to mixed.
 mountBorders(bg,{}, {r1:0,c1:0,r2:4095,c2:0},sh);
 expect(bg.querySelector('[data-edge=t]')?.getAttribute('aria-pressed')).toBe('true');
});
