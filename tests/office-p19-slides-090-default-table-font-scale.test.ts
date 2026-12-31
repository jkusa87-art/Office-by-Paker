import {describe,it,expect} from 'vitest';
import {resizeDeckCanvas,tableCellBase} from '../src/slides/model';
import type {Deck,El} from '../src/slides/model';
describe('P19-090: resize table default text',()=>{
 it('scales inherited table font alongside explicit cell overrides and rejects invalid size atomically',()=>{
  const el:El={id:'t',type:'table',x:10,y:10,w:400,h:200,cells:[['a','b']],cellStyles:{'0:1':{size:30}}};
  const deck:Deck={w:960,h:540,slides:[{els:[el]}],media:{}};
  expect(tableCellBase(el,0).size).toBe(18);
  expect(resizeDeckCanvas(deck,480,270)).toBe(true);
  expect(tableCellBase(el,0).size).toBe(9);
  expect(el.cellStyles!['0:1'].size).toBe(15);
  expect(el.w).toBe(200);
  const before=JSON.stringify(deck);
  expect(resizeDeckCanvas(deck,10,5.625)).toBe(false);
  expect(JSON.stringify(deck)).toBe(before);
 });
});
