import { expect, it } from 'vitest';
import { blankSlide, moveSlideLayer, newDeck, type El } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';

it('moves a group one full layer forward or backward without splitting either group',async()=>{
  const shape=(id:string,x:number,grp?:string):El=>({id,type:'rect',x,y:20,w:40,h:30,fill:'#123456',alt:id,grp});
  const a=shape('a',10,'one'),b=shape('b',20,'one'),c=shape('c',30,'two'),d=shape('d',40,'two'),e=shape('e',50);
  const deck=newDeck(),slide=blankSlide(); deck.slides=[slide]; slide.els=[a,b,c,d,e];
  expect(moveSlideLayer(slide,['a'],1)).toBe(true);
  expect(slide.els.map(el=>el.id)).toEqual(['c','d','a','b','e']);
  expect(moveSlideLayer(slide,['a','b'],-1)).toBe(true);
  expect(slide.els.map(el=>el.id)).toEqual(['a','b','c','d','e']);
  expect(moveSlideLayer(slide,['a','b'],-1)).toBe(false);
  expect(moveSlideLayer(slide,['a','b'],1)).toBe(true);
  expect(slide.els.map(el=>el.x)).toEqual([30,40,10,20,50]);
  for(const copy of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]) {
    const els=copy.slides[0].els;
    expect(els.map(el=>el.alt)).toEqual(['c','d','a','b','e']);
    expect(els[0].grp).toBeTruthy();expect(els[1].grp).toBe(els[0].grp);
    expect(els[2].grp).toBeTruthy();expect(els[3].grp).toBe(els[2].grp);
    expect(els[0].grp).not.toBe(els[2].grp);expect(els[4].grp).toBeUndefined();
  }
});

