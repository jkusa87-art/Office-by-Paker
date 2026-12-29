import { expect, it } from 'vitest';
import { blankSlide, groupSlideElements, newDeck, type El } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';

it('keeps non-adjacent grouped objects together in the stacking order and in both presentation formats', async()=>{
  const shape=(id:string,x:number,fill:string):El=>({id,type:'rect',x,y:20,w:40,h:30,fill,alt:id});
  const a=shape('a',10,'#123456'), b=shape('b',20,'#234567'), c=shape('c',30,'#345678'), d=shape('d',40,'#456789');
  const deck=newDeck(), slide=blankSlide(); deck.slides=[slide]; slide.els=[a,b,c,d];
  const group=groupSlideElements(slide,[c,a]);
  expect(group).toBeTruthy();
  expect(slide.els.map(e=>e.id)).toEqual(['b','a','c','d']);
  expect(slide.els.map(e=>e.grp)).toEqual([undefined,group,group,undefined]);
  expect(slide.els.map(e=>e.x)).toEqual([20,10,30,40]);
  for(const copy of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]) {
    const els=copy.slides[0].els;
    expect(els.map(e=>e.alt)).toEqual(['b','a','c','d']);
    expect(els[1].grp).toBeTruthy();
    expect(els[2].grp).toBe(els[1].grp);
    expect(els[0].grp).toBeUndefined();expect(els[3].grp).toBeUndefined();
  }
});

