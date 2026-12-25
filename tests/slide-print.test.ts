import {expect,it} from 'vitest';
import {blankSlide,newDeck} from '../src/slides/model';
import {paintSlide} from '../src/slides/slideapp';
import {slidePrintSize} from '../src/slides/printSize';

it('fits and centers portrait slides on portrait A4',()=>{
  const size=slidePrintSize(540,960,false);
  expect(size.height).toBe(Math.floor(281*96/25.4));
  expect(size).toMatchObject({landscape:false,top:0});
  expect(size.left*2+size.width).toBeCloseTo(Math.floor(194*96/25.4));
});
it('balances margins on wide slides without offsetting PDF pages',()=>{
  expect(slidePrintSize(960,540,false).top).toBeGreaterThan(60);
  expect(slidePrintSize(960,540,true)).toMatchObject({top:0,left:0,width:1280,height:720});
});
it('renders horizontal and vertical connectors with nonempty SVG viewports',()=>{
  const deck=newDeck(),slide=blankSlide(); deck.slides=[slide];
  slide.els=[{id:'a',type:'arrow',x:10,y:15,w:40,h:0},{id:'b',type:'line',x:15,y:25,w:0,h:30}];
  const box=document.createElement('div');paintSlide(box,deck,slide);
  expect(Array.from(box.querySelectorAll('svg'),el=>el.getAttribute('viewBox'))).toEqual(['0 0 40 1','0 0 1 30']);
  expect(box.querySelector('line')?.getAttribute('y2')).toBe('0');
});
it('isolates marker references in copies of the master slide',()=>{
  const deck=newDeck();deck.master=blankSlide();
  deck.master.els=[{id:'a',type:'arrow',x:10,y:15,w:40,h:25}];
  const refs=[0,1].map(()=>{
    const box=document.createElement('div');paintSlide(box,deck,blankSlide());
    const id=box.querySelector('marker')!.id;
    expect(box.querySelector('line')?.getAttribute('marker-end')).toBe('url(#'+id+')');
    return id;
  });
  expect(refs[0]).not.toBe(refs[1]);
});
