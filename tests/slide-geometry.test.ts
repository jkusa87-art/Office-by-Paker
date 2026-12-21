import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newDeck,blankSlide} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

async function fixture(fmt:'pptx'|'odp', change:(xml:string)=>string){
  const deck=newDeck(),slide=blankSlide(); deck.slides=[slide];
  slide.els=[
    {type:'arrow',id:'a',grp:'g',x:10,y:15,w:40,h:20,line:'#123456'},
    {type:'rect',id:'b',grp:'g',x:100,y:80,w:70,h:30,fill:'#abcdef'}
  ];
  const zip=await JSZip.loadAsync(await (fmt==='pptx'?exportPptx:exportOdp)(deck));
  const path=fmt==='pptx'?'ppt/slides/slide1.xml':'content.xml';
  zip.file(path,change(await zip.file(path)!.async('string')));
  return (await (fmt==='pptx'?importPptx:importOdp)(await zip.generateAsync({type:'uint8array'}))).slides[0].els;
}
it('mirrors positions and arrow endpoints inside a flipped PPTX group',async()=>{
  const [a,b]=await fixture('pptx',s=>s.replace('<p:grpSpPr><a:xfrm><a:off x="127000"', '<p:grpSpPr><a:xfrm flipH="true" flipV="1"><a:off x="127000"'));
  expect(a).toMatchObject({x:130,y:90,w:40,h:20,fh:true,fv:true});
  expect(b).toMatchObject({x:10,y:15,w:70,h:30});
});
it('preserves children of a PPTX group with empty outer extents',async()=>{
  const [a]=await fixture('pptx',s=>s.replace(/<a:ext cx="2032000" cy="1206500"\/>/,'<a:ext cx="0" cy="0"/>'));
  expect(a).toMatchObject({x:10,y:15,w:40,h:20});
});
it('recognizes start-only arrows in PPTX',async()=>{
  const [a]=await fixture('pptx',s=>s.replace('a:tailEnd','a:headEnd'));
  expect(a).toMatchObject({type:'arrow',fh:true,fv:true});
});
it('recognizes start-only arrows in ODP',async()=>{
  const [a]=await fixture('odp',s=>s.replace('draw:marker-end=', 'draw:marker-start='));
  expect(a).toMatchObject({type:'arrow',fh:true,fv:true});
});
it('adds ODP nested group translations and element offsets',async()=>{
  const [a,b]=await fixture('odp',s=>s.replace('<draw:g>','<draw:g draw:transform="translate (1in -12pt)"><draw:g draw:transform="translate(2pc, 0)">').replace('</draw:g>','</draw:g></draw:g>').replace('<draw:line ', '<draw:line draw:transform="translate(3pt 6pt)" '));
  expect(a.x).toBeCloseTo(109,1);expect(a.y).toBeCloseTo(9,1);
  expect(b.x).toBeCloseTo(196,1);expect(b.y).toBeCloseTo(68,1);
});
it('locates Impress half-turn shapes using the translated opposite corner',async()=>{
  const [,b]=await fixture('odp',s=>s.replace(/svg:x="[^"]+" svg:y="[^"]+"/,'draw:transform="rotate (-3.14159265358979) translate (80pt 45pt)"'));
  expect(b.x).toBeCloseTo(10,1);expect(b.y).toBeCloseTo(15,1);
});
