import {afterEach,expect,it,vi} from 'vitest';
import {blankSlide,newDeck,tableCellStyle,tableCellEdge,formatTableGeometryRange,type Deck,type El} from '../src/slides/model';
import {mountSlides} from '../src/slides/slideapp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

const table=():El=>({id:'target-table',type:'table',x:10,y:15,w:240,h:120,cells:[['a','b'],['c','d'],['e','f']],line:'#999999',lineW:1,cellStyles:{'1:0':{b:true,borders:{left:{width:3,color:'#ff0000'},top:{width:0}},padding:{left:2,bottom:9}},'1:1':{b:false,borders:{left:{width:5,color:'#0000ff'},right:{width:4}},padding:{left:7,top:11}}}});
const area={r1:1,c1:0,r2:1,c2:1};
const deck=(t:El):Deck=>({...newDeck(),slides:[{...blankSlide(),els:[t]}]});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('P18-018 keeps unrelated edges and margins during selective geometry changes and native roundtrip',async()=>{
  const t=table(),original=structuredClone(t);
  expect(formatTableGeometryRange(t,area,{})).toBeUndefined();
  expect(formatTableGeometryRange(t,area,{padding:{left:-1}})).toBeUndefined();
  expect(t).toEqual(original);
  Object.assign(t,formatTableGeometryRange(t,area,{borders:{left:{color:'#00ff00'}},padding:{left:0}}));
  expect(tableCellEdge(t,tableCellStyle(t,1,0),'left')).toEqual({width:3,color:'#00ff00'});
  expect(tableCellEdge(t,tableCellStyle(t,1,1),'left')).toEqual({width:5,color:'#00ff00'});
  expect(tableCellStyle(t,1,0).borders?.top?.width).toBe(0);
  expect(tableCellStyle(t,1,1).borders?.right?.width).toBe(4);
  expect(tableCellStyle(t,1,0).padding).toEqual({left:0,bottom:9});
  expect(tableCellStyle(t,1,1).padding).toEqual({left:0,top:11});
  for(const d of [await importPptx(await exportPptx(deck(t))),await importOdp(await exportOdp(deck(t)))]){
    const n=d.slides[0].els.find(e=>e.type==='table')!;
    for(const [c,width] of [[0,3],[1,5]]){const st=tableCellStyle(n,1,c);expect(tableCellEdge(n,st,'left').width).toBeCloseTo(width,2);expect(tableCellEdge(n,st,'left').color).toBe('#00ff00');expect(st.padding?.left).toBe(0);}
  }
  Object.assign(t,formatTableGeometryRange(t,area,{borders:{left:{width:null,color:null}},padding:{left:null}}));
  for(const c of [0,1]){expect(tableCellEdge(t,tableCellStyle(t,1,c),'left')).toEqual({width:1,color:'#999999'});expect(tableCellStyle(t,1,c).padding?.left).toBeUndefined();}
  expect(tableCellStyle(t,1,0).padding?.bottom).toBe(9);expect(tableCellStyle(t,1,1).padding?.top).toBe(11);
});
