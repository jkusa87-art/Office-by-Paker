import {expect,it} from 'vitest';
import {newDeck,type El} from '../src/slides/model';
import {ensureChartPreviews} from '../src/slides/chartPreview';
const png='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
const chart=(id:string):El=>({id,type:'chart',x:10,y:15,w:300,h:200,ch:{type:'column',title:id,cats:['A'],series:[{name:'Series',vals:[10]}]}});
it('P19-073 a failed chart renderer does not discard independent successful previews',async()=>{
 const deck=newDeck(),charts=['A','B','C'].map(chart);deck.slides[0].els=charts;
 await ensureChartPreviews(deck,async el=>{if(el.id==='A')throw new Error('render failed');return png;});
 expect(charts[0].img).toBeUndefined();expect(deck.media[charts[1].img!]).toBe(png);expect(deck.media[charts[2].img!]).toBe(png);
});
it('P19-074 stale chart data or geometry cannot attach a preview after editing',async()=>{
 const deck=newDeck(),a=chart('A'),b=chart('B');deck.slides[0].els=[a,b];
 let finish!: (value:string)=>void;
 const pending=new Promise<string>(resolve=>{finish=resolve;});
 const done=ensureChartPreviews(deck,()=>pending);
 a.ch!.title='New title';b.w=500;
 finish(png);await done;
 expect(a.img).toBeUndefined();expect(b.img).toBeUndefined();expect(Object.keys(deck.media)).toEqual([]);
 await ensureChartPreviews(deck,async()=>png);
 expect(deck.media[a.img!]).toBe(png);expect(deck.media[b.img!]).toBe(png);
});
it('P19-075 a chart removed while rendering does not leak an orphan preview into deck media',async()=>{
 const deck=newDeck(),a=chart('A'),b=chart('B');deck.slides[0].els=[a,b];
 let finish!: (value:string)=>void;
 const pending=new Promise<string>(resolve=>{finish=resolve;});
 const done=ensureChartPreviews(deck,()=>pending);
 deck.slides[0].els=[b];finish(png);await done;
 expect(a.img).toBeUndefined();expect(deck.media[b.img!]).toBe(png);
 expect(Object.keys(deck.media)).toEqual([b.img]);
});
