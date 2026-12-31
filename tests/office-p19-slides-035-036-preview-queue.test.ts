import {expect,it,vi} from 'vitest';
import {newDeck,type El} from '../src/slides/model';
import {ensureChartPreviews} from '../src/slides/chartPreview';
const png='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
const chart=(id:string):El=>({id,type:'chart',x:10,y:15,w:300,h:200,ch:{type:'column',title:id,cats:['A'],series:[{name:'Series',vals:[10]}]}});
it('P19-035: chart preview rendering uses at most two concurrent jobs and retains every result',async()=>{
 const deck=newDeck(),charts=['A','B','C','D','E'].map(chart);deck.slides[0].els=charts;
 let active=0,peak=0;const releases:(()=>void)[]=[];
 const render=vi.fn(async(_el:El)=>{active++;peak=Math.max(peak,active);await new Promise<void>(resolve=>releases.push(resolve));active--;return png;});
 const done=ensureChartPreviews(deck,render);
 expect(render).toHaveBeenCalledTimes(2);
 for(let i=0;i<5;i++){await vi.waitFor(()=>expect(releases.length).toBeGreaterThan(0));releases.shift()!();}
 await done;
 expect(peak).toBe(2);expect(render).toHaveBeenCalledTimes(5);
 expect(new Set(charts.map(el=>el.img)).size).toBe(5);
 expect(charts.every(el=>deck.media[el.img!]===png)).toBe(true);
});
it('P19-036: corrupt or unsupported cached chart previews are regenerated while valid previews remain',async()=>{
 const deck=newDeck(),a={...chart('A'),img:'bad'},b={...chart('B'),img:'unsupported'},c={...chart('C'),img:'valid'};
 deck.slides[0].els=[a,b,c];
 deck.media.bad='data:image/png;base64,QUJD';
 deck.media.unsupported='data:text/plain;base64,YQ==';
 deck.media.valid=png;
 const render=vi.fn(async(_el:El)=>png);
 await ensureChartPreviews(deck,render);
 expect(render.mock.calls.map(([el])=>el.id)).toEqual(['A','B']);
 expect(deck.media[a.img]).toBe(png);expect(deck.media[b.img]).toBe(png);expect(c.img).toBe('valid');
 expect(a.img).not.toBe('bad');expect(b.img).not.toBe('unsupported');
});
