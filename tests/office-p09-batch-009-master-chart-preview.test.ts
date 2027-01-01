import JSZip from 'jszip';
import { expect,it,vi } from 'vitest';
import { newDeck,type El } from '../src/slides/model';
import { ensureChartPreviews } from '../src/slides/chartPreview';
import { exportOdp,importOdp } from '../src/slides/odp';

it('generates the missing ODP image fallback for master charts as well as slide charts without replacing existing previews',async()=>{
  const deck=newDeck();
  const png='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
  const chart=(id:string):El=>({id,type:'chart',x:10,y:15,w:300,h:200,ch:{type:'column',title:id,cats:['A'],series:[{name:'Series',vals:[10]}]}});
  const normal=chart('Normal'),existing={...chart('Existing'),img:'already'};
  const master=chart('Master');
  deck.media.already=png;
  deck.slides[0].els=[normal,existing];
  deck.master={els:[master]};
  const render=vi.fn(async(_el:El)=>png);
  await ensureChartPreviews(deck,render);
  expect(render.mock.calls.map(([el])=>el.id)).toEqual(['Normal','Master']);
  expect(deck.media[master.img!]).toBe(png);
  expect(deck.media[normal.img!]).toBe(png);
  expect(existing.img).toBe('already');
  await ensureChartPreviews(deck,render);
  expect(render).toHaveBeenCalledTimes(2);
  const back=await importOdp(await exportOdp(deck));
  const exported=back.master!.els[0];
  expect(exported.ch?.series[0].vals).toEqual([10]);
  expect(Object.keys((await JSZip.loadAsync(await exportOdp(deck))).files).some(f=>f.startsWith('Pictures/'))).toBe(true);
});
