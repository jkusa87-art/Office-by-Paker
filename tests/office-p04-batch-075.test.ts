import {it,expect} from 'vitest';
import {newDeck,type El} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
import {exportPptx,importPptx} from '../src/slides/pptx';
it('P04-075 saving ODP without a usable chart preview fails explicitly instead of losing the chart',async()=>{
 const deck=newDeck();
 const chart:El={id:'chart',type:'chart',x:10,y:20,w:200,h:100,ch:{type:'column',title:'Dane',cats:['A'],series:[{name:'Kwota',vals:[2]}]}};
 deck.slides[0].els=[chart];
 const before=JSON.stringify(deck);
 await expect(exportOdp(deck)).rejects.toThrow(/PPTX/);
 expect(JSON.stringify(deck)).toBe(before);
 chart.img='missing';
 await expect(exportOdp(deck)).rejects.toThrow(/PPTX/);
 deck.media.missing='data:application/octet-stream;base64,QQ==';
 await expect(exportOdp(deck)).rejects.toThrow(/PPTX/);
 expect((await importPptx(await exportPptx(deck))).slides[0].els[0].ch?.series[0].vals).toEqual([2]);
 deck.media.missing='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a+ZkAAAAASUVORK5CYII=';
 expect((await importOdp(await exportOdp(deck))).slides[0].els[0].type).toBe('image');
});
