import {it,expect} from 'vitest';
import {newDeck,type El} from '../src/slides/model';
import {ensureChartPreviews} from '../src/slides/chartPreview';
it('P19-068 rejects a corrupt generated PNG before attaching it to a chart',async()=>{
 const deck=newDeck();
 const chart:El={id:'chart',type:'chart',x:10,y:15,w:300,h:200,ch:{type:'column',title:'Chart',cats:['A'],series:[{name:'Series',vals:[10]}]}};
 deck.slides[0].els=[chart];
 const before=JSON.stringify(deck);
 await ensureChartPreviews(deck,async()=> 'data:image/png;base64,QUJD');
 expect(JSON.stringify(deck)).toBe(before);
 const png='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
 await ensureChartPreviews(deck,async()=>png);
 expect(deck.media[chart.img!]).toBe(png);
});
