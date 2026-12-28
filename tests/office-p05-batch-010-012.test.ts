import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newDeck} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
async function shapeZip(){
 const deck=newDeck();deck.slides[0].els=[{id:'shape',type:'rect',x:10,y:20,w:200,h:100}];
 return JSZip.loadAsync(await exportOdp(deck));
}
async function rewrite(zip:JSZip,change:(s:string)=>string){
 const xml=await zip.file('content.xml')!.async('string');
 const changed=change(xml);expect(changed).not.toBe(xml);zip.file('content.xml',changed);
 return zip.generateAsync({type:'uint8array'});
}
it('P05-010 ODP missing image must not disappear silently',async()=>{
 const deck=newDeck();deck.media.m='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a+ZkAAAAASUVORK5CYII=';
 deck.slides[0].els=[{id:'image',type:'image',x:10,y:20,w:200,h:100,img:'m'}];
 const zip=await JSZip.loadAsync(await exportOdp(deck));
 const path=Object.keys(zip.files).find(p=>p.startsWith('Pictures/')&&!zip.files[p].dir)!;
 expect(path).toBeTruthy();zip.remove(path);
 await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/Nie można odczytać obrazu ODP/);
});
it('P05-011 ODP refuses malformed translation instead of moving a shape to the wrong origin',async()=>{
 const valid=await rewrite(await shapeZip(),s=>s.replace('<draw:custom-shape ','<draw:custom-shape draw:transform="translate(2cm 1cm)" '));
 const shape=(await importOdp(valid)).slides[0].els[0];expect(shape.x).toBeCloseTo(10+2*72/2.54,1);
 const broken=await rewrite(await shapeZip(),s=>s.replace('<draw:custom-shape ','<draw:custom-shape draw:transform="translate(2zz 1cm)" '));
 await expect(importOdp(broken)).rejects.toThrow(/przesunięcie obiektu ODP/);
});
it('P05-012 ODP rejects explicit invalid or overflowing object geometry and accepts zero origins',async()=>{
 const invalid=await rewrite(await shapeZip(),s=>s.replace(/(<draw:custom-shape\b[^>]*svg:x=")[^"]+(")/,'$1invalid$2'));
 await expect(importOdp(invalid)).rejects.toThrow(/geometria obiektu ODP/);
 const large='1'+'0'.repeat(308)+'in';
 const overflow=await rewrite(await shapeZip(),s=>s.replace(/(<draw:custom-shape\b[^>]*svg:width=")[^"]+(")/,(_,a,b)=>a+large+b));
 await expect(importOdp(overflow)).rejects.toThrow(/geometria obiektu ODP/);
 const zero=await rewrite(await shapeZip(),s=>s.replace(/(<draw:custom-shape\b[^>]*svg:x=")[^"]+(")/,(_,a,b)=>a+'0'+b));
 expect((await importOdp(zero)).slides[0].els[0].x).toBe(0);
});
