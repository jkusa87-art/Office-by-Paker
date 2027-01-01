import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {rasterizePng} from '../src/io/raster-image';
import {parseBorders,bordersData} from '../src/io/table-format';
import {packageImage} from '../src/io/package-image';
import PakerZip from '../src/io/paker-zip.mjs';

it('P18-034: a manual line break introduced by replace retains marks across the replaced text',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p><strong>AxxB</strong></p>'});
 try{
 const ad=writerFindAdapter(ed);
 expect(ad.search('xx',{matchCase:true,whole:false})).toBe(1);
 expect(ad.replaceAll('Y\nZ')).toBe(1);
 const runs=ed.getJSON().content![0].content!;
 const br=runs.find(n=>n.type==='hardBreak')!;
 expect(br.marks?.some(m=>m.type==='bold')).toBe(true);
 expect(ed.getText()).toContain('AY');
 expect(ed.getText()).toContain('ZB');
 }finally{ed.destroy();}
});
it('P18-035: export raster decode and canvas encoding have a bounded wait, and late bitmaps are closed',async()=>{
 vi.useFakeTimers();
 try{
 const close=vi.fn();
 let late!:(v:unknown)=>void;
 vi.stubGlobal('createImageBitmap',()=>new Promise(resolve=>{late=resolve;}));
 vi.stubGlobal('Image',undefined);
 const p=rasterizePng(Uint8Array.of(1),'image/webp');
 await vi.advanceTimersByTimeAsync(10000);
 expect(await p).toBeNull();
 late({width:2,height:2,close});await Promise.resolve();
 expect(close).toHaveBeenCalledOnce();
 close.mockClear();
 vi.stubGlobal('createImageBitmap',async()=>({width:2,height:2,close}));
 vi.stubGlobal('OffscreenCanvas',class {
  getContext(){return {drawImage(){}};}
  convertToBlob(){return new Promise(()=>{});}
 });
 const q=rasterizePng(Uint8Array.of(1),'image/svg+xml');
 await vi.advanceTimersByTimeAsync(10000);
 expect(await q).toBeNull();
 expect(close).toHaveBeenCalledOnce();
 }finally{vi.useRealTimers();vi.unstubAllGlobals();}
});
it('P18-036: malformed packed Writer borders cannot be interpreted as valid hidden or hexadecimal-width borders',()=>{
 for(const bad of ['none,-,-,-','none:0,-,-,-','none:NaN:auto,-,-,-','single:0x10:000000,-,-,-','none:0:bad,-,-,-','single:4:000000:extra,-,-,-'])
  expect(parseBorders(bad)).toBeNull();
 const normal={top:{style:'none' as const,size:0,color:'auto'},right:{style:'double' as const,size:12,color:'AABBCC'}};
 expect(parseBorders(bordersData(normal))).toEqual(normal);
});
it('P18-037: ambiguous encoded archive image paths are refused even if a literal matching ZIP entry exists',async()=>{
 const zip=new PakerZip();
 for(const path of ['%2e%2e/image.png','dir%2fimage.png','bad%00.png','%2e%2e/bad%ZZ.png','good%20name.png','good name.png'])
  zip.file(path,'image bytes');
 for(const path of ['%2e%2e/image.png','dir%2fimage.png','bad%00.png','%2e%2e/bad%ZZ.png','dir\\image.png'])
  expect(await packageImage(zip,path)).toBeNull();
 expect(await packageImage(zip,'good%20name.png')).toMatch(/^data:image\/png;base64,/);
});
