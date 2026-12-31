import {afterEach,it,expect,vi} from 'vitest';
import {rasterFallback,rasterizePng} from '../src/io/raster-image';
import {bytesToDataUri} from '../src/io/util';
afterEach(()=>{vi.unstubAllGlobals();vi.useRealTimers();});
const png=Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0E0AAAAASUVORK5CYII='),c=>c.charCodeAt(0));
function bmp(){
 const b=new Uint8Array(58),v=new DataView(b.buffer);b[0]=66;b[1]=77;v.setUint32(2,58,true);v.setUint32(10,54,true);v.setUint32(14,40,true);v.setInt32(18,1,true);v.setInt32(22,1,true);v.setUint16(26,1,true);v.setUint16(28,24,true);return b;
}
const source=new Uint8Array([1]);
function adapter(bytes:Uint8Array,opts:{width?:number;close?:()=>void;read?:()=>Promise<ArrayBuffer>}={}){
 const close=opts.close??vi.fn();
 vi.stubGlobal('createImageBitmap',async()=>({width:opts.width??1,height:1,close}));
 vi.stubGlobal('OffscreenCanvas',class {
  getContext(){return {drawImage:vi.fn()};}
  async convertToBlob(){return {size:bytes.length,arrayBuffer:opts.read??(async()=>Uint8Array.from(bytes).buffer)};}
 });
 return close;
}
it('P19-049 fallback accepts only declared supported MIME keys',()=>{
 const bytes=bmp();
 expect(rasterFallback(bytesToDataUri(bytes,'image/bmp'))?.type).toBe('bmp');
 for(const mime of ['constructor','__proto__','toString','image/unknown'])expect(rasterFallback(bytesToDataUri(bytes,mime))).toBeNull();
});
it('P19-050 native PNG output must actually be PNG of expected dimensions',async()=>{
 adapter(bmp());expect(await rasterizePng(source,'image/webp')).toBeNull();
 adapter(png,{width:2});expect(await rasterizePng(source,'image/webp')).toBeNull();
 adapter(png);expect(await rasterizePng(source,'image/webp')).toEqual(png);
});
it('P19-051 stalled native blob read terminates and closes decoder',async()=>{
 vi.useFakeTimers();const close=vi.fn();
 adapter(png,{close,read:()=>new Promise<ArrayBuffer>(()=>{})});
 const result=rasterizePng(source,'image/webp');
 await vi.advanceTimersByTimeAsync(10001);
 expect(await result).toBeNull();expect(close).toHaveBeenCalledOnce();
});
it('P19-052 native cleanup exception cannot replace successful result or controlled failure',async()=>{
 const close=vi.fn(()=>{throw new Error('decoder cleanup');});
 adapter(png,{close});expect(await rasterizePng(source,'image/webp')).toEqual(png);
 adapter(bmp(),{close});expect(await rasterizePng(source,'image/webp')).toBeNull();
 expect(close).toHaveBeenCalledTimes(2);
});
