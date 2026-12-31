import {dataUriToBytes,bytesToDataUri,imageSize,type PMNode} from './util';

const rasterTypes:Record<string,'png'|'jpg'|'gif'|'bmp'>={
  'image/png':'png','image/jpeg':'jpg','image/gif':'gif','image/bmp':'bmp',
};
export function rasterFallback(uri:unknown):{type:'png'|'jpg'|'gif'|'bmp';data:Uint8Array}|null {
  if(typeof uri!=='string'||uri.length>44*1024*1024)return null;
  const decoded=dataUriToBytes(uri),type=decoded&&Object.prototype.hasOwnProperty.call(rasterTypes,decoded.mime)?rasterTypes[decoded.mime]:undefined;
  if(!decoded||!type)return null;
  const b=decoded.bytes;
  const starts=(signature:number[])=>signature.every((v,i)=>b[i]===v);
  const matches=type==='png'?starts([137,80,78,71,13,10,26,10]):
    type==='jpg'?starts([255,216]):
    type==='gif'?(starts([71,73,70,56,55,97])||starts([71,73,70,56,57,97])):
    starts([66,77]);
  return matches&&imageSize(b)?{type,data:b}:null;
}

/** Bound browser-native promises that may otherwise keep an export pending
 * indefinitely. Close a decoder result arriving after the timeout. */
function boundedRaster<T>(operation:Promise<T>,late?:(result:T)=>void):Promise<T|null>{
  return new Promise(resolve=>{
    let done=false;
    const finish=(v:T|null)=>{if(done)return;done=true;clearTimeout(timer);resolve(v);};
    const timer=setTimeout(()=>finish(null),10000);
    operation.then(v=>{if(done){try{late?.(v);}catch{/* late cleanup */}}else finish(v);},()=>finish(null));
  });
}

/** Decode the requested local SVG or WebP as an isolated image, never as
 * executable document markup. Cap fallback size and never fetch remote URLs. */
export async function rasterizePng(bytes:Uint8Array,mime:string):Promise<Uint8Array|null>{
  if((mime!=='image/svg+xml'&&mime!=='image/webp')||!bytes.length||bytes.length>32*1024*1024)return null;
  let image:ImageBitmap|HTMLImageElement|null=null,url='';
  try{
    const blob=new Blob([Uint8Array.from(bytes)],{type:mime});
    if(typeof createImageBitmap==='function'){
      try{image=await boundedRaster(createImageBitmap(blob),late=>late.close());}catch{/* SVG may require an Image element */}
    }
    if(!image&&typeof Image!=='undefined'&&typeof URL.createObjectURL==='function'){
      const loaded=new Image();
      url=URL.createObjectURL(blob);
      await new Promise<void>((resolve,reject)=>{
        const timer=setTimeout(()=>reject(new Error('Nie udało się odczytać obrazu.')),10000);
        loaded.onload=()=>{clearTimeout(timer);resolve();};
        loaded.onerror=()=>{clearTimeout(timer);reject(new Error('Nie udało się odczytać obrazu.'));};
        loaded.src=url;
      });
      image=loaded;
    }
    if(!image)return null;
    const iw='naturalWidth' in image ? image.naturalWidth : image.width;
    const ih='naturalHeight' in image ? image.naturalHeight : image.height;
    if(!Number.isFinite(iw)||!Number.isFinite(ih)||iw<=0||ih<=0)return null;
    const scale=Math.min(1,2048/iw,2048/ih),w=Math.max(1,Math.round(iw*scale)),h=Math.max(1,Math.round(ih*scale));
    let png:Blob|null;
    if(typeof OffscreenCanvas!=='undefined'){
      const canvas=new OffscreenCanvas(w,h),ctx=canvas.getContext('2d');
      if(!ctx)return null;
      ctx.drawImage(image,0,0,w,h);
      png=await boundedRaster(canvas.convertToBlob({type:'image/png'}));
    }else if(typeof document!=='undefined'){
      const canvas=document.createElement('canvas');canvas.width=w;canvas.height=h;
      const ctx=canvas.getContext('2d');if(!ctx)return null;
      ctx.drawImage(image,0,0,w,h);
      png=await boundedRaster(new Promise<Blob|null>(resolve=>canvas.toBlob(resolve,'image/png')));
    }else return null;
    if(!png||png.size>32*1024*1024)return null;
    const raw=await boundedRaster(png.arrayBuffer());
    if(!raw||raw.byteLength!==png.size)return null;
    const out=new Uint8Array(raw);
    // Never label another image format or a mismatched native result as PNG.
    if(![137,80,78,71,13,10,26,10].every((v,i)=>out[i]===v))return null;
    const size=imageSize(out);
    return size?.w===w&&size.h===h?out:null;
  }catch{return null;}finally{
    if(image&&'close' in image){try{image.close();}catch{/* cleanup must not mask the export result */}}
    if(url){try{URL.revokeObjectURL(url);}catch{/* release was attempted */}}
  }
}

/** Prepare an immutable export-only copy. Keep original SVG data and add a
 * valid native raster alternative; WebP has no native DOCX representation. */
export async function prepareDocxImages(json:PMNode):Promise<PMNode>{
  const cache=new Map<string,string>();
  async function visit(n:PMNode):Promise<PMNode>{
    let out=n;
    if(n.type==='image'&&typeof n.attrs?.src==='string'){
      const src=n.attrs.src,d=dataUriToBytes(src);
      if(d&&(d.mime==='image/webp'||d.mime==='image/svg+xml'&&!rasterFallback(n.attrs?.svgFallback))){
        let converted=cache.get(src);
        if(!converted){
          const png=await rasterizePng(d.bytes,d.mime);
          if(!png)throw new Error('Nie można bezpiecznie zapisać obrazu '+(d.mime==='image/svg+xml'?'SVG':'WebP')+' w DOCX. Zapisz dokument w ODT lub zamień obraz na PNG.');
          converted=bytesToDataUri(png,'image/png');cache.set(src,converted);
        }
        out={...n,attrs:{...n.attrs,...(d.mime==='image/svg+xml'?{svgFallback:converted}:{src:converted})}};
      }
    }
    if(n.content?.length){
      const children:PMNode[]=[];
      for(const child of n.content)children.push(await visit(child));
      if(children.some((c,i)=>c!==n.content![i]))out={...out,content:children};
    }
    return out;
  }
  return visit(json);
}
