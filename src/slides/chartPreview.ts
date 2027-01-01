import { chartSvg } from '../sheets/chart';
import { dataUriToBytes, extFromMime } from '../io/util';
import { rasterFallback } from '../io/raster-image';
import { newId, type Deck, type El } from './model';

/** Renderuje SVG wykresu do PNG (data URI) na potrzeby eksportu PPTX/ODP. */
export function rasterizeChart(el: El): Promise<string | null> {
  return new Promise((resolve) => {
    // A renderer or browser may never deliver load/error for a damaged image.
    // Bound the wait; ODP export will report the missing preview explicitly.
    let settled=false;
    const timer=setTimeout(()=>res(null),15000);
    function res(value:string|null){
      if(settled)return;
      settled=true;clearTimeout(timer);resolve(value);
    }
    try {
      if (!el.ch || !Number.isFinite(el.w) || !Number.isFinite(el.h) || el.w <= 0 || el.h <= 0) return res(null);
      const svg = chartSvg({ type: el.ch.type, title: el.ch.title, hole: el.ch.hole, paint: el.chLook }, { cats: el.ch.cats, series: el.ch.series }, el.w, el.h);
      const im = new Image();
      im.onload = () => {
        if(settled)return;
        try {
          const scale = Math.min(2, 4096 / el.w, 4096 / el.h);
          const c = document.createElement('canvas');
          c.width = Math.max(1, Math.round(el.w * scale)); c.height = Math.max(1, Math.round(el.h * scale));
          const g = c.getContext('2d'); if (!g) return res(null);
          g.drawImage(im, 0, 0, c.width, c.height);
          const png = c.toDataURL('image/png');
          res(png.startsWith('data:image/png;base64,') ? png : null);
        } catch { res(null); }
      };
      im.onerror = () => res(null);
      im.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    } catch { res(null); }
  });
}

/** Ensure picture previews for ODP including charts on the slide master.
 * Existing previews stay intact. The optional renderer keeps this reusable
 * in tests without attempting to run a browser canvas. */
export async function ensureChartPreviews(deck:Deck, render = rasterizeChart):Promise<void> {
  const sources=[...deck.slides,...(deck.master?[deck.master]:[])];
  const validPreview=(uri:unknown)=>{
    if(typeof uri!=='string')return false;
    const parsed=dataUriToBytes(uri);
    if(!parsed?.bytes.length||!extFromMime(parsed.mime))return false;
    if(['image/png','image/jpeg','image/gif','image/bmp'].includes(parsed.mime))return !!rasterFallback(uri);
    return true;
  };
  const pending:El[]=[];
  for(const slide of sources)for(const el of slide.els){
    if(el.type==='chart'&&el.ch&&!(el.img&&validPreview(deck.media[el.img])))pending.push(el);
  }
  // Two bounded independent canvas jobs reduce import/export latency without
  // allocating one canvas per chart. Assign results in source order.
  for(let i=0;i<pending.length;i+=2){
    const batch=pending.slice(i,i+2);
    const fingerprint=(el:El)=>JSON.stringify([el.ch,el.w,el.h,el.img]);
    const fingerprints=batch.map(fingerprint);
    const previews=await Promise.all(batch.map(async el=>{try{return await render(el);}catch{return null;}}));
    for(let j=0;j<batch.length;j++){
      const png=previews[j],el=batch[j];if(!png||rasterFallback(png)?.type!=='png')continue;
      // An asynchronous renderer may complete after editing or removing its source.
      if(el.type!=='chart'||!el.ch||fingerprint(el)!==fingerprints[j])continue;
      if(!deck.slides.some(slide=>slide.els.includes(el))&&!deck.master?.els.includes(el))continue;
      let id='m'+newId();
      while(deck.media[id])id='m'+newId();
      deck.media[id]=png;
      batch[j].img=id;
    }
  }
}
