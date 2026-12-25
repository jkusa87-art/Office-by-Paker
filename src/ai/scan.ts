import type { ImgIn } from './core';

/** Cancelling an unfinished decode also releases its temporary URL. */
export function prepareScan(file: File, maxSide: number, quality: number) {
  const image = new Image();
  const url = URL.createObjectURL(file);
  let cancel = () => {};
  const result = new Promise<ImgIn | null>((resolve,reject) => {
    let done = false;
    function release() {
      if (done) return false;
      done = true;
      image.onload = image.onerror = null;
      URL.revokeObjectURL(url);
      return true;
    }
    const error = new Error('Nie udało się odczytać zdjęcia. Wybierz inny plik.');
    cancel = () => { if (release()) resolve(null); };
    image.onerror = () => { if (release()) reject(error); };
    image.onload = () => {
      if (done) return;
      try {
        const {naturalWidth:w,naturalHeight:h} = image;
        if (!w || !h) throw error;
        const scale = Math.min(1,maxSide/Math.max(w,h));
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1,Math.round(w*scale));
        canvas.height = Math.max(1,Math.round(h*scale));
        const ctx = canvas.getContext('2d');
        if (!ctx) throw error;
        ctx.fillStyle = '#fff';
        ctx.fillRect(0,0,canvas.width,canvas.height);
        ctx.drawImage(image,0,0,canvas.width,canvas.height);
        const data = canvas.toDataURL('image/jpeg',quality);
        const match = /^data:image\/jpeg;base64,(.+)$/.exec(data);
        if (!match) throw error;
        resolve({ mime:'image/jpeg', b64:match[1] });
      } catch { reject(error); }
      finally { release(); }
    };
    try { image.src = url; }
    catch { release(); reject(error); }
  });
  return {result,cancel};
}
