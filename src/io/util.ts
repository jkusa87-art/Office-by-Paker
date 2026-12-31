// Wspólne narzędzia dla importerów i eksporterów (bez zależności od przeglądarki).
import { eqPlain } from '../writer/equation';

/** Strip characters disallowed by XML 1.0, preserving tabs and paragraph breaks. */
export function escapeXml(s: string): string {
  return esc(s.replace(/[\uD800-\uDFFF]/gu, '\uFFFD').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, ''));
}

export function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

export interface RunProps {
  b?: boolean; i?: boolean; u?: boolean; s?: boolean; sup?: boolean; sub?: boolean;
  color?: string; bg?: string; size?: string; font?: string;
}

/** Read one CSS/ODF family without splitting a quoted comma or deleting
 * apostrophes from a real font name. A fallback list is intentionally reduced
 * to its first family because the document editor uses a single font. */
export function firstFontFamily(list: string): string {
  const value=list.trim(), quote=value[0];
  if(quote==='"' || quote==="'"){
    let out='';
    for(let i=1;i<value.length;i++){
      const c=value[i];
      if(c===quote && /^\s*(?:,|$)/.test(value.slice(i+1))) return out;
      if(c==='\\' && i+1<value.length){
        // A CSS string also permits hexadecimal escapes with one optional
        // terminating whitespace character, and escaped line continuations.
        const tail=value.slice(i+1);
        const hex=/^[0-9a-f]{1,6}(?:\r\n|[ \t\r\n\f])?/i.exec(tail);
        if(hex){
          const cp=parseInt(hex[0].trim(),16);
          out+=String.fromCodePoint(cp===0||cp>0x10ffff||cp>=0xd800&&cp<=0xdfff?0xfffd:cp);
          i+=hex[0].length;continue;
        }
        const continuation=/^(?:\r\n|[\r\n\f])/.exec(tail);
        if(continuation){i+=continuation[0].length;continue;}
        out+=value[++i];continue;
      }
      out+=c;
    }
  }
  return value.split(',')[0].trim();
}

/** Quote a single literal font name safely as a CSS string. */
export function quoteFontFamily(font: string): string {
  return '"' + font.replace(/["\\]/g,'\\$&').replace(/[\r\n\f]/g,' ') + '"';
}

export function runHtml(text: string,p:RunProps):string {
  return styledRunHtml(esc(text),p);
}

/** Apply run formatting to already-escaped internal markup such as a field
 * atom, retaining its data attributes rather than replacing it with text. */
export function styledRunHtml(markup:string,p:RunProps):string {
  let h=markup;
  if (p.b) h = `<strong>${h}</strong>`;
  if (p.i) h = `<em>${h}</em>`;
  if (p.u) h = `<u>${h}</u>`;
  if (p.s) h = `<s>${h}</s>`;
  if (p.sup) h = `<sup>${h}</sup>`;
  if (p.sub) h = `<sub>${h}</sub>`;
  const css: string[] = [];
  if (p.color) css.push(`color:${p.color}`);
  if (p.size) css.push(`font-size:${p.size}`);
  if (p.font) css.push(`font-family:${quoteFontFamily(p.font)}`);
  if (css.length) h = `<span style="${esc(css.join(';'))}">${h}</span>`;
  if (p.bg) h = `<mark data-color="${esc(p.bg)}" style="background-color:${esc(p.bg)}">${h}</mark>`;
  return h;
}

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp',
};
export function mimeFromName(name: string): string | null {
  const ext = name.split('.').pop()?.toLowerCase() ?? '';
  return Object.prototype.hasOwnProperty.call(MIME_BY_EXT, ext) ? MIME_BY_EXT[ext] : null;
}
export function extFromMime(mime: string): string | null {
  switch (mime) {
    case 'image/png': return 'png';
    case 'image/jpeg': return 'jpg';
    case 'image/gif': return 'gif';
    case 'image/bmp': return 'bmp';
    case 'image/svg+xml': return 'svg';
    case 'image/webp': return 'webp';
    default: return null;
  }
}

export function bytesToDataUri(bytes: Uint8Array, mime: string): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return `data:${mime};base64,${btoa(bin)}`;
}

export function dataUriToBytes(uri: string): { bytes: Uint8Array; mime: string } | null {
  const m = /^data:([^;,]+)(?:;charset=utf-8)?(;base64)?,([\s\S]*)$/i.exec(uri);
  if (!m) return null;
  try {
    if (m[2]) {
      // Data URL payloads may percent-escape base64 characters (e.g. +, /, =).
      // Decode exactly once; malformed percent escapes still fail closed.
      const bin = atob(m[3].includes('%') ? decodeURIComponent(m[3]) : m[3]);
      const b = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) b[i] = bin.charCodeAt(i);
      return { bytes: b, mime: m[1].toLowerCase() };
    }
    // A percent-escaped octet is a byte, not necessarily valid UTF-8.
    const out: number[] = [];
    const encoder = new TextEncoder();
    for (const token of m[3].matchAll(/%[0-9a-f]{2}|[^%]+|%/gi)) {
      if (token[0] === '%') return null;
      if (token[0].startsWith('%')) out.push(parseInt(token[0].slice(1),16));
      else for (const byte of encoder.encode(token[0])) out.push(byte);
    }
    return { bytes: Uint8Array.from(out), mime: m[1].toLowerCase() };
  } catch { return null; }
}

/** Rozmiar obrazu w pikselach odczytany z nagłówka (PNG, GIF, JPEG, BMP). */
export function imageSize(b: Uint8Array): { w: number; h: number } | null {
  const positive = (w: number, h: number) => w > 0 && h > 0 ? {w,h} : null;
  const signature = (bytes: number[]) => bytes.every((v,i) => b[i] === v);
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (signature([137,80,78,71,13,10,26,10])) {
    if (b.length < 33 || dv.getUint32(8) !== 13 || ![73,72,68,82].every((v,i)=>b[12+i]===v)) return null;
    const w=dv.getUint32(16), h=dv.getUint32(20);
    return w <= 0x7fffffff && h <= 0x7fffffff ? positive(w,h) : null;
  }
  if (signature([71,73,70,56,55,97]) || signature([71,73,70,56,57,97])) {
    return b.length >= 13 ? positive(dv.getUint16(6,true),dv.getUint16(8,true)) : null;
  }
  if (signature([66,77])) {
    if (b.length < 18) return null;
    const header = dv.getUint32(14,true);
    if (header === 12) return b.length >= 26 ? positive(dv.getUint16(18,true),dv.getUint16(20,true)) : null;
    if (header < 40 || header > b.length - 14) return null;
    return positive(dv.getInt32(18,true),Math.abs(dv.getInt32(22,true)));
  }
  if (signature([82,73,70,70]) && b.length >= 20 && [87,69,66,80].every((v,i)=>b[i+8]===v)) {
    const end = dv.getUint32(4,true) + 8, size = dv.getUint32(16,true);
    if (end > b.length || end < 20 || size + 20 + (size % 2) > end) return null;
    const chunk = String.fromCharCode(...b.subarray(12,16));
    const u24 = (p: number) => b[p] + b[p+1]*256 + b[p+2]*65536;
    if (chunk === 'VP8X' && size === 10) return positive(1+u24(24),1+u24(27));
    if (chunk === 'VP8L' && size >= 5 && b[20] === 0x2f) {
      const bits = dv.getUint32(21,true);
      if (bits >>> 29) return null;
      return positive(1+(bits & 0x3fff),1+((bits >>> 14)&0x3fff));
    }
    if (chunk === 'VP8 ' && size >= 10 && !(b[20]&1) && b[23]===0x9d && b[24]===1 && b[25]===0x2a)
      return positive(dv.getUint16(26,true)&0x3fff,dv.getUint16(28,true)&0x3fff);
    return null;
  }
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
    let i = 2;
    while (i < b.length) {
      if (b[i++] !== 0xff) return null;
      while (i < b.length && b[i] === 0xff) i++;
      const marker = b[i++];
      if (marker === undefined || marker === 0 || marker === 0xd9 || marker === 0xda) return null;
      if (marker === 0x01 || marker === 0xd8 || (marker >= 0xd0 && marker <= 0xd7)) continue;
      if (i + 1 >= b.length) return null;
      const len = (b[i] << 8) | b[i + 1];
      if (len < 2 || i + len > b.length) return null;
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        if (len < 8) return null;
        // SOF contains Nf three-byte component descriptors. A truncated or
        // zero-component frame is not a valid source of image dimensions.
        const components = b[i + 7];
        if (!components || len !== 8 + 3 * components) return null;
        const h = (b[i + 3] << 8) | b[i + 4], w = (b[i + 5] << 8) | b[i + 6];
        return w > 0 && h > 0 ? {w,h} : null;
      }
      i += len;
    }
  }
  // Vector graphics may have only a viewBox or dimensions in CSS units.
  // Read the root metadata without loading external resources or rendering.
  if(b.length<=2*1024*1024&&typeof DOMParser!=='undefined'){
    const prefix=new TextDecoder().decode(b.subarray(0,256)).trimStart();
    if(prefix.startsWith('<')){
      try{
        const xml=new TextDecoder('utf-8',{fatal:true}).decode(b);
        if(/<!DOCTYPE|<!ENTITY/i.test(xml))return null;
        const doc=new DOMParser().parseFromString(xml,'application/xml'),root=doc.documentElement;
        if(root.localName!=='svg'||root.namespaceURI!=='http://www.w3.org/2000/svg'||doc.getElementsByTagNameNS('*','parsererror').length)return null;
        const dim=(v:string|null)=>{
          const m=/^([+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)(px|pt|pc|mm|cm|in)?$/i.exec(v?.trim()??'');
          if(!m)return 0;
          const scales:Record<string,number>={px:1,pt:96/72,pc:16,mm:96/25.4,cm:96/2.54,in:96};
          const n=Number(m[1])*scales[(m[2]??'px').toLowerCase()];
          return Number.isFinite(n)&&n>0?n:0;
        };
        // SVG viewBox uses four decimal numbers separated by XML whitespace or a single comma.
        // Do not let Number() accept hexadecimal, repeated commas or other invalid tokens.
        const number='[+-]?(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?';
        const separator='(?:[ \\t\\r\\n]+,?[ \\t\\r\\n]*|,[ \\t\\r\\n]*)';
        const viewBox=new RegExp('^'+number+'(?:'+separator+number+'){3}
        const ratio=box.length===4&&box.every(Number.isFinite)&&box[2]>0&&box[3]>0?box[2]/box[3]:0;
        let w=dim(root.getAttribute('width')),h=dim(root.getAttribute('height'));
        if(ratio){if(!w&&!h){w=box[2];h=box[3];}else if(!w)w=h*ratio;else if(!h)h=w/ratio;}
        if(w&&h&&w<=0x7fffffff&&h<=0x7fffffff)return positive(Math.max(1,Math.round(w)),Math.max(1,Math.round(h)));
      }catch{/* malformed or unsupported SVG */}
    }
  }
  return null;
}

/** The sixteen basic HTML/CSS color keywords also occur in pasted Office tables. */
const BASIC_CSS_COLORS: Record<string,string> = {
  black:'000000',silver:'C0C0C0',gray:'808080',white:'FFFFFF',
  maroon:'800000',red:'FF0000',purple:'800080',fuchsia:'FF00FF',
  green:'008000',lime:'00FF00',olive:'808000',yellow:'FFFF00',
  navy:'000080',blue:'0000FF',teal:'008080',aqua:'00FFFF',
};
/** Normalizuje podstawowe nazwy kolorów oraz #abc, #aabbcc, rgb(...) do 'RRGGBB'; null gdy nieznany. */
export function colorToHex(c: string | undefined | null): string | null {
  if (!c) return null;
  c = c.trim();
  const named = c.toLowerCase();
  if (Object.prototype.hasOwnProperty.call(BASIC_CSS_COLORS,named)) return BASIC_CSS_COLORS[named];
  let m = /^#([0-9a-f]{6})$/i.exec(c);
  if (m) return m[1].toUpperCase();
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(c);
  if (m) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
  // Absolute CSS HSL colors, without evaluating relative colors or CSS expressions.
  const hsl=/^hsla?\(([^()]*)\)$/i.exec(c);
  if(hsl){
    const body=hsl[1].trim(),legacy=body.includes(','),split=body.split('/');
    const parts=legacy?body.split(',').map(s=>s.trim()):split[0].trim().split(/\s+/);
    const alpha=legacy?parts[3]:split[1]?.trim();
    if(legacy?(parts.length!==3&&parts.length!==4)||split.length!==1:parts.length!==3||split.length>2)return null;
    const hue=/^([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)(deg|rad|grad|turn)?$/i.exec(parts[0]);
    const percentage=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?%?$/i;
    if(!hue||parts.slice(1,3).some(s=>!percentage.test(s)||legacy&&!s.endsWith('%')))return null;
    if(alpha!==undefined&&(!percentage.test(alpha)||!Number.isFinite(parseFloat(alpha))))return null;
    let angle=Number(hue[1]);const unit=hue[2]?.toLowerCase();
    if(!Number.isFinite(angle))return null;
    const turn=unit==='turn'?1:unit==='rad'?2*Math.PI:unit==='grad'?400:360;
    angle=((angle%turn)+turn)%turn/turn*6;
    const sat=parseFloat(parts[1]),light=parseFloat(parts[2]);
    if(!Number.isFinite(sat)||!Number.isFinite(light))return null;
    const S=Math.max(0,Math.min(100,sat))/100,L=Math.max(0,Math.min(100,light))/100;
    const chroma=(1-Math.abs(2*L-1))*S,x=chroma*(1-Math.abs(angle%2-1)),offset=L-chroma/2;
    const channels=angle<1?[chroma,x,0]:angle<2?[x,chroma,0]:angle<3?[0,chroma,x]:angle<4?[0,x,chroma]:angle<5?[x,0,chroma]:[chroma,0,x];
    return channels.map(v=>Math.round(Math.max(0,Math.min(1,v+offset))*255).toString(16).padStart(2,'0')).join('').toUpperCase();
  }
  m = /^rgba?\(([^()]*)\)$/i.exec(c);
  if (m) {
    const body = m[1].trim();
    const parts = body.includes(',') ? body.split(',').map(s=>s.trim()) : body.split('/')[0].trim().split(/\s+/);
    const alpha = body.includes(',') ? parts[3] : body.split('/')[1]?.trim();
    if (body.includes(',') ? parts.length < 3 || parts.length > 4 : parts.length !== 3 || body.split('/').length > 2) return null;
    const numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%?$/;
    if (alpha !== undefined && (!numeric.test(alpha) || !Number.isFinite(parseFloat(alpha)))) return null;
    const channels = parts.slice(0,3);
    if (channels.some(s=>!numeric.test(s) || !Number.isFinite(parseFloat(s)))) return null;
    return channels.map(s=>Math.round(Math.max(0,Math.min(255,(s.endsWith('%')?parseFloat(s)/100*255:parseFloat(s))))).toString(16).padStart(2,'0')).join('').toUpperCase();
  }
  return null;
}

/** Rozmiar czcionki CSS ('14px', '12pt') -> punkty. */
export function sizeToPt(s: string | undefined | null): number | null {
  if (!s) return null;
  const m = /^(\d+(?:\.\d*)?|\.\d+)\s*(px|pt|cm|mm|in|pc|q)?$/i.exec(s.trim());
  if (!m) return null;
  const v = Number(m[1]);
  if (!Number.isFinite(v) || v <= 0) return null;
  const unit=m[2]?.toLowerCase()??'pt';
  if(unit==='px'){
    const points=v <= Number.MAX_VALUE / 75 ? Math.round(v * 75) / 100 : v * 0.75;
    return points>0?points:null;
  }
  const factor:Record<string,number>={pt:1,cm:72/2.54,mm:72/25.4,in:72,pc:12,q:72/101.6};
  const points=v*factor[unit];
  return Number.isFinite(points)&&points>0?points:null;
}

// Minimalne typy dla JSON-a ProseMirror
export interface PMMark { type: string; attrs?: Record<string, any> }
export interface PMNode {
  type: string; attrs?: Record<string, any>; content?: PMNode[]; marks?: PMMark[]; text?: string;
}

/** Zamienia żywy spis treści na zwykłe akapity (formaty plików nie znają naszego węzła). */
export function expandToc(json: PMNode): PMNode {
  const heads: { level: number; text: string }[] = [];
  // Derived contents and figure indexes show the current text, not tracked
  // deletions copied as ordinary unmarked text into a new static paragraph.
  const text = (n: PMNode): string => n.marks?.some(m=>m.type==='deletion') ? '' : (n.type === 'text' ? n.text ?? '' : n.type === 'hardBreak' ? ' ' : n.type === 'seqField' ? String(n.attrs?.n ?? 1) : n.type === 'xref' ? String(n.attrs?.text ?? '') : n.type === 'mergeField' ? `«${n.attrs?.name ?? ''}»` : n.type === 'equation' ? eqPlain(String(n.attrs?.src ?? '')) : (n.content ?? []).map(text).join(''));
  const walk = (n: PMNode) => { if (n.type === 'heading' && text(n).trim()) heads.push({ level: Number.isInteger(Number(n.attrs?.level)) ? Math.max(1, Math.min(6, Number(n.attrs?.level))) : 1, text: text(n).trim() }); (n.content ?? []).forEach(walk); };
  walk(json);
  const caps: string[] = [];
  const walkC = (n: PMNode) => { if (n.type === 'paragraph' && /^(Rysunek|Tabela|Ilustracja)\s+\d+\b/.test(text(n).trim())) caps.push(text(n).trim()); (n.content ?? []).forEach(walkC); };
  walkC(json);
  const make = (): PMNode[] => [
    { type: 'paragraph', content: [{ type: 'text', text: 'Spis treści', marks: [{ type: 'bold' }] }] },
    ...heads.map((h) => ({ type: 'paragraph', content: [{ type: 'text', text: '\u00a0\u00a0\u00a0'.repeat(h.level - 1) + h.text }] } as PMNode)),
  ];
  const fix = (n: PMNode): PMNode[] => {
    if (n.type === 'toc') return make();
    if (n.type === 'lof') return [
      { type: 'paragraph', content: [{ type: 'text', text: 'Spis ilustracji', marks: [{ type: 'bold' }] }] },
      ...caps.map((t) => ({ type: 'paragraph', content: [{ type: 'text', text: t }] } as PMNode)),
    ];
    if (n.type === 'taskList') return tasks(n, 0);
    if (!n.content) return [n];
    return [{ ...n, content: n.content.flatMap(fix) }];
  };
  // lista zadań (pola wyboru) → akapity z ☐ / ☑ (Word i LibreOffice nie mają takiej listy)
  const tasks = (n: PMNode, lvl: number): PMNode[] => (n.content ?? []).flatMap((it) => (it.content ?? []).flatMap((c, i): PMNode[] => {
    if (c.type === 'taskList') return tasks(c, lvl + 1);
    if (c.type !== 'paragraph') return fix(c);
    const box: PMNode = { type: 'text', text: i === 0 ? (it.attrs?.checked ? '☑ ' : '☐ ') : '' };
    return [{ ...c, attrs: { ...c.attrs, indentLeft: lvl ? Math.round(lvl * 63) / 100 : c.attrs?.indentLeft ?? null }, content: [box, ...(c.content ?? [])].filter((x) => x.type !== 'text' || x.text) }];
  }));
  return fix(json)[0];
}

/** Akapity zaczynające się od ☐ / ☑ (np. z pliku DOCX/ODT) zamienia z powrotem na listę zadań. */
export function tasksFromHtml(html: string): string {
  if (!/[☐☑]/.test(html) || typeof DOMParser === 'undefined') return html;
  const d = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  // A checkbox with no text is a valid task; DOCX/ODT conversion can
  // collapse the trailing whitespace of a blank checkbox paragraph.
  const marker = /^[☐☑](?:\s|$)/;
  const isTask = (el: Element | null): el is HTMLElement => !!el && el.tagName === 'P' && marker.test(el.textContent ?? '');
  const list = () => { const ul=d.createElement('ul'); ul.setAttribute('data-type','taskList'); return ul; };
  const indent = (p:HTMLElement):number => {
    const raw=p.getAttribute('data-il');
    if(raw===null || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(raw.trim()))return 0;
    const value=Number(raw);
    return Number.isFinite(value)?value:0;
  };
  for (const p of Array.from(d.body.querySelectorAll('p'))) {
    if (p.closest('li') || !isTask(p) || isTask(p.previousElementSibling)) continue;
    const ul = list();
    p.before(ul);
    const stack:HTMLUListElement[]=[ul];
    // Our exporter encodes nested tasks as absolute 0.63 cm increments.
    // Infer a hierarchy only for that sequence of indents after an
    // unindented root; keep arbitrary foreign/imported indent attributes.
    const recoverNesting = Math.abs(indent(p))<0.03;
    let cur: Element | null = p;
    while (isTask(cur)) {
      const next: Element | null = cur.nextElementSibling;
      const raw=indent(cur), proposed=Math.round(raw/0.63);
      const depth=recoverNesting && proposed>=0 && proposed<=stack.length &&
        Math.abs(raw-proposed*0.63)<0.04 ? proposed : 0;
      if(depth===stack.length) {
        const parent=stack[depth-1].lastElementChild;
        if(parent) { const nested=list(); parent.appendChild(nested); stack.push(nested); }
      } else stack.length=depth+1;
      // Remove only the transport indentation that is now represented by
      // the nested list itself, avoiding an extra visual indent.
      if(depth>0 && stack[depth])cur.removeAttribute('data-il');
      const li = d.createElement('li'); li.setAttribute('data-type', 'taskItem'); li.setAttribute('data-checked', String((cur.textContent ?? '').startsWith('☑')));
      // The marker and following space may be split across formatted runs.
      let remaining = marker.exec(cur.textContent ?? '')?.[0].length ?? 0;
      const walker = d.createTreeWalker(cur, NodeFilter.SHOW_TEXT);
      while (remaining > 0) {
        const t = walker.nextNode() as Text | null;
        if (!t) break;
        const consumed = Math.min(remaining,t.data.length);
        t.deleteData(0,consumed); remaining -= consumed;
      }
      li.appendChild(cur); (stack[depth]??ul).appendChild(li); cur = next;
    }
  }
  return d.body.innerHTML;
}

/** Pierwszy i ostatni element każdej zakładki (mogą leżeć w różnych akapitach). */
export function bookmarkEdges(json: PMNode): { start: Map<PMNode, string[]>; end: Map<PMNode, string[]> } {
  const first = new Map<string, PMNode>(), last = new Map<string, PMNode>();
  const walk = (n: PMNode) => {
    for (const m of n.marks ?? []) if (m.type === 'bookmark' && m.attrs?.name) { if (!first.has(m.attrs.name)) first.set(m.attrs.name, n); last.set(m.attrs.name, n); }
    (n.content ?? []).forEach(walk);
  };
  walk(json);
  const by = (src: Map<string, PMNode>) => { const out = new Map<PMNode, string[]>(); for (const [name, n] of src) out.set(n, [...(out.get(n) ?? []), name]); return out; };
  return { start: by(first), end: by(last) };
}

export interface CommentRange { id: number; mark: PMMark }
/** Native DOCX/ODT comment markers describe one range per ID. Split a
 * genuinely disjoint range, but keep continuous and crossing ranges intact. */
export function commentEdges(json: PMNode): { start: Map<PMNode,CommentRange[]>; end: Map<PMNode,CommentRange[]>; ranges: CommentRange[] } {
  const start = new Map<PMNode,CommentRange[]>(), end = new Map<PMNode,CommentRange[]>(), ranges:CommentRange[]=[];
  const active = new Map<string,{range:CommentRange;last:PMNode}>();
  const push=(map:Map<PMNode,CommentRange[]>,node:PMNode,range:CommentRange)=>{
    const found=map.get(node);if(found)found.push(range);else map.set(node,[range]);
  };
  const close=(key:string,state:{range:CommentRange;last:PMNode})=>{push(end,state.last,state.range);active.delete(key);};
  const supported = new Set(['text','hardBreak','image','footnote','equation','seqField','xref','mergeField']);
  const walk=(n:PMNode)=>{
    if(supported.has(n.type)){
      const current=new Map<string,PMMark>();
      for(const mark of n.marks??[])if(mark.type==='comment'){
        const a=mark.attrs??{};
        current.set(JSON.stringify([a.id,a.text,a.author,a.date]),mark);
      }
      for(const [key,state] of active)if(!current.has(key))close(key,state);
      for(const [key,mark] of current){
        const state=active.get(key);
        if(state)state.last=n;
        else{const range={id:ranges.length,mark};ranges.push(range);push(start,n,range);active.set(key,{range,last:n});}
      }
    }else{
      if(n.type==='pageBreak')for(const [key,state] of active)close(key,state);
      for(const child of n.content??[])walk(child);
    }
  };
  walk(json);for(const [key,state] of active)close(key,state);
  return {start,end,ranges};
}

/** Resolve the logical grid across all rows. A merged or imported first
 * row can have no width metadata while a subsequent row has exact widths. */
export function tableWidths(first: PMNode[], available: number, rows?: PMNode[]): number[] {
  const area = Number.isFinite(available) && available > 0 ? available : 1;
  const widths: number[] = [];
  const occupied: number[]=[];
  const spanOf=(raw:unknown)=>{const n=Number(raw??1);return Number.isSafeInteger(n)&&n>0?n:1;};
  for(const [index,row] of (rows??[{type:'tableRow',content:first}]).entries()){
    let col=0;
    for(const cell of row.content??[]){
      while((occupied[col]??0)>index)col++;
      const span=spanOf(cell.attrs?.colspan),rs=spanOf(cell.attrs?.rowspan);
      if(span>4096-col)throw new Error('Zbyt szeroka tabela: ponad 4096 kolumn.');
      for(let i=0;i<span;i++){
        const w=Number(cell.attrs?.colwidth?.[i]);
        if(widths[col+i]===undefined)widths[col+i]=0;
        if(!widths[col+i]&&Number.isFinite(w)&&w>0)widths[col+i]=w;
        occupied[col+i]=index+rs;
      }
      col+=span;
    }
  }
  if (!widths.length) return [area];
  const sum = widths.reduce((a,b) => a+b, 0);
  const missing = widths.filter(w => !w).length;
  const fallback = Math.max(25, (area - sum) / (missing || 1));
  const filled = widths.map(w => w || fallback);
  const max = Math.max(...filled);
  const relative = filled.map(w => w / max);
  const total = relative.reduce((a,b) => a+b,0);
  if (max <= area / total) return filled;
  return relative.map(w => w * (area / total));
}

export function widthAttr(grid: number[], start: number, span: number): string {
  if (!Number.isSafeInteger(start) || start < 0 || !Number.isSafeInteger(span) || span <= 0) return '';
  const widths = grid.slice(start, start + span).map(Math.round);
  return widths.length === span && widths.every(w => Number.isSafeInteger(w) && w > 0) ? ' colwidth="' + widths.join(',') + '"' : '';
}


);
        const rawBox=(root.getAttribute('viewBox')??'').replace(/^[ \t\r\n]+|[ \t\r\n]+$/g,'');
        const box=viewBox.test(rawBox)?rawBox.split(/[ \t\r\n,]+/).map(Number):[];
        const ratio=box.length===4&&box.every(Number.isFinite)&&box[2]>0&&box[3]>0?box[2]/box[3]:0;
        let w=dim(root.getAttribute('width')),h=dim(root.getAttribute('height'));
        if(ratio){if(!w&&!h){w=box[2];h=box[3];}else if(!w)w=h*ratio;else if(!h)h=w/ratio;}
        if(w&&h&&w<=0x7fffffff&&h<=0x7fffffff)return positive(Math.max(1,Math.round(w)),Math.max(1,Math.round(h)));
      }catch{/* malformed or unsupported SVG */}
    }
  }
  return null;
}

/** The sixteen basic HTML/CSS color keywords also occur in pasted Office tables. */
const BASIC_CSS_COLORS: Record<string,string> = {
  black:'000000',silver:'C0C0C0',gray:'808080',white:'FFFFFF',
  maroon:'800000',red:'FF0000',purple:'800080',fuchsia:'FF00FF',
  green:'008000',lime:'00FF00',olive:'808000',yellow:'FFFF00',
  navy:'000080',blue:'0000FF',teal:'008080',aqua:'00FFFF',
};
/** Normalizuje podstawowe nazwy kolorów oraz #abc, #aabbcc, rgb(...) do 'RRGGBB'; null gdy nieznany. */
export function colorToHex(c: string | undefined | null): string | null {
  if (!c) return null;
  c = c.trim();
  const named = c.toLowerCase();
  if (Object.prototype.hasOwnProperty.call(BASIC_CSS_COLORS,named)) return BASIC_CSS_COLORS[named];
  let m = /^#([0-9a-f]{6})$/i.exec(c);
  if (m) return m[1].toUpperCase();
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(c);
  if (m) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
  // Absolute CSS HSL colors, without evaluating relative colors or CSS expressions.
  const hsl=/^hsla?\(([^()]*)\)$/i.exec(c);
  if(hsl){
    const body=hsl[1].trim(),legacy=body.includes(','),split=body.split('/');
    const parts=legacy?body.split(',').map(s=>s.trim()):split[0].trim().split(/\s+/);
    const alpha=legacy?parts[3]:split[1]?.trim();
    if(legacy?(parts.length!==3&&parts.length!==4)||split.length!==1:parts.length!==3||split.length>2)return null;
    const hue=/^([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)(deg|rad|grad|turn)?$/i.exec(parts[0]);
    const percentage=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?%?$/i;
    if(!hue||parts.slice(1,3).some(s=>!percentage.test(s)||legacy&&!s.endsWith('%')))return null;
    if(alpha!==undefined&&(!percentage.test(alpha)||!Number.isFinite(parseFloat(alpha))))return null;
    let angle=Number(hue[1]);const unit=hue[2]?.toLowerCase();
    if(!Number.isFinite(angle))return null;
    const turn=unit==='turn'?1:unit==='rad'?2*Math.PI:unit==='grad'?400:360;
    angle=((angle%turn)+turn)%turn/turn*6;
    const sat=parseFloat(parts[1]),light=parseFloat(parts[2]);
    if(!Number.isFinite(sat)||!Number.isFinite(light))return null;
    const S=Math.max(0,Math.min(100,sat))/100,L=Math.max(0,Math.min(100,light))/100;
    const chroma=(1-Math.abs(2*L-1))*S,x=chroma*(1-Math.abs(angle%2-1)),offset=L-chroma/2;
    const channels=angle<1?[chroma,x,0]:angle<2?[x,chroma,0]:angle<3?[0,chroma,x]:angle<4?[0,x,chroma]:angle<5?[x,0,chroma]:[chroma,0,x];
    return channels.map(v=>Math.round(Math.max(0,Math.min(1,v+offset))*255).toString(16).padStart(2,'0')).join('').toUpperCase();
  }
  m = /^rgba?\(([^()]*)\)$/i.exec(c);
  if (m) {
    const body = m[1].trim();
    const parts = body.includes(',') ? body.split(',').map(s=>s.trim()) : body.split('/')[0].trim().split(/\s+/);
    const alpha = body.includes(',') ? parts[3] : body.split('/')[1]?.trim();
    if (body.includes(',') ? parts.length < 3 || parts.length > 4 : parts.length !== 3 || body.split('/').length > 2) return null;
    const numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%?$/;
    if (alpha !== undefined && (!numeric.test(alpha) || !Number.isFinite(parseFloat(alpha)))) return null;
    const channels = parts.slice(0,3);
    if (channels.some(s=>!numeric.test(s) || !Number.isFinite(parseFloat(s)))) return null;
    return channels.map(s=>Math.round(Math.max(0,Math.min(255,(s.endsWith('%')?parseFloat(s)/100*255:parseFloat(s))))).toString(16).padStart(2,'0')).join('').toUpperCase();
  }
  return null;
}

/** Rozmiar czcionki CSS ('14px', '12pt') -> punkty. */
export function sizeToPt(s: string | undefined | null): number | null {
  if (!s) return null;
  const m = /^(\d+(?:\.\d*)?|\.\d+)\s*(px|pt|cm|mm|in|pc|q)?$/i.exec(s.trim());
  if (!m) return null;
  const v = Number(m[1]);
  if (!Number.isFinite(v) || v <= 0) return null;
  const unit=m[2]?.toLowerCase()??'pt';
  if(unit==='px'){
    const points=v <= Number.MAX_VALUE / 75 ? Math.round(v * 75) / 100 : v * 0.75;
    return points>0?points:null;
  }
  const factor:Record<string,number>={pt:1,cm:72/2.54,mm:72/25.4,in:72,pc:12,q:72/101.6};
  const points=v*factor[unit];
  return Number.isFinite(points)&&points>0?points:null;
}

// Minimalne typy dla JSON-a ProseMirror
export interface PMMark { type: string; attrs?: Record<string, any> }
export interface PMNode {
  type: string; attrs?: Record<string, any>; content?: PMNode[]; marks?: PMMark[]; text?: string;
}

/** Zamienia żywy spis treści na zwykłe akapity (formaty plików nie znają naszego węzła). */
export function expandToc(json: PMNode): PMNode {
  const heads: { level: number; text: string }[] = [];
  // Derived contents and figure indexes show the current text, not tracked
  // deletions copied as ordinary unmarked text into a new static paragraph.
  const text = (n: PMNode): string => n.marks?.some(m=>m.type==='deletion') ? '' : (n.type === 'text' ? n.text ?? '' : n.type === 'hardBreak' ? ' ' : n.type === 'seqField' ? String(n.attrs?.n ?? 1) : n.type === 'xref' ? String(n.attrs?.text ?? '') : n.type === 'mergeField' ? `«${n.attrs?.name ?? ''}»` : n.type === 'equation' ? eqPlain(String(n.attrs?.src ?? '')) : (n.content ?? []).map(text).join(''));
  const walk = (n: PMNode) => { if (n.type === 'heading' && text(n).trim()) heads.push({ level: Number.isInteger(Number(n.attrs?.level)) ? Math.max(1, Math.min(6, Number(n.attrs?.level))) : 1, text: text(n).trim() }); (n.content ?? []).forEach(walk); };
  walk(json);
  const caps: string[] = [];
  const walkC = (n: PMNode) => { if (n.type === 'paragraph' && /^(Rysunek|Tabela|Ilustracja)\s+\d+\b/.test(text(n).trim())) caps.push(text(n).trim()); (n.content ?? []).forEach(walkC); };
  walkC(json);
  const make = (): PMNode[] => [
    { type: 'paragraph', content: [{ type: 'text', text: 'Spis treści', marks: [{ type: 'bold' }] }] },
    ...heads.map((h) => ({ type: 'paragraph', content: [{ type: 'text', text: '\u00a0\u00a0\u00a0'.repeat(h.level - 1) + h.text }] } as PMNode)),
  ];
  const fix = (n: PMNode): PMNode[] => {
    if (n.type === 'toc') return make();
    if (n.type === 'lof') return [
      { type: 'paragraph', content: [{ type: 'text', text: 'Spis ilustracji', marks: [{ type: 'bold' }] }] },
      ...caps.map((t) => ({ type: 'paragraph', content: [{ type: 'text', text: t }] } as PMNode)),
    ];
    if (n.type === 'taskList') return tasks(n, 0);
    if (!n.content) return [n];
    return [{ ...n, content: n.content.flatMap(fix) }];
  };
  // lista zadań (pola wyboru) → akapity z ☐ / ☑ (Word i LibreOffice nie mają takiej listy)
  const tasks = (n: PMNode, lvl: number): PMNode[] => (n.content ?? []).flatMap((it) => (it.content ?? []).flatMap((c, i): PMNode[] => {
    if (c.type === 'taskList') return tasks(c, lvl + 1);
    if (c.type !== 'paragraph') return fix(c);
    const box: PMNode = { type: 'text', text: i === 0 ? (it.attrs?.checked ? '☑ ' : '☐ ') : '' };
    return [{ ...c, attrs: { ...c.attrs, indentLeft: lvl ? Math.round(lvl * 63) / 100 : c.attrs?.indentLeft ?? null }, content: [box, ...(c.content ?? [])].filter((x) => x.type !== 'text' || x.text) }];
  }));
  return fix(json)[0];
}

/** Akapity zaczynające się od ☐ / ☑ (np. z pliku DOCX/ODT) zamienia z powrotem na listę zadań. */
export function tasksFromHtml(html: string): string {
  if (!/[☐☑]/.test(html) || typeof DOMParser === 'undefined') return html;
  const d = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  // A checkbox with no text is a valid task; DOCX/ODT conversion can
  // collapse the trailing whitespace of a blank checkbox paragraph.
  const marker = /^[☐☑](?:\s|$)/;
  const isTask = (el: Element | null): el is HTMLElement => !!el && el.tagName === 'P' && marker.test(el.textContent ?? '');
  const list = () => { const ul=d.createElement('ul'); ul.setAttribute('data-type','taskList'); return ul; };
  const indent = (p:HTMLElement):number => {
    const raw=p.getAttribute('data-il');
    if(raw===null || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(raw.trim()))return 0;
    const value=Number(raw);
    return Number.isFinite(value)?value:0;
  };
  for (const p of Array.from(d.body.querySelectorAll('p'))) {
    if (p.closest('li') || !isTask(p) || isTask(p.previousElementSibling)) continue;
    const ul = list();
    p.before(ul);
    const stack:HTMLUListElement[]=[ul];
    // Our exporter encodes nested tasks as absolute 0.63 cm increments.
    // Infer a hierarchy only for that sequence of indents after an
    // unindented root; keep arbitrary foreign/imported indent attributes.
    const recoverNesting = Math.abs(indent(p))<0.03;
    let cur: Element | null = p;
    while (isTask(cur)) {
      const next: Element | null = cur.nextElementSibling;
      const raw=indent(cur), proposed=Math.round(raw/0.63);
      const depth=recoverNesting && proposed>=0 && proposed<=stack.length &&
        Math.abs(raw-proposed*0.63)<0.04 ? proposed : 0;
      if(depth===stack.length) {
        const parent=stack[depth-1].lastElementChild;
        if(parent) { const nested=list(); parent.appendChild(nested); stack.push(nested); }
      } else stack.length=depth+1;
      // Remove only the transport indentation that is now represented by
      // the nested list itself, avoiding an extra visual indent.
      if(depth>0 && stack[depth])cur.removeAttribute('data-il');
      const li = d.createElement('li'); li.setAttribute('data-type', 'taskItem'); li.setAttribute('data-checked', String((cur.textContent ?? '').startsWith('☑')));
      // The marker and following space may be split across formatted runs.
      let remaining = marker.exec(cur.textContent ?? '')?.[0].length ?? 0;
      const walker = d.createTreeWalker(cur, NodeFilter.SHOW_TEXT);
      while (remaining > 0) {
        const t = walker.nextNode() as Text | null;
        if (!t) break;
        const consumed = Math.min(remaining,t.data.length);
        t.deleteData(0,consumed); remaining -= consumed;
      }
      li.appendChild(cur); (stack[depth]??ul).appendChild(li); cur = next;
    }
  }
  return d.body.innerHTML;
}

/** Pierwszy i ostatni element każdej zakładki (mogą leżeć w różnych akapitach). */
export function bookmarkEdges(json: PMNode): { start: Map<PMNode, string[]>; end: Map<PMNode, string[]> } {
  const first = new Map<string, PMNode>(), last = new Map<string, PMNode>();
  const walk = (n: PMNode) => {
    for (const m of n.marks ?? []) if (m.type === 'bookmark' && m.attrs?.name) { if (!first.has(m.attrs.name)) first.set(m.attrs.name, n); last.set(m.attrs.name, n); }
    (n.content ?? []).forEach(walk);
  };
  walk(json);
  const by = (src: Map<string, PMNode>) => { const out = new Map<PMNode, string[]>(); for (const [name, n] of src) out.set(n, [...(out.get(n) ?? []), name]); return out; };
  return { start: by(first), end: by(last) };
}

export interface CommentRange { id: number; mark: PMMark }
/** Native DOCX/ODT comment markers describe one range per ID. Split a
 * genuinely disjoint range, but keep continuous and crossing ranges intact. */
export function commentEdges(json: PMNode): { start: Map<PMNode,CommentRange[]>; end: Map<PMNode,CommentRange[]>; ranges: CommentRange[] } {
  const start = new Map<PMNode,CommentRange[]>(), end = new Map<PMNode,CommentRange[]>(), ranges:CommentRange[]=[];
  const active = new Map<string,{range:CommentRange;last:PMNode}>();
  const push=(map:Map<PMNode,CommentRange[]>,node:PMNode,range:CommentRange)=>{
    const found=map.get(node);if(found)found.push(range);else map.set(node,[range]);
  };
  const close=(key:string,state:{range:CommentRange;last:PMNode})=>{push(end,state.last,state.range);active.delete(key);};
  const supported = new Set(['text','hardBreak','image','footnote','equation','seqField','xref','mergeField']);
  const walk=(n:PMNode)=>{
    if(supported.has(n.type)){
      const current=new Map<string,PMMark>();
      for(const mark of n.marks??[])if(mark.type==='comment'){
        const a=mark.attrs??{};
        current.set(JSON.stringify([a.id,a.text,a.author,a.date]),mark);
      }
      for(const [key,state] of active)if(!current.has(key))close(key,state);
      for(const [key,mark] of current){
        const state=active.get(key);
        if(state)state.last=n;
        else{const range={id:ranges.length,mark};ranges.push(range);push(start,n,range);active.set(key,{range,last:n});}
      }
    }else{
      if(n.type==='pageBreak')for(const [key,state] of active)close(key,state);
      for(const child of n.content??[])walk(child);
    }
  };
  walk(json);for(const [key,state] of active)close(key,state);
  return {start,end,ranges};
}

/** Resolve the logical grid across all rows. A merged or imported first
 * row can have no width metadata while a subsequent row has exact widths. */
export function tableWidths(first: PMNode[], available: number, rows?: PMNode[]): number[] {
  const area = Number.isFinite(available) && available > 0 ? available : 1;
  const widths: number[] = [];
  const occupied: number[]=[];
  const spanOf=(raw:unknown)=>{const n=Number(raw??1);return Number.isSafeInteger(n)&&n>0?n:1;};
  for(const [index,row] of (rows??[{type:'tableRow',content:first}]).entries()){
    let col=0;
    for(const cell of row.content??[]){
      while((occupied[col]??0)>index)col++;
      const span=spanOf(cell.attrs?.colspan),rs=spanOf(cell.attrs?.rowspan);
      if(span>4096-col)throw new Error('Zbyt szeroka tabela: ponad 4096 kolumn.');
      for(let i=0;i<span;i++){
        const w=Number(cell.attrs?.colwidth?.[i]);
        if(widths[col+i]===undefined)widths[col+i]=0;
        if(!widths[col+i]&&Number.isFinite(w)&&w>0)widths[col+i]=w;
        occupied[col+i]=index+rs;
      }
      col+=span;
    }
  }
  if (!widths.length) return [area];
  const sum = widths.reduce((a,b) => a+b, 0);
  const missing = widths.filter(w => !w).length;
  const fallback = Math.max(25, (area - sum) / (missing || 1));
  const filled = widths.map(w => w || fallback);
  const max = Math.max(...filled);
  const relative = filled.map(w => w / max);
  const total = relative.reduce((a,b) => a+b,0);
  if (max <= area / total) return filled;
  return relative.map(w => w * (area / total));
}

export function widthAttr(grid: number[], start: number, span: number): string {
  if (!Number.isSafeInteger(start) || start < 0 || !Number.isSafeInteger(span) || span <= 0) return '';
  const widths = grid.slice(start, start + span).map(Math.round);
  return widths.length === span && widths.every(w => Number.isSafeInteger(w) && w > 0) ? ' colwidth="' + widths.join(',') + '"' : '';
}


