// Korespondencja seryjna: dane z CSV/XLSX/ODS, pola «Nazwa» w dokumencie i scalanie.
import { Node } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { parseCsv, parseSeparated } from '../sheets/csv';

export interface MergeData { fields: string[]; rows: Record<string, string>[] }

const MAX_MERGE_INPUT_BYTES=32*1024*1024,MAX_MERGE_INPUT_CELLS=1000000;
const inputTooLarge=()=>new Error('Źródło korespondencji seryjnej jest za duże. Podziel je na mniejsze pliki.');

/** Pierwszy wiersz to nazwy pól; puste wiersze pomijamy. */
export function tableToData(table: string[][]): MergeData {
  const first = table.findIndex(row => row.some(v => v.trim()));
  const head = table[first] ?? [];
  const cols = head.map((h, i) => ({ name: h.trim(), i })).filter((c) => c.name);
  const used = new Set<string>();
  const reserved = new Set(cols.map(c => c.name));
  const nextSuffix = new Map<string, number>();
  for (const c of cols) {
    const base = c.name;
    if (used.has(base)) {
      let suffix = nextSuffix.get(base) ?? 2;
      do { c.name = base + ' (' + suffix++ + ')'; } while (reserved.has(c.name) || used.has(c.name));
      nextSuffix.set(base, suffix);
    }
    used.add(c.name);
  }
  // A sparse table can expand into a huge number of named values.
  const rows:Record<string,string>[]=[];
  for(let i=first+1;i<table.length;i++){
    const r=table[i];
    if(!cols.some(c=>r[c.i]?.trim()))continue;
    if((rows.length+1)*cols.length>MAX_MERGE_INPUT_CELLS)throw inputTooLarge();
    rows.push(Object.fromEntries(cols.map(c=>[c.name,r[c.i]??''])));
  }
  return { fields: cols.map((c) => c.name), rows };
}

export async function readData(file: File): Promise<MergeData> {
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
  if(file.size>MAX_MERGE_INPUT_BYTES)throw inputTooLarge();
  async function boundedBuffer(){
    const buf=await file.arrayBuffer();
    if(buf.byteLength>MAX_MERGE_INPUT_BYTES)throw inputTooLarge();
    if(buf.byteLength!==file.size)throw new Error('Niekompletny odczyt danych korespondencji seryjnej.');
    return buf;
  }
  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
    const bytes = new Uint8Array(await boundedBuffer());
    const encoding = bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le'
      : bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8';
    const explicitUnicode = encoding !== 'utf-8' || (bytes[0] === 239 && bytes[1] === 187 && bytes[2] === 191);
    let text: string;
    try { text = new TextDecoder(encoding,{fatal:true}).decode(bytes); }
    catch {
      if (explicitUnicode) throw new Error('Niepoprawne kodowanie Unicode pliku danych.');
      text = new TextDecoder('windows-1250').decode(bytes);
    }
    return tableToData(ext === 'tsv' ? parseSeparated(text,'\t',MAX_MERGE_INPUT_CELLS) : parseCsv(text,MAX_MERGE_INPUT_CELLS));
  }
  if (!['xlsx', 'xlsm', 'ods'].includes(ext)) throw new Error('Nieobsługiwany format danych korespondencji seryjnej.');
  const { exportCsv } = await import('../sheets/csv');
  const buf = await boundedBuffer();
  const wb = ext === 'ods' ? await (await import('../sheets/ods')).importOds(buf) : await (await import('../sheets/xlsx')).importXlsx(buf);
  const csv = exportCsv(wb, 0, ';').replace(/^\uFEFF/,'');
  // exportCsv may prepend an explicit separator to protect a literal sep=... heading.
  return tableToData(parseSeparated(csv.replace(/^sep=;\r\n/,''),';',MAX_MERGE_INPUT_CELLS));
}

const previewKey = new PluginKey<Record<string, string> | null>('mergePreview');
export const previewMeta = previewKey;

export const MergeField = Node.create({
  name: 'mergeField', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes() { return { name: { default: '', rendered: false } }; },
  parseHTML() { return [{ tag: 'span[data-merge]', getAttrs: (el) => ({ name: (el as HTMLElement).getAttribute('data-merge') }) }]; },
  renderHTML({ node }) { return ['span', { 'data-merge': node.attrs.name, class: 'mfield' }, `«${node.attrs.name}»`]; },
  renderText({ node }) { return `«${node.attrs.name}»`; },
  addNodeView() {
    return ({ node, decorations }) => {
      const dom = document.createElement('span'); dom.className = 'mfield'; dom.dataset.merge = node.attrs.name;
      const paint = (decos: readonly unknown[]) => {
        const v = (decos as { spec?: { value?: string } }[]).map((d) => d.spec?.value).find((x) => x !== undefined);
        dom.textContent = v === undefined ? `«${node.attrs.name}»` : v || ' ';
      };
      paint(decorations);
      return { dom, update: (n, decos) => { if (n.type.name !== 'mergeField' || n.attrs.name !== node.attrs.name) return false; paint(decos); return true; } };
    };
  },
  addProseMirrorPlugins() {
    return [new Plugin<Record<string, string> | null>({
      key: previewKey,
      state: { init: () => null, apply: (tr, v) => { const m = tr.getMeta(previewKey); return m === undefined ? v : m; } },
      props: {
        decorations(state) {
          const row = previewKey.getState(state);
          if (!row) return null;
          const out: Decoration[] = [];
          state.doc.descendants((n, pos) => {
            if (n.type.name === 'mergeField' && Object.prototype.hasOwnProperty.call(row,n.attrs.name)) out.push(Decoration.node(pos, pos + n.nodeSize, {}, { value: row[n.attrs.name] }));
          });
          return DecorationSet.create(state.doc, out);
        },
      },
    })];
  },
});

type J = { type: string; attrs?: Record<string, any>; marks?: { type: string; attrs?: Record<string, any> }[]; content?: J[]; text?: string };

/** Dokument wynikowy: kopia na każdy rekord, rozdzielone podziałem strony. */
export function mergeDocument(doc: J, rows: Record<string, string>[]): J {
  if (!rows.length) throw new Error('Brak rekordów do scalenia.');
  // Bound the expanded document before allocating millions of nodes or runs.
  const MAX_NODES = 200000, MAX_TEXT = 20000000;
  let nodes = 0, characters = 0;
  function account(count: number, length = 0) {
    nodes += count; characters += length;
    if (nodes > MAX_NODES || characters > MAX_TEXT)
      throw new Error('Dokument seryjny jest za duży. Podziel rekordy na mniejsze partie.');
  }
  // Keep internal reference targets separate for each merged record.
  // Reserve existing bookmark and unresolved reference names, so a newly
  // generated name cannot accidentally turn a broken reference into a valid one.
  const sourceNames=new Set<string>(),reserved=new Set<string>(),reservedRevisions=new Set<string>();
  const localTarget=(href:unknown):string|null=>{
    if(typeof href!=='string'||!href.startsWith('#')||href.length<2)return null;
    try{return decodeURIComponent(href.slice(1));}catch{return href.slice(1);}
  };
  // Bound the source traversal itself, before the recursive expansion.
  // A cyclic or excessively deep recovered document must fail explicitly.
  const stack:{node:J;depth:number}[]=[{node:doc,depth:0}];
  let scanned=0;
  while(stack.length){
    const {node:n,depth}=stack.pop()!;
    if(++scanned>MAX_NODES||depth>256)throw new Error('Dokument seryjny jest za duży. Podziel rekordy na mniejsze partie.');
    for(const m of n.marks??[]){
      if((m.type==='insertion'||m.type==='deletion')&&typeof m.attrs?.id==='string')reservedRevisions.add(m.attrs.id);
      if(m.type==='bookmark'&&typeof m.attrs?.name==='string'){
        sourceNames.add(m.attrs.name);reserved.add(m.attrs.name);
      } else if(m.type==='link'){
        const target=localTarget(m.attrs?.href);if(target!==null)reserved.add(target);
      }
    }
    if(n.type==='xref'&&typeof n.attrs?.target==='string')reserved.add(n.attrs.target);
    for(const child of n.content??[])stack.push({node:child,depth:depth+1});
  }
  let serial=0,revisionSerial=0;
  let names=new Map<string,string>(),revisions=new Map<string,string>();
  const revisionId=(type:string,id:string)=>{
    const key=type+':'+id;let next=revisions.get(key);
    if(next===undefined){do{next='_PakerMergeRevision'+(++revisionSerial).toString(36);}while(reservedRevisions.has(next));reservedRevisions.add(next);revisions.set(key,next);}
    return next;
  };
  const recordName=(name:string,first:boolean)=>{
    if(first||!sourceNames.has(name))return name;
    let found=names.get(name);
    if(!found){
      do {found='_PakerMerge'+(++serial).toString(36);}while(reserved.has(found));
      reserved.add(found);names.set(name,found);
    }
    return found;
  };
  const fill = (n: J, row: Record<string, string>, first: boolean): J[] => {
    // Comments are still kept only in the first copy. Bookmark names are
    // rewritten together with their references, not discarded.
    const marks = n.marks?.filter(m=>first||m.type!=='comment').map(original=>{
      const m={...original,...(original.attrs?{attrs:structuredClone(original.attrs)}:{})};
      if(m.type==='bookmark'&&typeof m.attrs?.name==='string')
        return {...m,attrs:{...m.attrs,name:recordName(m.attrs.name,first)}};
      if(!first&&(m.type==='insertion'||m.type==='deletion')&&typeof m.attrs?.id==='string')
        return {...m,attrs:{...m.attrs,id:revisionId(m.type,m.attrs.id)}};
      if(m.type==='link'){
        const target=localTarget(m.attrs?.href);
        if(target!==null){const next=recordName(target,first);if(next!==target)return {...m,attrs:{...m.attrs,href:'#'+encodeURIComponent(next)}};}
      }
      return m;
    });
    if (n.type === 'mergeField') {
      const name = n.attrs?.name;
      if (!Object.prototype.hasOwnProperty.call(row,name)) throw new Error('Brak kolumny: ' + name);
      const value = row[name];
      // Reject data that cannot survive a native XML document round-trip.
      // Keep legal tabs, CR/LF and supplementary Unicode characters.
      if(typeof value!=='string'||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\uD800-\uDFFF\uFFFE\uFFFF]/u.test(value))
        throw new Error('Niepoprawne znaki w polu korespondencji: '+name);
      // There is no zero-width text node in the Writer schema. Do not
      // silently erase a bookmarked/commented empty field and its identity.
      if(!value&&marks?.some(m=>m.type==='bookmark'||m.type==='comment'))
        throw new Error('Puste pole korespondencji zawiera zakładkę lub komentarz: '+name);
      // Count line boundaries without first allocating the complete split array.
      let lines = 1;
      for (let i=0; i<value.length; i++) {
        if (value[i] === '\r' || value[i] === '\n') {
          lines++;
          if (value[i] === '\r' && value[i+1] === '\n') i++;
          if (lines > MAX_NODES) throw new Error('Dokument seryjny jest za duży. Podziel rekordy na mniejsze partie.');
        }
      }
      account(2 * lines - 1, value.length);
      const parts: J[] = [];
      value.split(/\r\n?|\n/).forEach((line,i) => {
        if (i) parts.push({type:'hardBreak',...(marks?.length?{marks}:{})});
        if (line) parts.push({type:'text',text:line,marks});
      });
      return parts;
    }
    account(1, n.text?.length ?? 0);
    const out: J = { ...n, ...(n.attrs?{attrs:structuredClone(n.attrs)}:{}) };
    if(n.type==='xref'&&typeof n.attrs?.target==='string')
      out.attrs={...out.attrs,target:recordName(n.attrs.target,first)};
    if (marks) out.marks = marks;
    if (n.content) out.content = n.content.flatMap((c) => fill(c, row, first));
    return [out];
  };
  const content: J[] = [];
  rows.forEach((row, i) => {
    names=new Map();revisions=new Map();
    if (i && !/^page(Break|Section)$/.test(content[content.length-1]?.type ?? '') && !/^page(Break|Section)$/.test(doc.content?.[0]?.type ?? '')) {
      account(1);
      content.push({ type: 'pageBreak' });
    }
    // Avoid exceeding the JS call argument limit for a legal, large document.
    for(const n of doc.content ?? [])for(const part of fill(n,row,i===0))content.push(part);
  });
  return { type: 'doc', content };
}

