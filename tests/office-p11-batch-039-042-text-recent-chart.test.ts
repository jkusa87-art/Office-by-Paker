// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { parseInput, literalEditText, newSheet } from '../src/sheets/model';
import { formatValue } from '../src/sheets/format';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';
import { addRecent, removeRecent } from '../src/recent';
import { chartSvg } from '../src/sheets/chart';
afterEach(()=>vi.unstubAllGlobals());

it('P11-039: explicit custom text-only format preserves identifiers, boolean-like and formula-like input on editing and round-trip',async()=>{
 const fmt='"ID: "@',s={fmt};
 expect(parseInput('00123',{s})).toEqual({v:'00123',s});
 expect(parseInput('TRUE',{s})?.v).toBe('TRUE');
 expect(parseInput('=A1',{s})?.v).toBe('=A1');
 expect(parseInput('42',{s:{fmt:'"@"0'}})?.v).toBe(42);
 const sheet=newSheet('Data');sheet.cells['0,0']=parseInput('00123',{s})!;
 for(const [save,open] of [[exportXlsx,importXlsx],[exportOds,importOds]] as const){
  const wb=await open(await save({sheets:[sheet]}));
  const cell=wb.sheets[0].cells['0,0'];
  expect(cell.v).toBe('00123');expect(formatValue(cell.v!,cell.s?.fmt)).toBe('ID: 00123');
  expect(parseInput(literalEditText(cell),cell)?.v).toBe('00123');
 }
});

it('P11-040: removing a single recent file cancels its pending read, without cancelling another file',async()=>{
 let finishOld!:(b:ArrayBuffer)=>void,finishOther!:(b:ArrayBuffer)=>void;
 const old=new File(['old'],'old.docx'),other=new File(['other'],'other.docx');
 Object.defineProperty(old,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>finishOld=r)});
 Object.defineProperty(other,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>finishOther=r)});
 const put=vi.fn(),del=vi.fn(()=>queueMicrotask(()=>tx.oncomplete?.()));
 const getAll=vi.fn(()=>{const req:{result:unknown[];onsuccess?:()=>void}={result:[]};queueMicrotask(()=>{req.onsuccess?.();queueMicrotask(()=>tx.oncomplete?.());});return req;});
 const tx:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({put,delete:del,getAll})};
 vi.stubGlobal('indexedDB',{open:()=>{const req:{result:unknown;onsuccess?:()=>void}={result:{transaction:()=>tx,close:()=>{}}};queueMicrotask(()=>req.onsuccess?.());return req;}});
 const a=addRecent(old,'dokumenty'),b=addRecent(other,'dokumenty');
 expect(await removeRecent('dokumenty:old.docx')).toBe(true);
 finishOld(new Uint8Array([1,1,1]).buffer);await a;
 finishOther(new Uint8Array([2,2,2,2,2]).buffer);await b;
 expect(del).toHaveBeenCalledWith('dokumenty:old.docx');
 expect(put).toHaveBeenCalledOnce();expect(put.mock.calls[0][0].id).toBe('dokumenty:other.docx');
});

it('P11-041: chart preview is valid XML even with invalid controls and emoji on the label cutoff',()=>{
 const label='abcdefghijk😀Z';
 const svg=chartSvg({type:'column',title:'Title\u0001 & <>'},{cats:[label],series:[{name:'Series\u0002',vals:[1]}]},600,300);
 expect(svg).not.toContain('\u0001');expect(svg).not.toContain('\u0002');
 const doc=new DOMParser().parseFromString(svg,'image/svg+xml');
 expect(doc.getElementsByTagName('parsererror')).toHaveLength(0);
 expect(doc.documentElement.localName).toBe('svg');
 expect([...doc.getElementsByTagName('text')].some(e=>e.textContent=== 'abcdefghijk😀')).toBe(true);
 expect(()=>encodeURIComponent(svg)).not.toThrow();
});

it('P11-042: bar and column charts do not label missing measurements as zero; genuine zero remains a value',()=>{
 for(const type of ['bar','column'] as const){
  const svg=chartSvg({type,title:'Test'},{cats:['Missing','Zero','Value'],series:[{name:'S',vals:[0,0,9],missing:[true,false,false]}]},600,300);
  expect(svg).not.toContain('<title>S: Missing = 0</title>');
  expect(svg).toContain('<title>S: Zero = 0</title>');
  expect(svg).toContain('<title>S: Value = 9</title>');
 }
});
