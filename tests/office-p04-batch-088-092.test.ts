import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {buildPivot} from '../src/sheets/pivot';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {newDeck} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';

it('P04-088 distinguishes literal Razem categories from totals on both axes',()=>{
 const rows=[['row','col','amount'],['Razem','Razem',10],['"Razem"','"Razem"',20]];
 const out=buildPivot(rows,{rowField:0,colField:1,valField:2,fn:'sum'});
 expect(new Set(out.slice(1).map(r=>r[0])).size).toBe(3);
 expect(new Set(out[0].slice(1)).size).toBe(3);
 expect(out.at(-1)?.at(-1)).toBe(30);
 expect(out.at(-1)?.[0]).toBe('Razem');
});
it('P04-089 rejects stale or invalid pivot fields rather than producing a misleading empty category',()=>{
 const rows=[['row','value'],['A',12]];
 const spec={rowField:0,colField:null,valField:1,fn:'sum'} as const;
 for(const invalid of [{rowField:2},{valField:-1},{colField:0.5}])expect(()=>buildPivot(rows,{...spec,...invalid})).toThrow(/Niepoprawne pole/);
 expect(buildPivot(rows,spec).at(-1)).toEqual(['Razem',12]);
});
function calc(f:string){
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:10});setCell(sh,1,0,{v:20});setCell(sh,0,1,{v:'0'});setCell(sh,1,1,{v:'TRUE'});setCell(sh,0,2,{v:'not a boolean'});setCell(sh,1,2,{v:1});
 setCell(sh,5,5,{f});
 return new Evaluator(wb).value(0,5,5);
}
it('P04-090 GCD/LCM reject unsafe integer operands and overflowing multiples',()=>{
 expect(String(calc('GCD(9007199254740992,2)'))).toBe('#LICZBA!');
 expect(String(calc('LCM(9007199254740991,2)'))).toBe('#LICZBA!');
 expect(calc('LCM(9007199254740991,2,0)')).toBe(0);
 expect(calc('GCD(18,12)')).toBe(6);
 expect(calc('LCM(4,6)')).toBe(12);
});
it('P04-091 FILTER rejects text that cannot be converted to a boolean and respects false numeric masks',()=>{
 expect(String(calc('FILTER(A1:A2,C1:C2)'))).toBe('#ARG!');
 expect(calc('FILTER(A1:A2,B1:B2)')).toBe(20);
 expect(String(calc('FILTER(A1:A2,B1:B2,0,5)'))).toBe('#ARG!');
});
it('P04-092 imports the frame description rather than the short title as image alternative text',async()=>{
 const deck=newDeck();
 deck.media.m='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a+ZkAAAAASUVORK5CYII=';
 deck.slides[0].els=[{id:'image',type:'image',x:10,y:20,w:200,h:100,img:'m',alt:'Short title'}];
 const zip=await JSZip.loadAsync(await exportOdp(deck));
 const xml=await zip.file('content.xml')!.async('string');
 expect(xml).toContain('<svg:title>Short title</svg:title>');
 zip.file('content.xml',xml.replace('<svg:title>Short title</svg:title>','<svg:title>Short title</svg:title><svg:desc>Detailed description</svg:desc>'));
 const imported=await importOdp(await zip.generateAsync({type:'uint8array'}));
 expect(imported.slides[0].els[0].alt).toBe('Detailed description');
 expect((await importOdp(await exportOdp(imported))).slides[0].els[0].alt).toBe('Detailed description');
});
