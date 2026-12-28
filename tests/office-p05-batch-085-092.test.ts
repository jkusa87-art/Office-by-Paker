import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {newDeck} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import JSZip from 'jszip';
async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],i)=>setCell(wb.sheets[0],i,0,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);for(const [i,[f,want]] of cases.entries()){expect(copy.sheets[0].cells[i+',0']?.f,f).toBe(f);const v=e.value(0,i,0);if(typeof want==='number')expect(v,f).toBeCloseTo(want,12);else if(want.startsWith('#'))expect(String(v),f).toBe(want);else expect(v,f).toBe(want);}};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-085 master chart has editable data in PPTX',async()=>{const d=newDeck();d.master={els:[{id:'m',type:'chart',x:10,y:10,w:100,h:100,ch:{type:'column',title:'Master',cats:['A'],series:[{name:'Series',vals:[7]}]}}]};const b=await exportPptx(d),z=await JSZip.loadAsync(b);expect(z.file('ppt/charts/chart1.xml')).not.toBeNull();expect((await z.file('ppt/slideMasters/_rels/slideMaster1.xml.rels')!.async('string'))).toContain('../charts/chart1.xml');const out=await importPptx(b);expect(out.master?.els.find(e=>e.type==='chart')?.ch?.series[0].vals).toEqual([7]);});
it('P05-086 IMSQRT principal root',async()=>verify([['IMSQRT(-4)','2i'],['IMSQRT(9)','3'],['IMREAL(IMSQRT("3+4j"))',2],['IMAGINARY(IMSQRT("3-4j"))',-1]]));
it('P05-087 IMPOWER real exponent',async()=>verify([['IMPOWER(4,0.5)','2'],['IMREAL(IMPOWER("i",2))',-1],['IMAGINARY(IMPOWER(-1,0.5))',1],['IMPOWER(0,-1)','#LICZBA!']]));
it('P05-088 IMSIN complex sine',async()=>verify([['IMSIN(0)','0'],['IMREAL(IMSIN("1+2i"))',Math.sin(1)*Math.cosh(2)],['IMAGINARY(IMSIN("1+2i"))',Math.cos(1)*Math.sinh(2)]]));
it('P05-089 IMCOS complex cosine',async()=>verify([['IMCOS(0)','1'],['IMREAL(IMCOS("1+2j"))',Math.cos(1)*Math.cosh(2)],['IMAGINARY(IMCOS("1+2j"))',-Math.sin(1)*Math.sinh(2)]]));
it('P05-090 IMSINH hyperbolic sine',async()=>verify([['IMSINH(0)','0'],['IMREAL(IMSINH("1+2i"))',Math.sinh(1)*Math.cos(2)],['IMAGINARY(IMSINH("1+2i"))',Math.cosh(1)*Math.sin(2)]]));
it('P05-091 IMCOSH hyperbolic cosine',async()=>verify([['IMCOSH(0)','1'],['IMREAL(IMCOSH("1+2i"))',Math.cosh(1)*Math.cos(2)],['IMAGINARY(IMCOSH("1+2i"))',Math.sinh(1)*Math.sin(2)]]));
it('P05-092 IMTAN scaled complex tangent',async()=>verify([['IMREAL(IMTAN(1))',Math.tan(1)],['IMAGINARY(IMTAN("i"))',Math.tanh(1)],['IMTAN("1000j")','j'],['IMTAN("bad")','#LICZBA!']]));
