import {afterEach,beforeEach,expect,it,vi} from 'vitest';
import {parseChartData,chartToText,rasterizeChart} from '../src/slides/slideapp';
import {mountWriter} from '../src/writer/writer';
import {mountSheets} from '../src/sheets/sheetapp';
import type {Editor} from '@tiptap/core';
import type {El} from '../src/slides/model';
const root=()=>document.body.appendChild(document.createElement('main'));
beforeEach(()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
  vi.stubGlobal('confirm',()=>true);
});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('076 slide chart data round trips quoted categories and series names',()=>{
 const ch={type:'column' as const,title:'X',cats:['A;B','C\nD','E"F'],series:[{name:'a,b; "c"',vals:[1,2,3]}]};
 expect(parseChartData(chartToText(ch))).toEqual({cats:ch.cats,series:ch.series});
 expect(parseChartData('Kategoria\tSeria\nA\t1,5').series[0].vals).toEqual([1.5]);
});
it('077 chart rasterization resolves even when a canvas refuses export',async()=>{
 const el:El={type:'chart',id:'a',x:0,y:0,w:400,h:300,ch:{type:'column',title:'X',cats:['A'],series:[{name:'B',vals:[1]}]}};
 class ImageStub {onload?:()=>void;set src(_:string){this.onload?.();}}
 vi.stubGlobal('Image',ImageStub);
 vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockImplementation(()=>{throw Error('canvas');});
 expect(await rasterizeChart(el)).toBeNull();
 expect(await rasterizeChart({...el,w:Infinity})).toBeNull();
});
it('078 a stale note dialog does not modify a different worksheet',async()=>{
 const main=root();await mountSheets(main,null);
 const cell=main.querySelector<HTMLElement>('td[data-r="0"][data-c="0"]')!;
 cell.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
 const button=Array.from(document.querySelectorAll<HTMLElement>('.ctxmenu button')).find(e=>e.textContent?.includes('Dodaj notatkę'))!;
 button.click();
 const form=main.querySelector<HTMLFormElement>('.modal-bg form')!;
 form.querySelector('textarea')!.value='Wrong sheet';
 main.querySelector<HTMLButtonElement>('#addsheet')!.click();
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 window.dispatchEvent(new Event('pagehide'));
 const d=JSON.parse(localStorage.getItem('obp.sheets.draft.v1')!);
 expect(d.wb.sheets.every((s:{cells:Record<string,{note?:string}>})=>!s.cells['0,0']?.note)).toBe(true);
});
it('079 a rename dialog cannot rename a replacement workbook',async()=>{
 const main=root();await mountSheets(main,null);
 main.querySelector<HTMLElement>('#tabs [data-i="0"]')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 const form=main.querySelector<HTMLFormElement>('.modal-bg form')!;
 form.querySelector('input')!.value='Old dialog';
 main.querySelector<HTMLButtonElement>('#new')!.click();
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await Promise.resolve();
 expect(main.querySelector('#tabs [data-i="0"]')?.textContent).not.toContain('Old dialog');
});
it('080 malformed saved styles cannot prevent the Writer from opening',async()=>{
 localStorage.setItem('obp-my-styles',JSON.stringify({name:'invalid'}));
 const main=root();await mountWriter(main,null);
 expect(main.querySelector('.ProseMirror')).not.toBeNull();
 expect(main.querySelector<HTMLSelectElement>('#mystyle')!.options).toHaveLength(1);
});
it('081 outdated comment dialog cannot annotate replacement text',async()=>{
 const main=root();await mountWriter(main,null);
 const editor=(main.querySelector('.ProseMirror') as HTMLElement & {editor:Editor}).editor;
 editor.commands.setContent('<p>Before</p>');editor.commands.setTextSelection({from:1,to:5});
 main.querySelector<HTMLButtonElement>('#cmt')!.click();
 const form=main.querySelector<HTMLFormElement>('.modal-bg form')!;
 form.querySelector('input')!.value='Old comment';
 editor.commands.setContent('<p>After</p>');
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await Promise.resolve();
 expect(editor.getHTML()).not.toContain('Old comment');
 expect(editor.getText()).toBe('After');
});
