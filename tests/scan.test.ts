import { afterEach, expect, it, vi } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { openWizard } from '../src/writer/wizard';
import { extractTable } from '../src/ai/core';

let editor: Editor | undefined;
afterEach(()=>{
  editor?.destroy();
  editor=undefined;
  document.body.replaceChildren();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

function setup(){
  const revokes=vi.fn();
  const images: MockImage[]=[];
  class MockImage {
    naturalWidth=2000;
    naturalHeight=1000;
    onload?:()=>void;
    onerror?:()=>void;
    constructor(){ images.push(this); }
  }
  vi.stubGlobal('Image',MockImage);
  vi.stubGlobal('URL',class extends URL {
    static createObjectURL=(f:File)=>f.name;
    static revokeObjectURL=revokes;
  });
  const ctx={drawImage:vi.fn(),fillRect:vi.fn(),fillStyle:''};
  vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockReturnValue(ctx as any);
  vi.spyOn(HTMLCanvasElement.prototype,'toDataURL').mockReturnValue('data:image/jpeg;base64,AAAA');
  editor=new Editor({extensions:createExtensions()});
  openWizard(document.body,editor);
  const input=document.querySelector<HTMLInputElement>('#w-img')!;
  function select(name:string){
    Object.defineProperty(input,'files',{configurable:true,value:name?[new File(['test'],name)]:[]});
    input.dispatchEvent(new Event('change'));
    return images.at(-1)!;
  }
  return {select,ctx,revokes,button:document.querySelector<HTMLButtonElement>('[data-x=ai]')!,
    status:document.querySelector<HTMLElement>('.wiz-imgst')!};
}
const flush=()=>new Promise(resolve=>setTimeout(resolve,0));
it('blocks submission while a replacement scan loads',async()=>{
  const {select,button}=setup();
  select('old').onload?.(); await flush();
  select('new');
  expect(button.disabled).toBe(true);
});
it('never restores a superseded scan',async()=>{
  const {select,status}=setup();
  const old=select('old');
  select('new').onload?.(); await flush();
  old.onload?.(); await flush();
  expect(status.textContent).toContain('new');
});
it('rejects broken scans and allows a retry',async()=>{
  const {select,status,ctx,button}=setup();
  select('broken').onerror?.(); await flush();
  expect(ctx.drawImage).not.toHaveBeenCalled();
  expect(status.textContent).toMatch(/nie udało/i);
  expect(button.disabled).toBe(false);
});
it('releases pending object URL when the wizard closes',()=>{
  const {select,revokes}=setup();
  select('scan');
  document.querySelector<HTMLButtonElement>('[data-x=cancel]')!.click();
  expect(revokes).toHaveBeenCalledWith('scan');
});
it('uses white paper for transparent scans',async()=>{
  const {select,ctx}=setup();
  select('scan').onload?.(); await flush();
  expect(ctx.fillRect).toHaveBeenCalledWith(0,0,1600,800);
});
it('keeps escaped pipe characters inside the correct cell',()=>{
  expect(extractTable('|A|B|\n|---|---|\n|a\\|b|1|')?.[1]).toEqual(['a|b','1']);
});
it('preserves rows containing only dashes after the separator',()=>{
  expect(extractTable('|A|B|\n|---|---|\n|-|-|')?.[1]).toEqual(['-','-']);
});
it('preserves decimal commas and quoted separators',()=>{
  expect(extractTable('Opis;Cena\n"A;B";2,50')?.[1]).toEqual(['A;B','2,50']);
});
it('keeps empty outer columns in tab-separated responses',()=>{
  expect(extractTable('A\tB\tC\n\t2\t')?.[1]).toEqual(['','2','']);
});
it('discarding the file selection cannot reinstate the original photo',async()=>{
  const {select,status,button,revokes}=setup();
  const old=select('old');
  select('');
  old.onload?.();
  await flush();
  expect(status.textContent).toBe('');
  expect(button.disabled).toBe(false);
  expect(revokes).toHaveBeenCalledTimes(1);
});
it('cleans up a canvas encoding failure without disabling retries',async()=>{
  const {select,button,revokes,status}=setup();
  vi.mocked(HTMLCanvasElement.prototype.toDataURL).mockReturnValueOnce('data:,');
  select('bad').onload?.(); await flush();
  expect(status.textContent).toMatch(/nie udało/i);
  expect(button.disabled).toBe(false);
  expect(revokes).toHaveBeenCalledWith('bad');
  select('retry').onload?.(); await flush();
  expect(status.textContent).toContain('retry');
});
