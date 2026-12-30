// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { nativeDataBuffer, resolveNativeFile, sniffExt, targetForExt } from '../src/native';
import { mountLauncher } from '../src/launcher';
import { getRecent,listRecent } from '../src/recent';
vi.mock('../src/recent',()=>({getRecent:vi.fn(),listRecent:vi.fn().mockResolvedValue([]),removeRecent:vi.fn()}));
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.clearAllMocks();});
it('gives native documents a usable file extension from their package contents, even with an opaque or wrong filename',async()=>{
  const zip=new JSZip();zip.file('word/document.xml','<document/>');const buf=await zip.generateAsync({type:'arraybuffer'});
  expect((await resolveNativeFile('raport.bin',buf))?.file.name).toBe('raport.docx');
  expect((await resolveNativeFile('raport',buf))?.file.name).toBe('raport.docx');
  expect((await resolveNativeFile('Report.DOCM',buf))?.file.name).toBe('Report.DOCM');
  expect((await resolveNativeFile('raport.bin',buf))?.target).toBe('dokumenty');
  expect(targetForExt('__proto__')).toBeNull();expect(targetForExt('constructor')).toBeNull();
  const other=new JSZip();other.file('mimetype','text/plain');
  expect(await sniffExt(await other.generateAsync({type:'arraybuffer'}))).toBeNull();
});
it('keeps native binary data unchanged when the filesystem delivers a Blob instead of base64',async()=>{
  const bytes=new Uint8Array([0,255,128,80,75,3,4,0]);
  for(const payload of [new Blob([bytes]),btoa(String.fromCharCode(...bytes))]){
    expect(new Uint8Array(await nativeDataBuffer(payload))).toEqual(bytes);
  }
});
it('allows supported macro templates and shows in the file picker the same types handled by each editor',async()=>{
  const root=document.createElement('main');document.body.append(root);const open=vi.fn();mountLauncher(root,open);
  const input=root.querySelector<HTMLInputElement>('#fileinput')!;
  for(const [name,target] of [['w.dotm','dokumenty'],['s.xltm','tabele'],['p.ppsm','prezentacje']]){
    expect(input.accept.split(',')).toContain('.'+name.split('.')[1]);
    const file=new File(['test'],name);
    const event=new Event('drop',{bubbles:true,cancelable:true});
    Object.defineProperty(event,'dataTransfer',{value:{files:[file]}});
    root.dispatchEvent(event);await vi.waitFor(()=>expect(open).toHaveBeenLastCalledWith(file,target));
  }
});
it('does not open a stale recent-file result after navigating out of the launcher',async()=>{
  const root=document.createElement('main');document.body.append(root);const open=vi.fn();
  vi.mocked(listRecent).mockResolvedValueOnce([{id:'d:a.docx',name:'a.docx',target:'dokumenty',ts:0,size:2}]);
  let finish!:(file:File|null)=>void;
  vi.mocked(getRecent).mockReturnValueOnce(new Promise(resolve=>{finish=resolve;}));
  mountLauncher(root,open);await Promise.resolve();
  root.querySelector<HTMLButtonElement>('.ritem')!.click();
  window.dispatchEvent(new Event('paker:leave'));
  finish(new File(['ok'],'a.docx'));await Promise.resolve();
  expect(open).not.toHaveBeenCalled();
});