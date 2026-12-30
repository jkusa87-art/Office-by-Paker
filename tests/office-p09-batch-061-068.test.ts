// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { mountLauncher } from '../src/launcher';
import { initNativeOpen } from '../src/native';
import { getRecent,listRecent,removeRecent } from '../src/recent';
import { captureDownload, documentSaves, readAsDataUrl, shareNative, download } from '../src/ui';
import { item, mountMenuBar } from '../src/menubar';

const mocks=vi.hoisted(()=>({write:vi.fn(),share:vi.fn()}));
vi.mock('../src/recent',()=>({getRecent:vi.fn(),listRecent:vi.fn().mockResolvedValue([]),removeRecent:vi.fn().mockResolvedValue(undefined)}));
vi.mock('@capacitor/filesystem',()=>({Filesystem:{writeFile:mocks.write},Directory:{Cache:'CACHE',Documents:'DOCUMENTS'}}));
vi.mock('@capacitor/share',()=>({Share:{share:mocks.share}}));
afterEach(()=>{
 window.dispatchEvent(new Event('paker:leave'));
 document.body.replaceChildren();
 vi.clearAllMocks();vi.unstubAllGlobals();vi.restoreAllMocks();
});
function drop(root:HTMLElement,file:File){
 const event=new Event('drop',{bubbles:true,cancelable:true});
 Object.defineProperty(event,'dataTransfer',{value:{files:[file]}});
 root.dispatchEvent(event);
}

it('opens an office package dropped with a temporary suffix, but not after a newer selection',async()=>{
 const root=document.body.appendChild(document.createElement('main')),open=vi.fn();
 const zip=new JSZip();zip.file('xl/workbook.xml','<workbook/>');
 const bytes=await zip.generateAsync({type:'arraybuffer'});
 mountLauncher(root,open);
 drop(root,new File([bytes],'book.download'));
 await vi.waitFor(()=>expect(open).toHaveBeenCalledOnce());
 expect(open.mock.calls[0][0].name).toBe('book.xlsx');expect(open.mock.calls[0][1]).toBe('tabele');
 let finish!:(b:ArrayBuffer)=>void;
 const old=new File([bytes],'old.temp');
 Object.defineProperty(old,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>finish=r)});
 // P13 checks the bounded ZIP prefix asynchronously before starting a full
 // read. Wait until that full read is actually pending, then supersede it.
 drop(root,old);await vi.waitFor(()=>expect(finish).toBeTypeOf('function'));
 drop(root,new File(['text'],'new.txt'));finish(bytes);
 await vi.waitFor(()=>expect(open).toHaveBeenCalledTimes(2));
 await new Promise(r=>setTimeout(r,10));
 expect(open).toHaveBeenCalledTimes(2);expect(open.mock.calls[1][0].name).toBe('new.txt');
 // Also supersede the earlier, prefix-only phase; it must not even begin
 // reading the stale complete archive.
 let releasePrefix!:(b:ArrayBuffer)=>void;
 const stale=new File([bytes],'stale.temp'),fullRead=vi.fn().mockResolvedValue(bytes);
 Object.defineProperty(stale,'slice',{value:()=>({arrayBuffer:()=>new Promise<ArrayBuffer>(r=>releasePrefix=r)})});
 Object.defineProperty(stale,'arrayBuffer',{value:fullRead});
 drop(root,stale);expect(releasePrefix).toBeTypeOf('function');drop(root,new File(['text'],'newest.txt'));
 releasePrefix(bytes.slice(0,4));await vi.waitFor(()=>expect(open).toHaveBeenCalledTimes(3));
 await new Promise(r=>setTimeout(r,10));expect(open).toHaveBeenCalledTimes(3);expect(open.mock.calls[2][0].name).toBe('newest.txt');expect(fullRead).not.toHaveBeenCalled();
});
it('clearing the recent list invalidates an already pending recent-file open',async()=>{
 const root=document.body.appendChild(document.createElement('main')),open=vi.fn();
 vi.mocked(listRecent).mockResolvedValueOnce([{id:'doc:old.docx',name:'old.docx',target:'dokumenty',size:3,ts:0}]);
 let finish!:(f:File|null)=>void;
 vi.mocked(getRecent).mockReturnValueOnce(new Promise(r=>finish=r));
 mountLauncher(root,open);await Promise.resolve();
 root.querySelector<HTMLButtonElement>('.ritem')!.click();
 root.querySelector<HTMLButtonElement>('#rclear')!.click();
 finish(new File(['old'],'old.docx'));await Promise.resolve();
 expect(removeRecent).toHaveBeenCalledOnce();expect(open).not.toHaveBeenCalled();
 expect(root.querySelector('#recent')?.hasAttribute('hidden')).toBe(true);
});
it('registers new desktop file events before initial file resolves and serializes navigation',async()=>{
 type Incoming={name:string;data:Uint8Array};
 let resolveInitial!:(f:Incoming)=>void, receive!:(f:Incoming)=>void, releaseFirst!:()=>void;
 const initialFile=vi.fn(()=>new Promise<Incoming>(r=>resolveInitial=r));
 vi.stubGlobal('paker',{initialFile,onOpen:(cb:(f:Incoming)=>void)=>{receive=cb;}});
 const open=vi.fn(async (f:File)=>{
   if(f.name==='first.docx')await new Promise<void>(r=>releaseFirst=r);
 });
 const pending=initNativeOpen(open);
 expect(receive).toBeTypeOf('function');await Promise.resolve();
 receive({name:'second.xlsx',data:new Uint8Array([2])});
 resolveInitial({name:'first.docx',data:new Uint8Array([1])});
 await vi.waitFor(()=>expect(open).toHaveBeenCalledOnce());
 expect(open.mock.calls[0][0].name).toBe('first.docx');releaseFirst();
 await vi.waitFor(()=>expect(open).toHaveBeenCalledTimes(2));
 expect(open.mock.calls[1][0].name).toBe('second.xlsx');await pending;
});
it('rejects native path components rather than writing outside the intended leaf name',async()=>{
 vi.stubGlobal('Capacitor',{isNativePlatform:()=>true});
 for(const name of ['../test.docx','folder/test.docx','..\\test.docx','a\u0000.txt']){
   await expect(shareNative(name,new Blob(['x']))).rejects.toThrow('Nieprawidłowa nazwa');
   await expect(download(name,'x','text/plain')).rejects.toThrow('Nieprawidłowa nazwa');
 }
 expect(mocks.write).not.toHaveBeenCalled();
});
it('removes native save share prompts when leaving and cannot share their old file',async()=>{
 vi.stubGlobal('Capacitor',{isNativePlatform:()=>true});
 mocks.write.mockResolvedValue({uri:'file:///test.docx'});
 const saves=documentSaves();
 expect(await saves.writer(true)('Test.docx','content','text/plain')).toBe(true);
 expect(mocks.write).toHaveBeenCalledWith(expect.objectContaining({path:'Office by Paker/Test.docx'}));
 const btn=document.querySelector<HTMLButtonElement>('.savedbar button')!;
 expect(btn.isConnected).toBe(true);
 window.dispatchEvent(new Event('paker:leave'));
 expect(document.querySelector('.savedbar')).toBeNull();
 btn.click();await Promise.resolve();expect(mocks.share).not.toHaveBeenCalled();
});
it('settles an aborted data URL read instead of leaving save waiting indefinitely',async()=>{
 class AbortedReader {
   onabort:(()=>void)|null=null; onload:(()=>void)|null=null; onerror:(()=>void)|null=null;
   readAsDataURL(){queueMicrotask(()=>this.onabort?.());}
 }
 vi.stubGlobal('FileReader',AbortedReader);
 await expect(readAsDataUrl(new Blob(['x']))).rejects.toHaveProperty('name','AbortError');
});
it('does not silently replace the first attachment with the last exported file',async()=>{
 await expect(captureDownload(async deliver=>{
   await deliver('one.txt','1','text/plain');
   await deliver('two.txt','2','text/plain');
 })).rejects.toThrow('więcej niż jeden');
 expect((await captureDownload(async deliver=>{await deliver('one.txt','1','text/plain');})).name).toBe('one.txt');
});
it('keeps composition confirmation from executing a menu search command',()=>{
 const root=document.body.appendChild(document.createElement('main')),toolbar=root.appendChild(document.createElement('div'));
 const run=vi.fn(); mountMenuBar(toolbar,[['Plik',[item('Zapisz',run)]]]);
 const q=root.querySelector<HTMLInputElement>('.menusearch')!;
 q.value='Zapisz';q.dispatchEvent(new InputEvent('input',{bubbles:true,isComposing:true}));
 expect(document.querySelector('.menu-hits')).toBeNull();
 q.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true}));
 q.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',isComposing:true,bubbles:true}));
 expect(run).not.toHaveBeenCalled();
 q.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));
 expect(run).toHaveBeenCalledOnce();
});
