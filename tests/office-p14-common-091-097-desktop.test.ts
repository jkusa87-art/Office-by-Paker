// @vitest-environment node
import { afterEach, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { EventEmitter } from 'node:events';
import { runInNewContext } from 'node:vm';
import { createRequire } from 'node:module';

const realRequire=createRequire(import.meta.url);
const code=fs.readFileSync('desktop/main.js','utf8');
const roots:string[]=[];
afterEach(()=>{for(const root of roots.splice(0))fs.rmSync(root,{recursive:true,force:true});});
function temp(){const root=fs.mkdtempSync(path.join(os.tmpdir(),'office-p10-'));roots.push(root);return root;}
function fixture(root:string,initial:string[]=[],platform='linux',fsMock:unknown=fs){
 const handlers=new Map<string,(...args:any[])=>any>(),app=new EventEmitter() as any,ipcMain=new EventEmitter() as any;
 ipcMain.handle=(name:string,handler:(...args:any[])=>any)=>handlers.set(name,handler);
 app.requestSingleInstanceLock=()=>true;app.quit=vi.fn();app.whenReady=()=>Promise.resolve();app.getPath=()=>root;app.getApplicationNameForProtocol=()=>false;
 const wc=new EventEmitter() as any;wc.session={setSpellCheckerLanguages:vi.fn()};
 wc.setWindowOpenHandler=vi.fn();wc.send=vi.fn();wc.isDestroyed=()=>false;wc.getPrintersAsync=vi.fn().mockResolvedValue([{name:'Printer'}]);wc.printToPDF=vi.fn().mockResolvedValue(Buffer.from('%PDF-test'));
 const window={webContents:wc,loadFile:vi.fn(),isDestroyed:()=>false,isMinimized:()=>false,focus:vi.fn(),restore:vi.fn(),close:vi.fn()};
 const dialog={showSaveDialog:vi.fn(),showErrorBox:vi.fn(),showMessageBoxSync:vi.fn()};
 const shell={openExternal:vi.fn(),showItemInFolder:vi.fn()};
 const spawn=vi.fn();
 const electron={app,BrowserWindow:class {constructor(){return window;}},Menu:{setApplicationMenu:vi.fn()},shell,ipcMain,dialog};
 const require=(name:string)=>name==='electron'?electron:name==='./starsze.js'?{}:name==='./wznowienie.js'?()=>{}:name==='fs'?fsMock:name==='child_process'?{execFile:vi.fn(),spawn}:realRequire(name);
 runInNewContext(code,{require,Buffer,Uint8Array,console,process:{argv:['office',...initial],platform,versions:{electron:'45'},env:{}},__dirname:root,setImmediate});
 const call=async(name:string,...args:any[])=>handlers.get(name)!({sender:wc},...args);
 return {app,wc,dialog,shell,spawn,call,handlers,ready:()=>Promise.resolve()};
}
const tick=()=>new Promise<void>(r=>setImmediate(r));
it('P14-091 queues all supported startup and second-instance paths in order',async()=>{
 const root=temp(),files=['one.docx','two.xlsx','three.pptx','four.odt'].map(n=>path.join(root,n));for(const p of files)fs.writeFileSync(p,'data');
 const f=fixture(root,files.slice(0,2));await f.ready();f.app.emit('second-instance',{},['office',...files.slice(2)]);
 expect((await f.call('initial-file')).name).toBe('one.docx');await tick();expect(f.wc.send.mock.calls.map((c:[string,{name:string}])=>c[1].name)).toEqual(['two.xlsx','three.pptx','four.odt']);expect(await f.call('initial-file')).toBeNull();
});
it('P14-092 checks queued file is still regular before reading it',async()=>{
 const root=temp(),file=path.join(root,'swap.docx');fs.writeFileSync(file,'data');const read=vi.fn(fs.readFileSync),f=fixture(root,[file],'linux',{...fs,readFileSync:read});await f.ready();fs.unlinkSync(file);fs.mkdirSync(file);
 expect(await f.call('initial-file')).toBeNull();expect(read).not.toHaveBeenCalled();expect(f.dialog.showErrorBox).toHaveBeenCalledWith('Office by Paker',expect.stringContaining('swap.docx'));
});
it('P14-093 only the app entry may navigate inside the privileged window',async()=>{
 const root=temp(),f=fixture(root);await f.ready();const url=(p:string)=>realRequire('node:url').pathToFileURL(p).href;
 const trusted={preventDefault:vi.fn()};f.wc.emit('will-navigate',trusted,url(path.join(root,'app','index.html'))+'#/tabele');expect(trusted.preventDefault).not.toHaveBeenCalled();
 const arbitrary={preventDefault:vi.fn()};f.wc.emit('will-navigate',arbitrary,url(path.join(root,'foreign.html')));expect(arbitrary.preventDefault).toHaveBeenCalledOnce();expect(f.shell.openExternal).not.toHaveBeenCalled();
 const web={preventDefault:vi.fn()};f.wc.emit('will-navigate',web,'https://pakersoft.com/');expect(web.preventDefault).toHaveBeenCalledOnce();expect(f.shell.openExternal).toHaveBeenCalledWith('https://pakersoft.com/');
});
it('P14-094 foreign sender cannot trigger print-related IPC',async()=>{
 const f=fixture(temp(),[],'win32');await f.ready();const bad={sender:{}};
 await expect(f.handlers.get('printers')!(bad)).rejects.toThrow('Nieprawidłowe');await expect(f.handlers.get('printer-props')!(bad,'Printer')).resolves.toBe(false);await expect(f.handlers.get('print')!(bad,{})).resolves.toMatchObject({ok:false});expect(()=>f.handlers.get('pdf')!(bad,{})).toThrow('Nieprawidłowe');
 expect(f.wc.getPrintersAsync).not.toHaveBeenCalled();expect(f.wc.printToPDF).not.toHaveBeenCalled();expect(f.spawn).not.toHaveBeenCalled();
});
it('P14-095 uppercase extension saves and subsequent lowercase name can reuse exact path',async()=>{
 const root=temp(),f=fixture(root);await f.ready();const dest=path.join(root,'RAPORT.DOCX');f.dialog.showSaveDialog.mockResolvedValue({filePath:dest});
 expect(await f.call('save-document','RAPORT.DOCX',new Uint8Array([1]),'session',true)).toBe(true);expect(fs.readFileSync(dest)).toEqual(Buffer.from([1]));
 expect(await f.call('save-document','raport.docx',new Uint8Array([2]),'session',true)).toBe(true);expect(f.dialog.showSaveDialog).toHaveBeenCalledOnce();expect(fs.readFileSync(dest)).toEqual(Buffer.from([2]));
});
it('P14-096 document save sanitizes reserved Windows leaf, control chars, and rejects non-string name',async()=>{
 const root=temp(),f=fixture(root,[],'win32');await f.ready();f.dialog.showSaveDialog.mockResolvedValue({canceled:true});
 expect(await f.call('save-document','CON.docx',new Uint8Array([1]))).toBe(false);expect(path.basename(f.dialog.showSaveDialog.mock.calls[0][1].defaultPath)).toBe('_CON.docx');
 expect(await f.call('save-document','a\u0000.docx',new Uint8Array([1]))).toBe(false);expect(path.basename(f.dialog.showSaveDialog.mock.calls[1][1].defaultPath)).toBe('a_.docx');
 expect(await f.call('save-document',{name:'test.docx'},new Uint8Array([1]))).toBe(false);expect(f.dialog.showSaveDialog).toHaveBeenCalledTimes(2);
});
it('P14-097 PDF and document writes share one dialog lock, release it after cancellation',async()=>{
 const root=temp(),f=fixture(root);await f.ready();let finish!:(r:unknown)=>void;
 f.dialog.showSaveDialog.mockImplementationOnce(()=>new Promise(r=>finish=r));
 const pending=f.call('save-pdf','report.pdf',true);expect(await f.call('save-document','report.docx',new Uint8Array([1]))).toBe(false);expect(f.dialog.showSaveDialog).toHaveBeenCalledOnce();finish({canceled:true});expect(await pending).toBe(false);
 f.dialog.showSaveDialog.mockResolvedValueOnce({filePath:path.join(root,'report.docx')});expect(await f.call('save-document','report.docx',new Uint8Array([2]))).toBe(true);
});
