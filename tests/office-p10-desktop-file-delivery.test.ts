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
it('registers/unregisters all supported template and show formats in Windows Open With and accepts DOTM on launch',async()=>{
 const nsi=fs.readFileSync('desktop/installer/office.nsi','utf8');
 for(const [ext,icon] of [['dotx','docx'],['dotm','docx'],['xltx','xlsx'],['xltm','xlsx'],['potx','pptx'],['ppsx','pptx'],['ppsm','pptx']]){
  expect(nsi).toContain('!insertmacro OpenWith '+ext+' '+icon);expect(nsi).toContain('!insertmacro OpenWithDel '+ext);
 }
 const root=temp(),file=path.join(root,'model.dotm');fs.writeFileSync(file,'document');const f=fixture(root,[file]);await f.ready();
 expect((await f.call('initial-file')).name).toBe('model.dotm');
});
it('delivers startup and earlier second-instance file opens once and in order when the renderer is ready',async()=>{
 const root=temp(),first=path.join(root,'one.docx'),second=path.join(root,'two.xlsx'),third=path.join(root,'three.pptx');
 for(const f of [first,second,third])fs.writeFileSync(f,'content');
 const f=fixture(root,[first]);f.app.emit('second-instance',{},['office',second]);await f.ready();
 expect(f.wc.send).not.toHaveBeenCalled();expect((await f.call('initial-file')).name).toBe('one.docx');await tick();
 expect(f.wc.send).toHaveBeenNthCalledWith(1,'open-file',expect.objectContaining({name:'two.xlsx'}));
 f.app.emit('second-instance',{},['office',third]);expect(f.wc.send).toHaveBeenNthCalledWith(2,'open-file',expect.objectContaining({name:'three.pptx'}));
 expect(await f.call('initial-file')).toBeNull();f.wc.emit('did-start-loading');expect(await f.call('initial-file')).toBeNull();
});
it('rejects directories and handles a file that disappeared after startup without crashing',async()=>{
 const root=temp(),dir=path.join(root,'folder.docx'),file=path.join(root,'deleted.docx');fs.mkdirSync(dir);fs.writeFileSync(file,'data');
 const f=fixture(root,[dir,file]);fs.unlinkSync(file);await f.ready();expect(await f.call('initial-file')).toBeNull();
 expect(f.dialog.showErrorBox).toHaveBeenCalledWith('Office by Paker',expect.stringContaining('deleted.docx'));
});
it('share paths are unique and the original attachment remains unchanged',async()=>{
 const root=temp(),f=fixture(root);await f.ready();
 await f.call('share',{name:'Rápport.docx',data:new Uint8Array([1]),target:'folder'});
 await f.call('share',{name:'Rápport.docx',data:new Uint8Array([2]),target:'folder'});
 const [first,second]=f.shell.showItemInFolder.mock.calls.map(c=>c[0]);
 expect(first).not.toBe(second);expect(path.basename(first)).toBe('Rápport.docx');expect(fs.readFileSync(first)).toEqual(Buffer.from([1]));expect(fs.readFileSync(second)).toEqual(Buffer.from([2]));
});
it('share rejects foreign senders, nonbinary data and unknown targets without creating files',async()=>{
 const root=temp(),f=fixture(root);await f.ready();
 const payload={name:'a.docx',data:new Uint8Array([1]),target:'folder'};
 await expect(f.handlers.get('share')!({sender:{}},payload)).rejects.toThrow();
 await expect(f.call('share',{...payload,data:'not binary'})).rejects.toThrow();
 await expect(f.call('share',{...payload,target:'constructor'})).rejects.toThrow();
 expect(fs.readdirSync(root)).toEqual([]);
});
it('PDF replacement is atomic and cleans its temporary file on failed rename',async()=>{
 const root=temp(),p=path.join(root,'old.pdf');fs.writeFileSync(p,'previous');
 const fsMock={...fs,promises:{...fs.promises,rename:vi.fn().mockRejectedValue(Error('locked'))}};
 const f=fixture(root,[],'linux',fsMock);await f.ready();f.dialog.showSaveDialog.mockResolvedValue({filePath:p});
 await expect(f.call('save-pdf','old.pdf',true)).rejects.toThrow('locked');
 expect(fs.readFileSync(p,'utf8')).toBe('previous');expect(fs.readdirSync(root)).toEqual(['old.pdf']);
 const g=fixture(root);await g.ready();g.dialog.showSaveDialog.mockResolvedValue({filePath:p});
 expect(await g.call('save-pdf','old.pdf',false)).toBe(true);expect(fs.readFileSync(p,'utf8')).toBe('%PDF-test');
});
it('PDF save retains Unicode name and refuses a selected non-PDF extension',async()=>{
 const root=temp(),f=fixture(root);await f.ready();f.dialog.showSaveDialog.mockResolvedValue({filePath:path.join(root,'report.txt')});
 await expect(f.call('save-pdf','Überprüfung 文件.pdf',true)).rejects.toThrow('rozszerzenie');
 expect(f.dialog.showSaveDialog.mock.calls[0][1].defaultPath).toBe(path.join(root,'Überprüfung 文件.pdf'));expect(f.wc.printToPDF).not.toHaveBeenCalled();
});
it('printer preferences report process spawn failures and permit successful retry',async()=>{
 const root=temp(),f=fixture(root,[],'win32');await f.ready();
 const spawnChild=(event:string)=>{let c=new EventEmitter() as any;c.unref=vi.fn();queueMicrotask(()=>c.emit(event,event==='error'?Error('missing'):undefined));return c;};
 f.spawn.mockImplementationOnce(()=>spawnChild('error')).mockImplementationOnce(()=>spawnChild('spawn'));
 expect(await f.call('printer-props','Printer')).toBe(false);expect(await f.call('printer-props','Printer')).toBe(true);
});

