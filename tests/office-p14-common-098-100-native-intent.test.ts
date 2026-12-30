// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { initNativeOpen, resolveNativeFile } from '../src/native';
const mock=vi.hoisted(()=>({getLaunchUrl:vi.fn(),addListener:vi.fn(),readFile:vi.fn()}));
vi.mock('@capacitor/app',()=>({App:{getLaunchUrl:mock.getLaunchUrl,addListener:mock.addListener}}));
vi.mock('@capacitor/filesystem',()=>({Filesystem:{readFile:mock.readFile}}));
afterEach(()=>{vi.clearAllMocks();vi.unstubAllGlobals();});
it('P14-098 only local document intent URIs reach Android filesystem',async()=>{
 vi.stubGlobal('Capacitor',{isNativePlatform:()=>true});mock.getLaunchUrl.mockResolvedValue({url:'https://example.invalid/a.docx'});let receive!:(x:{url:string})=>void;mock.addListener.mockImplementation(async(n,cb)=>{receive=cb;return {remove:async()=>{}}});
 mock.readFile.mockResolvedValue({data:new Blob(['ok'])});const open=vi.fn();await initNativeOpen(open);expect(mock.readFile).not.toHaveBeenCalled();
 receive({url:'paker://test'});receive({url:'content://provider/document/raport.txt'});
 await vi.waitFor(()=>expect(open).toHaveBeenCalledOnce());expect(mock.readFile).toHaveBeenCalledExactlyOnceWith({path:'content://provider/document/raport.txt'});expect(open.mock.calls[0][0].name).toBe('raport.txt');
});
it('P14-099 resolved native file strips path portions and control characters without changing bytes',async()=>{
 const bytes=new TextEncoder().encode('abc').buffer;
 const o=await resolveNativeFile('primary:Download/notes\\a\u0000.txt',bytes);expect(o?.file.name).toBe('a_.txt');expect(new Uint8Array(await o!.file.arrayBuffer())).toEqual(new Uint8Array(bytes));
});
it('P14-100 native resolver assigns detected office and known text MIME types',async()=>{
 const zip=new JSZip();zip.file('word/document.xml','<document/>');const buf=await zip.generateAsync({type:'arraybuffer'});
 expect((await resolveNativeFile('bad.xlsx',buf))?.file.type).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
 expect((await resolveNativeFile('a.DOCM',buf))?.file.type).toBe('application/vnd.ms-word.document.macroenabled.12');
 expect((await resolveNativeFile('a.tsv',new TextEncoder().encode('a\tb').buffer))?.file.type).toBe('text/tab-separated-values');
});
