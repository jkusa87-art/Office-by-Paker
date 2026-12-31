// @vitest-environment jsdom
import {it,expect,vi} from 'vitest';
import {readMaybeEncrypted} from '../src/io/unlock';
it('P19-044 skips a superseded file and refuses partial bytes before detecting file format',async()=>{
 const root=document.createElement('main');
 const file=new File(['abc'],'test.docx');
 const read=vi.fn(async()=>new Uint8Array([1]).buffer);
 Object.defineProperty(file,'arrayBuffer',{value:read});
 expect(await readMaybeEncrypted(root,file,()=>false)).toBeNull();expect(read).not.toHaveBeenCalled();
 await expect(readMaybeEncrypted(root,file)).rejects.toThrow('Niekompletny odczyt pliku');
 expect(read).toHaveBeenCalledOnce();
 const good=new File(['abc'],'test.docx');
 expect(new Uint8Array((await readMaybeEncrypted(root,good))!)).toEqual(new Uint8Array([97,98,99]));
});