// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { mountLauncher } from '../src/launcher';
import { listRecent, removeRecent } from '../src/recent';
import { resolveNativeFile } from '../src/native';
import { mountShare } from '../src/share';
import { mountMobile } from '../src/mobile';
import { mountSaveMenu } from '../src/menubar';

vi.mock('../src/recent',()=>({listRecent:vi.fn().mockResolvedValue([]),getRecent:vi.fn(),removeRecent:vi.fn()}));
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.clearAllMocks();vi.unstubAllGlobals();});
it('shows old recent items and an actionable error if clearing IndexedDB fails, with retry',async()=>{
 vi.mocked(listRecent).mockResolvedValueOnce([{id:'doc:a',name:'a.docx',size:1,ts:0,target:'dokumenty'}]);
 vi.mocked(removeRecent).mockResolvedValueOnce(false).mockResolvedValueOnce(true);
 const root=document.body.appendChild(document.createElement('main'));mountLauncher(root,vi.fn());await Promise.resolve();
 const clear=root.querySelector<HTMLButtonElement>('#rclear')!;
 clear.click();await Promise.resolve();
 expect(root.querySelector('#recent')?.hasAttribute('hidden')).toBe(false);expect(root.querySelector('.ritem')).not.toBeNull();
 expect(root.querySelector('#msg')?.textContent).toContain('Nie udało się wyczyścić');
 clear.click();await Promise.resolve();expect(root.querySelector('#recent')?.hasAttribute('hidden')).toBe(true);expect(root.querySelector('.ritem')).toBeNull();
 expect(root.querySelector('#msg')?.textContent).toBe('');
});
it('clears the file chooser value before dispatch so the same file can be selected again',async()=>{
 const root=document.body.appendChild(document.createElement('main')),open=vi.fn();mountLauncher(root,open);
 const input=root.querySelector<HTMLInputElement>('#fileinput')!,f=new File(['test'],'file.txt');
 Object.defineProperty(input,'files',{value:[f]});
 let value='C:\\fakepath\\file.txt';Object.defineProperty(input,'value',{get:()=>value,set:v=>value=v});
 input.dispatchEvent(new Event('change',{bubbles:true}));expect(value).toBe('');
 await vi.waitFor(()=>expect(open).toHaveBeenCalledWith(f,'dokumenty'));
 expect(open).toHaveBeenCalledTimes(1);
 value='C:\\fakepath\\file.txt';input.dispatchEvent(new Event('change',{bubbles:true}));expect(value).toBe('');
 await vi.waitFor(()=>expect(open).toHaveBeenCalledTimes(2));expect(open).toHaveBeenNthCalledWith(2,f,'dokumenty');
});
it('uses actual OOXML/ODF format when a native file was mislabeled with a different supported suffix',async()=>{
 const zip=new JSZip();zip.file('word/document.xml','<document/>');const buf=await zip.generateAsync({type:'arraybuffer'});
 expect((await resolveNativeFile('wrong.xlsx',buf))?.file.name).toBe('wrong.docx');
 expect((await resolveNativeFile('wrong.xlsx',buf))?.target).toBe('dokumenty');
 expect((await resolveNativeFile('correct.DOCM',buf))?.file.name).toBe('correct.DOCM');
 const ods=new JSZip();ods.file('mimetype','application/vnd.oasis.opendocument.spreadsheet');
 expect((await resolveNativeFile('wrong.xlsx',await ods.generateAsync({type:'arraybuffer'})))?.file.name).toBe('wrong.ods');
});
it('only offers enabled export formats and refuses one disabled while the share dialog is open',async()=>{
 const root=document.body.appendChild(document.createElement('main'));
 root.innerHTML='<div><button id="save"></button><div id="savemenu"><button data-fmt="docx">Word</button><button data-fmt="odt" disabled>ODT</button><button>No format</button></div></div>';
 const prepare=vi.fn();mountShare(root,()=>{throw Error('unexpected');},prepare);
 root.querySelector<HTMLButtonElement>('#share')!.click();
 const sel=document.querySelector<HTMLSelectElement>('.sharedlg select')!;expect(Array.from(sel.options).map(o=>o.value)).toEqual(['docx']);
 root.querySelector<HTMLButtonElement>('[data-fmt=docx]')!.disabled=true;
 document.querySelector<HTMLButtonElement>('[data-t=gmail]')!.click();
 await vi.waitFor(()=>expect(document.querySelector('.share-note')?.textContent).toContain('nie jest obecnie dostępny'));
 expect(prepare).not.toHaveBeenCalled();
});
it('mobile clones cannot reset a now-disabled or removed source option before observer synchronization',()=>{
 const root=document.body.appendChild(document.createElement('main'));
 root.innerHTML='<div class="writer"><div class="topbar"><button id="undo"></button><button id="redo"></button></div><div class="toolbar"><select id="font"><option>A</option><option>B</option></select></div></div>';
 mountMobile(root,{bar:[{select:'font',title:'Font'}],insert:[],more:[],save:()=>{}});
 const src=root.querySelector<HTMLSelectElement>('#font')!,clone=root.querySelector<HTMLSelectElement>('.m-select')!,change=vi.fn();src.addEventListener('change',change);
 src.disabled=true;clone.value='B';clone.dispatchEvent(new Event('change',{bubbles:true}));expect(src.value).toBe('A');expect(clone.value).toBe('A');expect(change).not.toHaveBeenCalled();
 src.disabled=false;src.options[1].remove();clone.value='B';clone.dispatchEvent(new Event('change',{bubbles:true}));expect(src.value).toBe('A');expect(change).not.toHaveBeenCalled();
});
it('save dropdown restores keyboard focus when closed but does not steal focus from a command dialog',()=>{
 const root=document.body.appendChild(document.createElement('main'));root.innerHTML='<div><button id="trigger">Save</button><div id="menu"><button>DOCX</button></div></div><input id="next">';
 const trigger=root.querySelector<HTMLButtonElement>('#trigger')!,menu=root.querySelector<HTMLElement>('#menu')!,command=menu.querySelector('button')!,next=root.querySelector<HTMLInputElement>('#next')!;
 mountSaveMenu(trigger,menu);const open=()=>{trigger.focus();trigger.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowDown',bubbles:true,cancelable:true}));expect(document.activeElement).toBe(command);};
 open();command.click();expect(document.activeElement).toBe(trigger);expect(menu.classList.contains('open')).toBe(false);
 open();command.addEventListener('click',()=>next.focus(),{once:true});command.click();expect(document.activeElement).toBe(next);
});
