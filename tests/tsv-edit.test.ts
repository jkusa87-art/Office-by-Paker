import { afterEach, expect, it, vi } from 'vitest';
import { mountLauncher } from '../src/launcher';
import { mountSheets } from '../src/sheets/sheetapp';
import { parseSeparated } from '../src/io/delimited';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  localStorage.removeItem('obp.sheets.draft.v1');
  vi.restoreAllMocks(); vi.unstubAllGlobals();
});

it('opens TSV files from the package launcher instead of rejecting them', async () => {
  const root=document.body.appendChild(document.createElement('main'));
  const open=vi.fn();
  mountLauncher(root,open);
  const input=root.querySelector<HTMLInputElement>('#fileinput')!;
  expect(input.accept.split(',')).toContain('.tsv');
  const file=new File(['A\tB'],'dane.tsv');
  Object.defineProperty(input,'files',{value:[file]});
  input.dispatchEvent(new Event('change'));
  await vi.waitFor(()=>expect(open).toHaveBeenCalledWith(file,'tabele'));
  expect(open).toHaveBeenCalledTimes(1);
});

it('edits TSV and saves it with tabs and its original extension through the desktop bridge', async () => {
  vi.stubGlobal('matchMedia', () => ({ matches:false, addEventListener(){}, removeEventListener(){} }));
  const saveDocument=vi.fn(async (_name:string,_bytes:Uint8Array,_session?:string,_reuse?:boolean)=>true);
  vi.stubGlobal('paker',{saveDocument});
  const root=document.body.appendChild(document.createElement('main'));
  const file=new File(['Towar\tCena\r\nA\t10,50'],'dane.tsv');
  await mountSheets(root,file);
  const fx=root.querySelector<HTMLInputElement>('#fx')!;
  expect(fx.value).toBe('Towar');
  fx.focus(); fx.value='Produkt'; fx.dispatchEvent(new Event('input'));
  fx.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
  expect(root.querySelector('#savemenu [data-fmt=tsv]')).not.toBeNull();
  root.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key:'s',ctrlKey:true,bubbles:true,cancelable:true}));
  await vi.waitFor(()=>expect(saveDocument).toHaveBeenCalledOnce());
  const [name,bytes,,reuse]=saveDocument.mock.calls[0];
  expect(name).toBe('dane.tsv');
  expect(reuse).toBe(true);
  expect(parseSeparated(new TextDecoder().decode(bytes).replace(/^\ufeff/,''),'\t')).toEqual([['Produkt','Cena'],['A','10,5']]);
  await vi.waitFor(()=>expect(JSON.parse(localStorage.getItem('obp.sheets.draft.v1')!).fmt).toBe('tsv'));
});
