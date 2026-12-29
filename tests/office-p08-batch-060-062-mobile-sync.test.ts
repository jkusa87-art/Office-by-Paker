// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { mountMobile } from '../src/mobile';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave')); document.body.replaceChildren(); vi.restoreAllMocks();vi.unstubAllGlobals();});
const tick=()=>new Promise<void>(resolve=>queueMicrotask(resolve));
function setup() {
  const root=document.createElement('main');
  root.innerHTML='<div class="writer"><div class="topbar"><button id="undo" disabled>Cofnij</button><button id="redo">Ponów</button></div><div class="toolbar"><select id="font"><option value="A">A</option></select><button id="bold" disabled>B</button></div></div>';
  document.body.append(root);
  mountMobile(root,{bar:[{select:'font',title:'Czcionka'},{id:'bold',label:'B',title:'Pogrubienie'}],insert:[],more:[],save:()=>{}});
  return root;
}
it('mirrors added custom select options, selected value and disabled state on mobile',async()=>{
  const root=setup();
  const original=root.querySelector<HTMLSelectElement>('#font')!, mobile=root.querySelector<HTMLSelectElement>('.m-select')!;
  const option=document.createElement('option');option.value='Custom';option.textContent='Custom';original.append(option);original.value='Custom';original.disabled=true;
  await tick();
  expect(Array.from(mobile.options).map(o=>o.value)).toEqual(['A','Custom']);
  expect(mobile.value).toBe('Custom');expect(mobile.disabled).toBe(true);
  original.disabled=false;original.value='A';original.dispatchEvent(new Event('change'));
  expect(mobile.disabled).toBe(false);expect(mobile.value).toBe('A');
});
it('mirrors disabled state of undo and formatting commands without invoking blocked actions',async()=>{
  const root=setup(), bold=root.querySelector<HTMLButtonElement>('#bold')!,undo=root.querySelector<HTMLButtonElement>('#undo')!;
  const mobileBold=root.querySelector<HTMLButtonElement>('.m-bar button[title=Pogrubienie]')!,mobileUndo=root.querySelector<HTMLButtonElement>('.m-actions button[title=Cofnij]')!;
  const click=vi.fn();undo.addEventListener('click',click);
  expect(mobileBold.disabled).toBe(true);expect(mobileUndo.disabled).toBe(true);
  mobileUndo.click();expect(click).not.toHaveBeenCalled();
  bold.disabled=false;undo.disabled=false;await tick();
  expect(mobileBold.disabled).toBe(false);expect(mobileUndo.disabled).toBe(false);
  mobileUndo.click();expect(click).toHaveBeenCalledOnce();
});
it('removes mobile resize and selection subscriptions on leaving an editor',()=>{
  const mq={matches:true,addEventListener:vi.fn(),removeEventListener:vi.fn()};
  vi.stubGlobal('matchMedia',vi.fn(()=>mq));
  const remove=vi.spyOn(document,'removeEventListener');
  setup();
  const listener=mq.addEventListener.mock.calls.find(c=>c[0]==='change')?.[1];
  expect(listener).toBeTypeOf('function');
  window.dispatchEvent(new Event('paker:leave'));
  expect(mq.removeEventListener).toHaveBeenCalledWith('change',listener);
  expect(remove).toHaveBeenCalledWith('selectionchange',expect.any(Function));
});