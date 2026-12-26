import { describe, expect, it, vi } from 'vitest';
import { documentGuard, exclusive, draftQueue, closeSdkSettings } from '../src/navigation';

describe('bezpieczne opuszczanie edytora', () => {
  function fixture(dirty = true) {
    const root = document.createElement('main');
    const saveDraft = vi.fn(), discard = vi.fn(), prepare = vi.fn();
    const leave = documentGuard(root, { dirty: () => dirty, prepare, saveDraft, discard });
    const click = (action: string) => root.querySelector<HTMLButtonElement>('[data-action=' + action + ']')!.click();
    return { root, saveDraft, discard, prepare, leave, click };
  }
  it('czysty dokument opuszcza bez pytania', async () => {
    const f = fixture(false);
    expect(await f.leave()).toBe(true);
    expect(f.prepare).toHaveBeenCalledOnce();
    expect(f.root.children.length).toBe(0);
  });
  it('anulowanie nie usuwa dokumentu', async () => {
    const f = fixture(); const p = f.leave(); f.click('cancel');
    expect(await p).toBe(false); expect(f.saveDraft).not.toHaveBeenCalled(); expect(f.discard).not.toHaveBeenCalled();
  });
  it('zachowuje szkic przed wyjściem', async () => {
    const f = fixture(); const p = f.leave(); f.click('save');
    expect(await p).toBe(true); expect(f.saveDraft).toHaveBeenCalledOnce();
  });
  it('odrzuca tylko po wyraźnym wyborze', async () => {
    const f = fixture(); const p = f.leave(); f.click('discard');
    expect(await p).toBe(true); expect(f.discard).toHaveBeenCalledOnce();
  });
  it('błąd zapisu zostawia edytor otwarty i pozwala anulować', async () => {
    const f = fixture(); f.saveDraft.mockImplementation(() => { throw Error('quota'); });
    const p = f.leave(); f.click('save');
    expect(f.root.querySelector('[role=alert]')!.textContent).toContain('Nie udało');
    f.click('cancel'); expect(await p).toBe(false);
  });
  it('blokuje kolejne żądanie podczas zapisu lub dialogu', async () => {
    let finish!: () => void;
    const action = vi.fn(() => new Promise<void>(r => { finish = r; }));
    const run = exclusive(action);
    const p = run(); await run(); expect(action).toHaveBeenCalledOnce();
    finish(); await p;
  });
});

it('shares a pending leave decision, confines Tab and restores focus on Escape', async () => {
  const root = document.body.appendChild(document.createElement('main'));
  const input = root.appendChild(document.createElement('input'));
  input.focus();
  const prepare = vi.fn(), discard = vi.fn(), saveDraft = vi.fn();
  const leave = documentGuard(root, {prepare,dirty:()=>true,saveDraft,discard});
  const first = leave(), second = leave();
  expect(prepare).toHaveBeenCalledOnce();
  expect(root.querySelectorAll('.leave-dialog')).toHaveLength(1);
  const key = (key:string,shiftKey=false) => document.activeElement!.dispatchEvent(new KeyboardEvent('keydown',{key,shiftKey,bubbles:true}));
  key('Tab',true);
  expect(document.activeElement?.getAttribute('data-action')).toBe('save');
  key('Tab');
  expect(document.activeElement?.getAttribute('data-action')).toBe('cancel');
  key('Escape');
  expect(await Promise.all([first,second])).toEqual([false,false]);
  expect(document.activeElement).toBe(input);
  expect(discard).not.toHaveBeenCalled();
  expect(saveDraft).not.toHaveBeenCalled();
  root.remove();
});

it('saves continuously edited drafts, flushes hidden pages and never revives discarded work', () => {
  vi.useFakeTimers();
  try {
    const write = vi.fn(), warn = vi.fn();
    const q = draftQueue(write,1500,warn);
    for(let i=0;i<10;i++) { q.schedule(); vi.advanceTimersByTime(1000); }
    expect(write).toHaveBeenCalledOnce();
    q.schedule(); window.dispatchEvent(new Event('pagehide'));
    expect(write).toHaveBeenCalledTimes(2);
    q.schedule(); q.cancel(); window.dispatchEvent(new Event('pagehide'));
    q.schedule(); window.dispatchEvent(new Event('paker:leave'));
    vi.advanceTimersByTime(11000); window.dispatchEvent(new Event('pagehide'));
    expect(write).toHaveBeenCalledTimes(2);
    expect(warn).not.toHaveBeenCalled();
  } finally { vi.useRealTimers(); }
});

it('warns once per storage failure and retries when the page is visible', () => {
  const write = vi.fn().mockImplementationOnce(()=>{throw Error('quota');}).mockImplementationOnce(()=>{throw Error('quota');});
  const warn = vi.fn();
  const q = draftQueue(write,1500,warn);
  q.schedule(); q.flush(); q.flush();
  expect(warn).toHaveBeenCalledOnce();
  document.dispatchEvent(new Event('visibilitychange'));
  expect(write).toHaveBeenCalledTimes(3);
  q.flush(); expect(write).toHaveBeenCalledTimes(3);
  window.dispatchEvent(new Event('paker:leave'));
});

it('does not reopen the soft keyboard when cancelling on touch devices', async () => {
  const root = document.body.appendChild(document.createElement('main'));
  const input = root.appendChild(document.createElement('input'));
  vi.stubGlobal('navigator', {maxTouchPoints: 1});
  try {
    input.focus();
    const leave = documentGuard(root, {dirty:()=>true,saveDraft:vi.fn(),discard:vi.fn()});
    const result = leave();
    root.querySelector<HTMLButtonElement>('[data-action=cancel]')!.click();
    expect(await result).toBe(false);
    expect(document.activeElement).not.toBe(input);
    const retry = leave();
    root.querySelector<HTMLButtonElement>('[data-action=save]')!.click();
    expect(await retry).toBe(true);
  } finally { vi.unstubAllGlobals(); root.remove(); }
});

it('Android Back dismisses the appearance settings before any unsaved-document guard',()=>{
  const root=document.createElement('main');
  root.innerHTML='<div id="editor">Niezapisany dokument</div><div class="modal-bg"><button>Leave</button></div><div id="paker-set"><button class="ps-x">Close</button></div>';
  const leave=vi.fn();root.querySelector('.modal-bg button')!.addEventListener('click',leave);
  const close=vi.fn(()=>root.querySelector('#paker-set')!.remove());
  root.querySelector('.ps-x')!.addEventListener('click',close);
  expect(closeSdkSettings(root)).toBe(true);
  expect(close).toHaveBeenCalledOnce();expect(leave).not.toHaveBeenCalled();
  expect(root.querySelector('#editor')!.textContent).toBe('Niezapisany dokument');
  expect(closeSdkSettings(root)).toBe(false);
});
