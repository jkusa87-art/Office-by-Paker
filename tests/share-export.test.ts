import { afterEach, expect, it, vi } from 'vitest';
import { captureDownload, download } from '../src/ui';
import { mountShare } from '../src/share';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

function open(prepare: Parameters<typeof mountShare>[2]) {
  const root = document.body.appendChild(document.createElement('main'));
  root.innerHTML = '<div><button id="save"></button><div id="savemenu"><button data-fmt="docx">Word</button></div></div>';
  mountShare(root, () => { throw Error('unexpected print'); }, prepare);
  root.querySelector<HTMLButtonElement>('#share')!.click();
  return {
    send: document.querySelector<HTMLButtonElement>('[data-t=gmail]')!,
    close: document.querySelector<HTMLButtonElement>('[data-t=close]')!,
    select: document.querySelector('select')!,
    status: document.querySelector('.share-note')!,
  };
}

it('keeps concurrent captures independent of normal downloads and 30-second delays', async () => {
  vi.useFakeTimers();
  const click = vi.spyOn(HTMLAnchorElement.prototype,'click').mockImplementation(()=>{});
  const revoke = vi.fn();
  vi.stubGlobal('URL', { createObjectURL: ()=>'blob:sample', revokeObjectURL:revoke });
  const slow = captureDownload(async deliver => {
    await new Promise(resolve => setTimeout(resolve, 31000));
    await deliver('slow.odt','abc','text/plain');
  });
  const fast = captureDownload(async deliver => { await deliver('fast.csv','42','text/csv'); });
  expect(await download('normal.txt','normal','text/plain')).toBe(true);
  expect((await fast).name).toBe('fast.csv');
  await vi.advanceTimersByTimeAsync(31000);
  expect((await slow).name).toBe('slow.odt');
  expect(click).toHaveBeenCalledOnce();
  expect(revoke).toHaveBeenCalledOnce();
});

it('reports missing exports and propagates actual export errors', async () => {
  await expect(captureDownload(async () => {})).rejects.toThrow('przygotować');
  await expect(captureDownload(async () => { throw Error('format'); })).rejects.toThrow('format');
});

it('releases temporary resources when clicking a download throws', async () => {
  vi.useFakeTimers();
  const revoke = vi.fn();
  vi.stubGlobal('URL', { createObjectURL: ()=>'blob:failed', revokeObjectURL:revoke });
  vi.spyOn(HTMLAnchorElement.prototype,'click').mockImplementation(()=>{throw Error('blocked');});
  await expect(download('x.txt','abc','text/plain')).rejects.toThrow('blocked');
  expect(document.querySelector('a')).toBeNull();
  vi.advanceTimersByTime(5000);
  expect(revoke).toHaveBeenCalledWith('blob:failed');
});

it('ignores double clicks and cancels pending share after closing dialog', async () => {
  const share = vi.fn();
  vi.stubGlobal('navigator',{canShare:()=>true,share});
  let release!: () => void;
  const wait = new Promise<void>(r=>release=r);
  const prepare = vi.fn<Parameters<typeof mountShare>[2]>(async (_, deliver) => {
    await wait;
    await deliver('a.docx','abc','text/plain');
  });
  const dialog = open(prepare);
  dialog.send.click(); dialog.send.click();
  expect(prepare).toHaveBeenCalledOnce();
  expect(dialog.select.disabled).toBe(true);
  dialog.close.click();
  release();
  await new Promise(resolve=>setTimeout(resolve,0));
  expect(share).not.toHaveBeenCalled();
});

it('allows retry after failure and clears status after cancellation', async () => {
  const share = vi.fn().mockRejectedValue(new DOMException('cancel','AbortError'));
  vi.stubGlobal('navigator',{canShare:()=>true,share});
  let attempt = 0;
  const dialog = open(async (fmt, deliver) => {
    if (!attempt++) throw Error('format');
    await deliver('a.'+fmt,'abc','text/plain');
  });
  dialog.send.click();
  await vi.waitFor(()=>expect(dialog.status.textContent).toContain('format'));
  expect(dialog.select.disabled).toBe(false);
  dialog.send.click();
  await vi.waitFor(()=>expect(dialog.status.textContent).toBe(''));
  expect(share).toHaveBeenCalledOnce();
});
