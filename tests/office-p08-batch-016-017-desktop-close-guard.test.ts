// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { documentGuard } from '../src/navigation';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  vi.unstubAllGlobals();
});

function fixture(saveFile: () => Promise<unknown>) {
  let callback: ((discard?: boolean) => Promise<boolean>) | null = null;
  const discard = vi.fn(), discardFile = vi.fn();
  vi.stubGlobal('paker', {onSaveBeforeClose: (cb: typeof callback) => { callback = cb; }});
  documentGuard(document.createElement('main'), {
    dirty: () => false, saveFile, discardFile, discard, saveDraft: vi.fn(),
  });
  const close = callback as unknown as (discard?: boolean) => Promise<boolean>;
  return { close, discard, discardFile };
}

it('P08-016 refuses a stale desktop close callback after leaving the editor without saving', async () => {
  const save = vi.fn().mockResolvedValue(true);
  const f = fixture(save);
  window.dispatchEvent(new Event('paker:leave'));
  expect(await f.close()).toBe(false);
  expect(save).not.toHaveBeenCalled();
  expect(await f.close(true)).toBe(false);
  expect(f.discard).not.toHaveBeenCalled();
});

it('P08-017 serializes desktop close requests while a save is pending and permits retry', async () => {
  let resolve!: (value: boolean) => void;
  const save = vi.fn().mockImplementationOnce(() => new Promise<boolean>(r => { resolve = r; }))
    .mockResolvedValue(true);
  const f = fixture(save);
  const first = f.close();
  expect(await f.close()).toBe(false);
  expect(await f.close(true)).toBe(false);
  expect(f.discard).not.toHaveBeenCalled();
  expect(save).toHaveBeenCalledTimes(1);
  resolve(false);
  expect(await first).toBe(false);
  expect(await f.close()).toBe(true);
  expect(save).toHaveBeenCalledTimes(2);
});
