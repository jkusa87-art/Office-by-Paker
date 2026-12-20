import { describe, expect, it, vi } from 'vitest';
import { documentGuard, exclusive } from '../src/navigation';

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
