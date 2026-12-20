// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { defaultSettings, saveAiSettings, loadAiSettings } from '../src/ai/core';
import { listen, stopListening, speak } from '../src/speech';
import { mountAiPanel } from '../src/ai/panel';

describe('standard mowy i prywatności Office', () => {
  beforeEach(() => {
    saveAiSettings(defaultSettings());
    vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('visible');
  });
  afterEach(() => { stopListening(); vi.restoreAllMocks(); vi.unstubAllGlobals(); document.body.innerHTML = ''; });
  it('zwykła zgoda AI nie pozwala wysyłać audio; bez lokalnego STT nie nagrywa', async () => {
    saveAiSettings({ ...defaultSettings(), key: 'test', consent: true });
    const capture = vi.fn();
    vi.stubGlobal('SpeechRecognition', class {});
    vi.stubGlobal('webkitSpeechRecognition', undefined);
    vi.stubGlobal('navigator', { mediaDevices: { getUserMedia: capture } });
    await expect(listen()).rejects.toThrow('Brak lokalnego');
    expect(capture).not.toHaveBeenCalled();
  });
  it('zgoda audio jest sesyjna i znika bez zgody głównej', () => {
    saveAiSettings({ ...defaultSettings(), consent: true, audioConsent: true, key: 'k' });
    expect(loadAiSettings().audioConsent).toBe(true);
    expect(localStorage.getItem('obp.ai.v1')).not.toContain('audioConsent');
    saveAiSettings({ ...loadAiSettings(), consent: false });
    expect(loadAiSettings().audioConsent).toBe(false);
  });
  it('STT używa wyłącznie potwierdzonego trybu lokalnego i końcowej transkrypcji', async () => {
    let recognizer: any;
    class Recognition {
      static available = vi.fn(async () => 'available');
      processLocally = false; onresult: any; onend: any;
      constructor() { recognizer = this; }
      start() { this.onresult({ results: [{ isFinal: false, 0: { transcript: 'nie' } }, { isFinal: true, 0: { transcript: 'pomoc' } }] }); this.onend(); }
      abort() {}
    }
    vi.stubGlobal('SpeechRecognition', Recognition);
    expect(await listen()).toBe('pomoc'); expect(recognizer.processLocally).toBe(true);
    expect(Recognition.available).toHaveBeenCalledWith({ langs: ['pl-PL'], processLocally: true });
  });
  it('anulowanie unieważnia nawet oczekujące sprawdzanie lokalnego pakietu', async () => {
    let ready!: (v: string) => void; const start = vi.fn();
    class Recognition { static available = () => new Promise<string>(r => { ready = r; }); start = start; }
    vi.stubGlobal('SpeechRecognition', Recognition);
    const p = listen(); stopListening(); ready('available');
    await expect(p).rejects.toMatchObject({ name: 'AbortError' }); expect(start).not.toHaveBeenCalled();
  });
  it('TTS nie wybiera głosu sieciowego ani innego języka', async () => {
    const say = vi.fn();
    vi.stubGlobal('speechSynthesis', { getVoices: () => [{lang:'pl-PL',localService:false},{lang:'en-US',localService:true}], speak:say, cancel:vi.fn() });
    await speak('tekst'); expect(say).not.toHaveBeenCalled();
  });
  it('pomoc offline nie wysyła danych; kontekst i historia są jednorazowe', async () => {
    const fetcher = vi.fn(async () => new Response(JSON.stringify({choices:[{message:{content:'OK'}}]})));
    vi.stubGlobal('fetch', fetcher);
    saveAiSettings({...defaultSettings(), consent:true,key:'test'});
    const root = document.createElement('div'); document.body.append(root);
    const ctx = vi.fn(() => ({ selection:'TAJNE', document:'TAJNY DOKUMENT' }));
    const panel = mountAiPanel(root,{app:'dokumenty',system:'SYS',context:ctx,actions:[],quick:[],placeholder:'tekst'});
    panel.toggle();
    const button = (n:string) => root.querySelector<HTMLButtonElement>('[data-a="'+n+'"]')!;
    const select = root.querySelector<HTMLSelectElement>('[data-f="context"]')!;
    const ta = root.querySelector<HTMLTextAreaElement>('textarea')!;
    button('help').click(); expect(fetcher).not.toHaveBeenCalled(); expect(ctx).not.toHaveBeenCalled();
    select.value = 'selection'; ta.value='pierwsze'; button('send').click();
    await vi.waitFor(() => expect(button('send').disabled).toBe(false));
    expect(select.value).toBe('none'); ta.value='drugie'; button('send').click();
    await vi.waitFor(() => expect(button('send').disabled).toBe(false));
    const calls = fetcher.mock.calls as unknown as [string, RequestInit][];
    expect(calls[0][1].body).toContain('TAJNE'); expect(calls[1][1].body).not.toContain('TAJNE');
    expect(ctx).toHaveBeenCalledTimes(1);
  });
});
