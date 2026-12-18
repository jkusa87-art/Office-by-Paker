import { describe, it, expect, vi } from 'vitest';

describe('prywatność asystenta AI', () => {
  it('usuwa stary klucz i zgodę, zapisuje tylko publiczne ustawienia i trzyma nowy klucz w pamięci', async () => {
    const data = new Map<string, string>([['obp.ai.v1', JSON.stringify({
      provider: 'openai', baseUrl: 'https://api.openai.com/v1', model: 'test', key: 'secret-old', consent: true,
    })]]);
    vi.stubGlobal('localStorage', {
      getItem: (k: string) => data.get(k) ?? null,
      removeItem: (k: string) => data.delete(k),
      setItem: (k: string, v: string) => data.set(k, v),
    });
    try {
      vi.resetModules();
      const core = await import('../src/ai/core');
      const s = core.loadAiSettings();
      expect(s).toMatchObject({ model: 'test', key: '', consent: false });
      expect(data.get('obp.ai.v1')).not.toContain('secret-old');
      core.saveAiSettings({...s, key: 'secret-new', consent: true});
      expect(core.loadAiSettings()).toMatchObject({ key: 'secret-new', consent: true });
      expect(JSON.parse(data.get('obp.ai.v1')!)).toEqual({ provider: 'openai', baseUrl: 'https://api.openai.com/v1', model: 'test' });
      vi.resetModules();
      expect((await import('../src/ai/core')).loadAiSettings()).toMatchObject({ model: 'test', key: '', consent: false });
    } finally { vi.unstubAllGlobals(); vi.resetModules(); }
  });

  it('dopuszcza HTTPS oraz HTTP tylko na loopback; odrzuca dane logowania i parametry', async () => {
    const { apiBase } = await import('../src/ai/core');
    expect(apiBase('https://api.example.test/v1/')).toBe('https://api.example.test/v1');
    expect(apiBase('http://localhost:11434/v1')).toBe('http://localhost:11434/v1');
    expect(apiBase('http://[::1]:11434/v1')).toBe('http://[::1]:11434/v1');
    for (const bad of ['http://example.test/v1', 'http://192.168.1.1/v1', 'file:///etc/passwd', 'https://u:p@example.test/v1', 'https://example.test/v1?k=secret', 'https://example.test/v1#foo']) expect(() => apiBase(bad)).toThrow();
  });

  it('nie wykonuje żądań bez zgody ani nie podąża za przekierowaniami', async () => {
    const { ask, askVision, defaultSettings } = await import('../src/ai/core');
    const fetchMock = vi.fn(async () => new Response(JSON.stringify({choices: [{message: {content:'OK'}}]})));
    vi.stubGlobal('fetch', fetchMock);
    try {
      await expect(ask(defaultSettings(), 'sys', [])).rejects.toThrow('zgodę');
      await expect(askVision(defaultSettings(), 'sys', 'a', [])).rejects.toThrow('zgodę');
      expect(fetchMock).not.toHaveBeenCalled();
      const s = { ...defaultSettings(), consent: true, key: 'fake' };
      await ask(s, 'sys', []); await askVision(s, 'sys', 'a', []);
      expect(fetchMock).toHaveBeenCalledTimes(2);
      for (const call of fetchMock.mock.calls as unknown as [string, RequestInit][]) expect(call[1].redirect).toBe('error');
    } finally { vi.unstubAllGlobals(); }
  });
});
