import { describe, it, expect } from 'vitest';
import { buildRequest, parseResponse, mdToHtml, extractFormula, extractTable, extractSlides, defaultSettings } from '../src/ai/core';

describe('asystent AI', () => {
  const m = [{ role: 'user' as const, text: 'Cześć' }, { role: 'assistant' as const, text: 'Hej' }, { role: 'user' as const, text: 'Streść' }];
  it('żądanie OpenAI', () => {
    const r = buildRequest({ ...defaultSettings(), key: 'k' }, 'SYS', m) as any;
    expect(r.url).toBe('https://api.openai.com/v1/chat/completions'); expect(r.headers.authorization).toBe('Bearer k');
    expect(r.body.messages[0]).toEqual({ role: 'system', content: 'SYS' }); expect(r.body.messages.length).toBe(4);
  });
  it('żądanie lokalne bez klucza', () => {
    const r = buildRequest({ ...defaultSettings(), baseUrl: 'http://localhost:11434/v1/', key: '' }, 'S', m);
    expect(r.url).toBe('http://localhost:11434/v1/chat/completions'); expect(r.headers.authorization).toBeUndefined();
  });
  it('żądanie Anthropic', () => {
    const r = buildRequest({ provider: 'anthropic', baseUrl: 'https://api.anthropic.com/v1', model: 'x', key: 'k', consent: true }, 'SYS', m) as any;
    expect(r.url).toMatch(/\/messages$/); expect(r.headers['x-api-key']).toBe('k'); expect(r.headers['anthropic-dangerous-direct-browser-access']).toBe('true');
    expect(r.body.system).toBe('SYS'); expect(r.body.messages[0].content).toBe('Cześć');
  });
  it('żądanie Gemini', () => {
    const r = buildRequest({ provider: 'gemini', baseUrl: 'https://generativelanguage.googleapis.com/v1beta', model: 'gemini-2.0-flash', key: 'k', consent: true }, 'SYS', m) as any;
    expect(r.url).toContain('/models/gemini-2.0-flash:generateContent'); expect(r.headers['x-goog-api-key']).toBe('k');
    expect(r.body.contents[1].role).toBe('model');
  });
  it('parsowanie odpowiedzi', () => {
    expect(parseResponse('openai', { choices: [{ message: { content: 'A' } }] })).toBe('A');
    expect(parseResponse('anthropic', { content: [{ type: 'text', text: 'B' }] })).toBe('B');
    expect(parseResponse('gemini', { candidates: [{ content: { parts: [{ text: 'C' }] } }] })).toBe('C');
  });
  it('Markdown → HTML', () => {
    const h = mdToHtml('# Tytuł\n\nTo **ważne** i *ładne*.\n\n- a\n- b\n\n1. x\n2. y');
    expect(h).toContain('<h1>Tytuł</h1>'); expect(h).toContain('<strong>ważne</strong>'); expect(h).toContain('<ul><li><p>a</p></li><li><p>b</p></li></ul>'); expect(h).toContain('<ol>');
  });
  it('formuła z odpowiedzi', () => {
    expect(extractFormula('Użyj:\n```\n=SUMA(A1:A10)\n```\nGotowe')).toBe('=SUMA(A1:A10)');
    expect(extractFormula('Brak formuły')).toBeNull();
  });
  it('tabela z odpowiedzi', () => {
    expect(extractTable('| Imię | Wiek |\n|---|---|\n| Ala | 5 |')).toEqual([['Imię', 'Wiek'], ['Ala', '5']]);
    expect(extractTable('a\tb\nc\td')).toEqual([['a', 'b'], ['c', 'd']]);
  });
  it('plan slajdów', () => {
    const s = extractSlides('## Wstęp\n- Cel\n- Zakres\n## Wyniki\n- Wzrost 10%');
    expect(s).toEqual([{ title: 'Wstęp', bullets: ['Cel', 'Zakres'] }, { title: 'Wyniki', bullets: ['Wzrost 10%'] }]);
  });
});
