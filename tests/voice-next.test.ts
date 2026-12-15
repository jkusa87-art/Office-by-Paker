import { describe, it, expect } from 'vitest';
import { splitNext, collectAnswer } from '../src/speech';

const script = (...said: string[]) => { let i = 0; return async () => said[i++] ?? ''; };
const alive = () => true;

describe('„dalej” w kreatorach głosowych', () => {
  it('odcina „dalej” tylko z końca', () => {
    expect(splitNext('Jan Kowalski, dalej.')).toEqual({ text: 'Jan Kowalski', next: true });
    expect(splitNext('Dalej!')).toEqual({ text: '', next: true });
    expect(splitNext('zwanym dalej sprzedającym')).toEqual({ text: 'zwanym dalej sprzedającym', next: false });
    expect(splitNext('Nadalej')).toEqual({ text: 'Nadalej', next: false });
  });
  it('zbiera kilka wypowiedzi aż do „dalej”', async () => {
    expect(await collectAnswer(script('Jan Kowalski', '', 'ul. Długa 5', 'dalej', 'za dużo'), { alive })).toEqual(['Jan Kowalski', 'ul. Długa 5']);
  });
  it('samo „dalej” pomija', async () => {
    expect(await collectAnswer(script('Dalej.'), { alive })).toEqual([]);
  });
  it('po ciszy przypomina, a potem idzie dalej', async () => {
    const reminded: boolean[] = [];
    expect(await collectAnswer(script('Włoszczowa'), { alive, remind: async (has) => { reminded.push(has); } })).toEqual(['Włoszczowa']);
    expect(reminded).toEqual([true]);
  });
});
