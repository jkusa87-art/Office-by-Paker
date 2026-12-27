import { it, expect } from 'vitest';
import { newSheet, key } from '../src/sheets/model';
import { Evaluator, isErr } from '../src/sheets/formula';

function evaluate(f: string) {
  const s = newSheet('Test');
  s.cells[key(0, 0)] = { f };
  return new Evaluator({ sheets: [s] }).value(0, 0, 0);
}

it('P03-001 validates CHAR codes and preserves worksheet errors', () => {
  expect(evaluate('CHAR(65)')).toBe('A');
  expect(evaluate('CHAR(65.9)')).toBe('A');
  expect(evaluate('CHAR(255)')).toBe('ÿ');
  for (const f of ['CHAR()', 'CHAR(-1)', 'CHAR(0)', 'CHAR(256)', 'CHAR(1114112)']) {
    const result = evaluate(f);
    expect(isErr(result)).toBe(true);
    expect(String(result)).toBe('#ARG!');
  }
  expect(String(evaluate('CHAR(1/0)'))).toBe('#DZIEL/0!');
});
