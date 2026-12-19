import { describe, it, expect } from 'vitest';
import { excelToOdf, odfToExcel } from '../src/sheets/ods';

describe('ODS: nowsze funkcje (zgodność z LibreOffice)', () => {
  it('dopisuje prefiks COM.MICROSOFT. do XLOOKUP, FILTER i LET', () => {
    expect(excelToOdf('XLOOKUP("a",A2:A4,D2:D4)')).toBe('of:=COM.MICROSOFT.XLOOKUP("a";[.A2:.A4];[.D2:.D4])');
    expect(excelToOdf('FILTER(A2:A4,B2:B4>5)')).toBe('of:=COM.MICROSOFT.FILTER([.A2:.A4];[.B2:.B4]>5)');
    expect(excelToOdf('LET(x,2,x*3)')).toBe('of:=COM.MICROSOFT.LET(_xlpm.x;2;_xlpm.x*3)');
  });
  it('nie rusza tekstu w cudzysłowie ani zwykłych funkcji', () => {
    expect(excelToOdf('SUM(A1:A2)&"XLOOKUP("')).toBe('of:=SUM([.A1:.A2])&"XLOOKUP("');
  });
  it('odczyt zdejmuje prefiksy', () => {
    expect(odfToExcel('of:=COM.MICROSOFT.LET(_xlpm.x;2;_xlpm.x*3)')).toBe('LET(x,2,x*3)');
  });
});

it('qualifies nested modern functions once', () => {
  expect(excelToOdf('SORT(UNIQUE(A1:A4))')).toBe('of:=COM.MICROSOFT.SORT(COM.MICROSOFT.UNIQUE([.A1:.A4]))');
  expect(excelToOdf('COM.MICROSOFT.SORT(A1:A4)')).toBe('of:=COM.MICROSOFT.SORT([.A1:.A4])');
});
