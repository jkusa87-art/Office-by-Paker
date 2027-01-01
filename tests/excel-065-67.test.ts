// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { shiftExtras } from '../src/sheets/sheettools';
import { goalSeek, solveFor, suggestInput } from '../src/sheets/goalseek';
import type { Sheet, Workbook } from '../src/sheets/model';

const MAIN = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** Plik z fragmentatorem tabeli i tabeli przestawnej, osią czasu i numerami arkuszy innymi niż kolejność. */
async function source() {
  const z = await JSZip.loadAsync(readFileSync('tests/fixtures/fragmentatory.xlsx'));
  const edit = async (p: string, f: (s: string) => string) => z.file(p, f(await z.file(p)!.async('string')));
  await edit('xl/workbook.xml', (s) => s.replace('sheetId="3"', 'sheetId="9"').replace('sheetId="1"', 'sheetId="4"').replace('</extLst>', `<ext uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" xmlns:x15="${MAIN}"><x15:timelineCacheRefs><x15:timelineCacheRef r:id="rId40"/></x15:timelineCacheRefs></ext></extLst>`).replace('</definedNames>', '<definedName name="NativeTimeline_Data">#N/A</definedName></definedNames>'));
  await edit('xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', '<Relationship Id="rId40" Type="http://schemas.microsoft.com/office/2011/relationships/timelineCache" Target="timelineCaches/timelineCache1.xml"/></Relationships>'));
  await edit('xl/slicerCaches/slicerCache2.xml', (s) => s.replace('tabId="3"', 'tabId="9"'));
  await edit('xl/slicerCaches/slicerCache1.xml', (s) => s.replace('tableId="1"', 'tableId="7"'));
  await edit('xl/tables/table1.xml', (s) => s.replace(/(<table\b[^>]*?\sid=")1"/, '$17"'));
  z.file('xl/timelineCaches/timelineCache1.xml', `<timelineCacheDefinition xmlns="${MAIN}" name="NativeTimeline_Data" sourceName="Data"><pivotTables><pivotTable tabId="9" name="Prz1"/></pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="1" filterType="unknown"/></timelineCacheDefinition>`);
  z.file('xl/timelines/timeline1.xml', `<timelines xmlns="${MAIN}"><timeline name="Data" cache="NativeTimeline_Data" caption="Data" level="2" selectionLevel="2"/></timelines>`);
  await edit('xl/worksheets/_rels/sheet3.xml.rels', (s) => s.replace('</Relationships>', '<Relationship Id="rId41" Type="http://schemas.microsoft.com/office/2011/relationships/timeline" Target="../timelines/timeline1.xml"/></Relationships>'));
  await edit('xl/worksheets/sheet3.xml', (s) => s.replace('</extLst>', `<ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="${MAIN}"><x15:timelineRefs><x15:timelineRef r:id="rId41"/></x15:timelineRefs></ext></extLst>`));
  await edit('xl/drawings/drawing2.xml', (s) => s.replace('</xdr:wsDr>', '<xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>28</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:tsle="http://schemas.microsoft.com/office/drawing/2012/timeslicer" Requires="tsle"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Data"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2012/timeslicer"><tsle:timeslicer name="Data"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'));
  await edit('[Content_Types].xml', (s) => s.replace('</Types>', '<Override PartName="/xl/timelines/timeline1.xml" ContentType="application/vnd.ms-excel.timeline+xml"/><Override PartName="/xl/timelineCaches/timelineCache1.xml" ContentType="application/vnd.ms-excel.timelineCache+xml"/></Types>'));
  return importXlsx(await z.generateAsync({ type: 'uint8array' }));
}
async function saved(wb: Workbook) {
  const z = await JSZip.loadAsync(await exportXlsx(JSON.parse(JSON.stringify(wb)) as Workbook)), files: Record<string, string> = {};
  for (const n of Object.keys(z.files)) if (!z.files[n].dir) files[n] = await z.file(n)!.async('string');
  // każda relacja prowadzi do istniejącej części, każda część ma typ, a każdy r:id ma relację
  for (const [n, x] of Object.entries(files)) {
    if (n.endsWith('.xml') || n.endsWith('.rels')) expect(new DOMParser().parseFromString(x, 'application/xml').getElementsByTagName('parsererror').length, n).toBe(0);
    const ids = Array.from(new DOMParser().parseFromString(files[n.replace(/([^/]+)$/, '_rels/$1.rels')] ?? '<x/>', 'application/xml').getElementsByTagName('Relationship'));
    expect(new Set(ids.map((r) => r.getAttribute('Id'))).size).toBe(ids.length);
    for (const r of ids) if (r.getAttribute('TargetMode') !== 'External') {
      const t = r.getAttribute('Target')!, path = t.startsWith('/') ? t.slice(1) : new URL(t, 'http://x/' + n).pathname.slice(1); expect(files[path], `${n} → ${t}`).toBeDefined();
    }
    if (n.endsWith('.xml')) for (const e of Array.from(new DOMParser().parseFromString(x, 'application/xml').getElementsByTagName('*'))) { const id = e.getAttributeNS(R, 'id'); if (id) expect(ids.some((r) => r.getAttribute('Id') === id), `${n} ${id}`).toBe(true); }
    if (n.startsWith('xl/') && n.endsWith('.xml')) expect(files['[Content_Types].xml'].split(`PartName="/${n}"`).length, n).toBe(2);
  }
  return files;
}
const drawings = (f: Record<string, string>) => Object.entries(f).filter(([n]) => /drawings\/drawing\d+\.xml$/.test(n)).map(([, x]) => x).join('');

describe('XLSX: fragmentatory i osie czasu', () => {
  it('wracają do pliku razem z pamięcią, nazwami i rysunkiem', async () => {
    const wb = await source(); expect(wb.lost).toBeUndefined();
    expect(wb.sheets[2].foreign!.map((f) => f.label)).toEqual(['Fragmentator: Rok', 'Oś czasu: Data']);
    const f = await saved(wb);
    expect(f['xl/slicers/slicer1.xml']).toContain('cache="Slicer_Miasto"'); expect(f['xl/timelines/timeline1.xml']).toContain('NativeTimeline_Data');
    for (const x of ['slicerCaches', 'timelineCacheRef', 'Slicer_Miasto', 'Slicer_Rok', 'NativeTimeline_Data']) expect(f['xl/workbook.xml']).toContain(x);
    expect(f['xl/worksheets/sheet1.xml']).toMatch(/<x14:slicer r:id="rIdF1"\/>/);
    // numery arkuszy i tabel są nadawane od nowa, więc odwołania muszą iść za nimi
    expect(f['xl/slicerCaches/slicerCache2.xml']).toContain('tabId="3"'); expect(f['xl/timelineCaches/timelineCache1.xml']).toContain('tabId="3"');
    expect(f['xl/slicerCaches/slicerCache1.xml']).toContain('tableId="1"');
    expect(drawings(f).match(/<t?sle:(time)?slicer /g)).toHaveLength(3); expect(drawings(f)).toContain('Requires="sle15"');
  });
  it('drugi zapis daje to samo', async () => {
    const a = await saved(await source()), again = await importXlsx(await exportXlsx(await source())), b = await saved(again);
    for (const n of Object.keys(a).filter((x) => /slicer|timeline/.test(x))) expect(b[n], n).toBe(a[n]); expect(b['xl/workbook.xml']).toBe(a['xl/workbook.xml']);
  });
  it('idą za przestawionym arkuszem i wstawioną kolumną', async () => {
    const wb = await source(); wb.sheets.unshift(wb.sheets.pop()!); let f = await saved(wb);
    expect(f['xl/slicerCaches/slicerCache2.xml']).toContain('tabId="1"');
    const w2 = await source(), sh = w2.sheets[0]; shiftExtras(w2, sh, 'col', 0, 1); f = await saved(w2); expect(f['xl/slicerCaches/slicerCache1.xml']).toMatch(/column="1"/);
    sh.tables![0].colId = { 1: 1 }; f = await saved(w2); expect(f['xl/slicerCaches/slicerCache1.xml']).toMatch(/column="2"/);
  });
  it('usunięty rysunek, tabela albo arkusz nie zostawia osieroconych części', async () => {
    const a = await source(); a.sheets[0].foreign = []; let f = await saved(a);
    expect(f['xl/slicers/slicer1.xml']).toBeUndefined(); expect(f['xl/slicerCaches/slicerCache1.xml']).toBeUndefined(); expect(f['xl/workbook.xml']).not.toContain('Slicer_Miasto'); expect(f['xl/workbook.xml']).toContain('Slicer_Rok');
    const b = await source(); delete b.sheets[0].tables; f = await saved(b); expect(f['xl/slicerCaches/slicerCache1.xml']).toBeUndefined(); expect(drawings(f)).not.toContain('"Miasto"');
    const c = await source(); c.sheets.pop(); f = await saved(c); expect(Object.keys(f).filter((n) => /timeline|slicerCache2|pivot/.test(n))).toEqual([]);
    const d = await source(); delete d.sheets[2].pivots; f = await saved(d); expect(drawings(f)).not.toContain('timeslicer'); expect(f['xl/workbook.xml']).not.toContain('Slicer_Rok');
  });
});

describe('Szukaj wyniku', () => {
  const sheet = (cells: Sheet['cells']): Workbook => ({ sheets: [{ name: 'A', cells, colW: {}, merges: [] }] });
  it('dobiera cenę netto do kwoty brutto i nie zmienia skoroszytu', () => {
    const wb = sheet({ '0,0': { v: 500 }, '1,0': { f: 'A1*1.23' } }), before = JSON.stringify(wb);
    expect(goalSeek(wb, 0, { r: 1, c: 0 }, { r: 0, c: 0 }, 1230)).toMatchObject({ x: 1000, ok: true, depends: true }); expect(JSON.stringify(wb)).toBe(before);
    expect(suggestInput(wb.sheets[0], 1, 0)).toEqual({ r: 0, c: 0 });
  });
  it('liczy przez pośrednie formuły, także od pustej komórki', () => {
    const wb = sheet({ '0,0': { v: 200000 }, '1,0': { v: 0.07 }, '2,0': { v: 360 }, '3,0': { f: '-PMT(A2/12,A3,A1)' }, '5,0': { f: 'B1+B2' }, '0,1': { f: 'C1*2' } });
    const r = goalSeek(wb, 0, { r: 3, c: 0 }, { r: 1, c: 0 }, 1500)!; expect(r.ok).toBe(true); expect(r.x).toBeCloseTo(0.0823, 3);
    expect(goalSeek(wb, 0, { r: 5, c: 0 }, { r: 0, c: 2 }, 50)).toMatchObject({ x: 25, ok: true });
  });
  it('radzi sobie z trudniejszymi funkcjami', () => {
    const s = (f: (x: number) => number | null, goal: number, x0: number) => solveFor(f, goal, x0)!;
    expect(s((x) => x * x, 25, 1).x).toBe(5); expect(s((x) => x ** 3, -27, 0).x).toBe(-3);
    expect(s((x) => (x < 0 ? null : Math.sqrt(x)), 0, 9)).toMatchObject({ x: 0, ok: true });
    expect(s((x) => (x <= 0 ? null : Math.log(x)), -5, 10).x).toBeCloseTo(Math.exp(-5), 9);
    expect(s((x) => (x === 0 ? null : 1 / x), 4, 0).x).toBe(0.25);
    expect(s((x) => (x - 3) ** 2, 0, 50).x).toBeCloseTo(3, 4);
    expect(s((x) => Math.round(x * 1.23 * 100) / 100, 99.99, 1)).toMatchObject({ ok: true });
    const none = s((x) => x * x + 1, 0, 4); expect(none.ok).toBe(false); expect(none.value).toBeCloseTo(1, 6);
    expect(s(() => 7, 3, 1)).toMatchObject({ ok: false, depends: false }); expect(solveFor(() => null, 1, 1)).toBeNull();
  });
});
