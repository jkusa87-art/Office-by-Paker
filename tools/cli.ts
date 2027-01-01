// Konwersja plików z wiersza poleceń:  node tools/dist/cli.mjs wejście.docx wyjście.odt [--sheet N]
// Dokumenty: docx, odt, html, txt   Tabele: xlsx, ods, csv   Prezentacje: pptx, odp
import { JSDOM } from 'jsdom';
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, extname } from 'node:path';

const dom = new JSDOM('<!doctype html><html><body></body></html>', { pretendToBeVisual: true });
for (const k of ['window', 'document', 'DOMParser', 'XMLSerializer', 'Node', 'Element', 'HTMLElement', 'HTMLTableElement', 'HTMLTableRowElement', 'HTMLTableCellElement', 'HTMLImageElement', 'HTMLInputElement', 'Text', 'Range', 'getSelection', 'MutationObserver', 'DocumentFragment', 'navigator'] as const) {
  try { Object.defineProperty(globalThis, k, { value: (dom.window as any)[k], configurable: true, writable: true }); } catch { /* już zdefiniowane */ }
}
const GROUPS: Record<string, string[]> = { doc: ['docx', 'odt', 'html', 'htm', 'txt'], sheet: ['xlsx', 'ods', 'csv'], slides: ['pptx', 'odp'] };
const groupOf = (e: string) => Object.keys(GROUPS).find((g) => GROUPS[g].includes(e));
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

async function main() {
  const args = process.argv.slice(2).filter((a) => !a.startsWith('--'));
  if (args.length !== 2) {
    console.error('Użycie: node tools/dist/cli.mjs <wejście> <wyjście>\n  dokumenty: docx odt html txt | tabele: xlsx ods csv | prezentacje: pptx odp');
    process.exit(2);
  }
  const [inp, out] = args; const ei = extname(inp).slice(1).toLowerCase(), eo = extname(out).slice(1).toLowerCase();
  const g = groupOf(ei);
  if (!g || groupOf(eo) !== g) { console.error(`Nieobsługiwana konwersja: .${ei} → .${eo}`); process.exit(2); }
  const data = new Uint8Array(readFileSync(inp)); const name = basename(inp, extname(inp));
  if (g === 'doc') {
    let html = '<p></p>'; let page: any;
    if (ei === 'docx') { const r = await (await import('../src/io/docx-import')).importDocx(data); html = r.html; page = r.page; }
    else if (ei === 'odt') { const r = await (await import('../src/io/odt-import')).importOdt(data); html = r.html; page = r.page; }
    else if (ei === 'txt') html = Buffer.from(data).toString('utf8').split(/\r?\n/).map((l) => `<p>${esc(l)}</p>`).join('');
    else html = Buffer.from(data).toString('utf8');
    if (eo === 'html' || eo === 'htm') { writeFileSync(out, `<!doctype html><html lang="pl"><head><meta charset="utf-8"><title>${esc(name)}</title></head><body>${html}</body></html>`); return; }
    const { Editor } = await import('@tiptap/core'); const { createExtensions } = await import('../src/writer/extensions');
    const ed = new Editor({ element: document.createElement('div'), extensions: createExtensions(), content: html, parseOptions: { preserveWhitespace: 'full' } });
    const json = ed.getJSON() as any;
    if (eo === 'txt') {
      const lines: string[] = []; const walk = (n: any) => { if (n.type === 'text') return n.text ?? ''; const t = (n.content ?? []).map(walk).join(''); return t; };
      for (const b of json.content ?? []) lines.push(walk(b));
      writeFileSync(out, lines.join('\n') + '\n');
    } else if (eo === 'docx') writeFileSync(out, await (await import('../src/io/docx-export')).exportDocx(json, name, page));
    else writeFileSync(out, await (await import('../src/io/odt-export')).exportOdt(json, name, page));
    ed.destroy();
  } else if (g === 'sheet') {
    let wb: any;
    if (ei === 'xlsx') wb = await (await import('../src/sheets/xlsx')).importXlsx(data);
    else if (ei === 'ods') wb = await (await import('../src/sheets/ods')).importOds(data);
    else { const csv = await import('../src/sheets/csv'); wb = { sheets: [csv.importCsv(Buffer.from(data).toString('utf8'), 'Arkusz1')] }; }
    if (eo === 'xlsx') writeFileSync(out, await (await import('../src/sheets/xlsx')).exportXlsx(wb));
    else if (eo === 'ods') writeFileSync(out, await (await import('../src/sheets/ods')).exportOds(wb));
    else writeFileSync(out, (await import('../src/sheets/csv')).exportCsv(wb, 0));
  } else {
    const deck = ei === 'pptx' ? await (await import('../src/slides/pptx')).importPptx(data) : await (await import('../src/slides/odp')).importOdp(data);
    writeFileSync(out, eo === 'pptx' ? await (await import('../src/slides/pptx')).exportPptx(deck) : await (await import('../src/slides/odp')).exportOdp(deck));
  }
  console.log(`OK: ${inp} → ${out}`);
}
main().catch((e) => { console.error('Błąd konwersji:', e?.message ?? e); process.exit(1); });
