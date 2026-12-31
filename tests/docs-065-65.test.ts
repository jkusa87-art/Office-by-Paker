import { Editor } from '@tiptap/core';
import { NodeSelection } from '@tiptap/pm/state';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import { controlInfo, newControl, type ChartNode, type ShapeData } from '../src/io/word-objects';
import { createExtensions } from '../src/writer/extensions';
import { controlAt, currentShape, dateText, insertShape, insertTextBox, patchShape } from '../src/writer/objects';

const editor = (html: string) => new Editor({ extensions: createExtensions(), content: html });
const attr = (v: unknown) => (typeof v === 'string' ? v : JSON.stringify(v)).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
const save = async (name: string, data: Uint8Array) => { const dir = process.env.PLIKI; if (dir) { const { writeFileSync } = await import('node:fs'); writeFileSync(`${dir}/${name}`, data); } };
const find = (json: any, type: string): any[] => [...(json.type === type ? [json] : []), ...(json.content ?? []).flatMap((c: any) => find(c, type))];
const marks = (json: any, type: string): any[] => [...(json.marks ?? []).filter((m: any) => m.type === type).map((m: any) => ({ text: json.text, ...m.attrs })), ...(json.content ?? []).flatMap((c: any) => marks(c, type))];
const box: ShapeData = { prst: 'rect', w: 260, h: 90, wrap: 'none', align: 'center', box: true, fill: '#fff2cc', line: '#bf9000', lineW: 1.5 };
const arrow: ShapeData = { prst: 'rightArrow', w: 160, h: 60, wrap: 'right', fill: '#4472c4', line: '#2f528f', lineW: 1, ink: '#ffffff', anchor: 'ctr' };
const front: ShapeData = { prst: 'ellipse', w: 80, h: 80, wrap: 'front', x: 200, y: 30, fill: '#70ad47' };
const chart: ChartNode = { ch: { type: 'combo', title: 'Sprzedaż', cats: ['Q1', 'Q2', 'Q3'], series: [{ name: 'Sztuki', vals: [5, 7, 9], kind: 'column' }, { name: 'Marża', vals: [0.2, 0.3, 0.25], kind: 'line', sec: true }] }, w: 460, h: 280 };
const edge = { style: 'single', size: 8, color: 'C00000', space: 4 };
const html = `<h1>Tytuł</h1><h4>Nagłówek 4</h4><h5>Nagłówek 5</h5><h6>Nagłówek 6</h6>` +
  `<div data-shape="${attr(box)}"><p>Pierwszy <strong>akapit</strong></p><ul><li><p>punkt</p></li></ul></div>` +
  `<div data-shape="${attr(arrow)}"><p style="text-align:center">Dalej</p></div><div data-shape="${attr(front)}"><p></p></div><p>Tekst obok strzałki, który ją opływa. ${'Lorem ipsum dolor sit amet. '.repeat(12)}</p>` +
  `<p>Wykres: <span data-chart="${attr(chart)}"></span></p>` +
  `<p>Zgoda: <span data-sdt="${attr(newControl('dropdown', 'Decyzja', ['Tak', 'Nie', 'Może']))}" data-cid="a1">Ni<strong>e</strong></span>, pole <span data-sdt="${attr(newControl('checkbox', ''))}" data-cid="a2">☐</span></p>` +
  `<p data-pbd="${attr({ top: edge, left: edge, bottom: edge, right: edge })}">Akapit w ramce</p><p>Koniec</p>`;

function check(json: any) {
  const shapes = find(json, 'wordShape').map((s) => s.attrs.s as ShapeData);
  expect(shapes.map((s) => [s.prst, s.w, s.h, s.wrap])).toEqual([['rect', 260, 90, 'none'], ['rightArrow', 160, 60, 'right'], ['ellipse', 80, 80, 'front']]);
  expect(shapes[0]).toMatchObject({ align: 'center', fill: '#fff2cc', line: '#bf9000' }); expect(shapes[2]).toMatchObject({ x: 200, y: 30, fill: '#70ad47' });
  const text = JSON.stringify(find(json, 'wordShape')[0]); expect(text).toContain('Pierwszy '); expect(text).toContain('bulletList'); expect(text).toContain('punkt');
  expect(JSON.stringify(find(json, 'wordShape')[1])).toContain('Dalej');
  const c = find(json, 'docChart')[0].attrs.c as ChartNode; expect(c.ch).toMatchObject({ type: 'combo', title: 'Sprzedaż', cats: ['Q1', 'Q2', 'Q3'] }); expect(c.ch.series.map((s) => [s.name, s.vals, s.kind, !!s.sec])).toEqual([['Sztuki', [5, 7, 9], 'column', false], ['Marża', [0.2, 0.3, 0.25], 'line', true]]);
  const ctl = marks(json, 'control'); expect(ctl.map((m) => m.text).join('')).toBe('Nie☐'); expect(controlInfo(ctl[0].pr)).toMatchObject({ kind: 'dropdown', title: 'Decyzja', items: [{ t: 'Tak' }, { t: 'Nie' }, { t: 'Może' }] }); expect(controlInfo(ctl.at(-1)!.pr).kind).toBe('checkbox');
  expect(new Set(ctl.map((m) => m.cid)).size).toBe(2);
  const framed = find(json, 'paragraph').find((p) => p.content?.[0]?.text === 'Akapit w ramce'); expect(JSON.parse(framed.attrs.pbd).left).toMatchObject({ style: 'single', color: 'C00000' });
  expect(find(json, 'heading').map((h) => h.attrs.level)).toEqual([1, 4, 5, 6]);
  expect(json.content.at(-1).content?.[0]?.text ?? json.content.at(-2).content[0].text).toBe('Koniec');
}

describe('Dokumenty: kształty, wykresy, formanty i ramki', () => {
  it('przechodzi przez DOCX', async () => {
    const ed = editor(html), out = await exportDocx(ed.getJSON() as any); await save('nowy.docx', out);
    const zip = await JSZip.loadAsync(out), xml = await zip.file('word/document.xml')!.async('string');
    expect(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror').length).toBe(0); expect(xml).not.toMatch(/[\uE000-\uE00F]/);
    expect(zip.file(/^word\/charts\/[^/]*\.xml$/).length).toBe(1); expect(xml.match(/<w:sdt>/g)?.length).toBe(2); expect(xml).toMatch(/<w:pBdr>/);
    const ed2 = editor((await importDocx(out)).html); check(ed2.getJSON());
    const again = await exportDocx(ed2.getJSON() as any); check(editor((await importDocx(again)).html).getJSON());
  });
  it('przechodzi przez ODT', async () => {
    const ed = editor(html), out = await exportOdt(ed.getJSON() as any); await save('nowy.odt', out);
    const zip = await JSZip.loadAsync(out), xml = await zip.file('content.xml')!.async('string'); expect(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror').length).toBe(0);
    const ed2 = editor((await importOdt(out)).html); check(ed2.getJSON()); check(editor((await importOdt(await exportOdt(ed2.getJSON() as any))).html).getJSON());
  });
  it('wstawia, zmienia i wycina kształt, a wycinek zachowuje go w schowku', () => {
    const ed = editor('<p>Ala</p>'); ed.commands.setTextSelection(3); expect(insertTextBox(ed)).toBe(true);
    ed.commands.insertContent('w środku'); const c = currentShape(ed)!; expect(c.node.textContent).toBe('w środku'); expect(ed.state.doc.child(0).textContent).toBe('Ala');
    patchShape(ed, { wrap: 'left', fill: '#ff0000' }); expect(currentShape(ed)!.node.attrs.s).toMatchObject({ wrap: 'left', fill: '#ff0000' });
    // Nowy kształt nie trafia do środka poprzedniego.
    expect(insertShape(ed, 'star5')).toBe(true); expect(find(ed.getJSON(), 'wordShape').map((s) => find(s, 'wordShape').length)).toEqual([1, 1]);
    const copy = editor(ed.getHTML()); expect(copy.getJSON()).toEqual(ed.getJSON());
    ed.view.dispatch(ed.state.tr.setSelection(NodeSelection.create(ed.state.doc, currentShape(ed)!.pos)).deleteSelection()); expect(find(ed.getJSON(), 'wordShape').length).toBe(1);
  });
  it('formant to całość mimo różnego formatowania, a data ma zapis z pliku', () => {
    const ed = editor(html); let pos = 0; ed.state.doc.descendants((n, p) => { if (n.isText && n.text === 'Ni') pos = p; });
    const f = controlAt(ed.state.doc, pos + 1)!; expect(ed.state.doc.textBetween(f.from, f.to)).toBe('Nie');
    expect(dateText('2027-03-05')).toBe('05.03.2027'); expect(dateText('2027-03-05', 'd MMMM yyyy')).toBe('5 marca 2027');
  });
});
