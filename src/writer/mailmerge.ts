// Korespondencja seryjna: dane z CSV/XLSX/ODS, pola «Nazwa» w dokumencie i scalanie.
import { Node } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { parseCsv, parseSeparated } from '../sheets/csv';

export interface MergeData { fields: string[]; rows: Record<string, string>[] }

/** Pierwszy wiersz to nazwy pól; puste wiersze pomijamy. */
export function tableToData(table: string[][]): MergeData {
  const first = table.findIndex(row => row.some(v => v.trim()));
  const head = table[first] ?? [];
  const cols = head.map((h, i) => ({ name: h.trim(), i })).filter((c) => c.name);
  const used = new Set<string>();
  const reserved = new Set(cols.map(c => c.name));
  for (const c of cols) {
    const base = c.name;
    let suffix = 2;
    while (used.has(c.name)) {
      do { c.name = base + ' (' + suffix++ + ')'; } while (reserved.has(c.name));
    }
    used.add(c.name);
  }
  const rows = table.slice(first + 1).filter(r => cols.some(c => r[c.i]?.trim()))
    .map((r) => Object.fromEntries(cols.map((c) => [c.name, r[c.i] ?? ''])));
  return { fields: cols.map((c) => c.name), rows };
}

export async function readData(file: File): Promise<MergeData> {
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const encoding = bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le'
      : bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8';
    let text: string;
    try { text = new TextDecoder(encoding,{fatal:true}).decode(bytes); }
    catch { text = new TextDecoder('windows-1250').decode(bytes); }
    return tableToData(ext === 'tsv' ? parseSeparated(text,'\t') : parseCsv(text));
  }
  const { exportCsv } = await import('../sheets/csv');
  const buf = await file.arrayBuffer();
  const wb = ext === 'ods' ? await (await import('../sheets/ods')).importOds(buf) : await (await import('../sheets/xlsx')).importXlsx(buf);
  return tableToData(parseSeparated(exportCsv(wb, 0, ';').replace(/^\uFEFF/,''),';'));
}

const previewKey = new PluginKey<Record<string, string> | null>('mergePreview');
export const previewMeta = previewKey;

export const MergeField = Node.create({
  name: 'mergeField', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes() { return { name: { default: '', rendered: false } }; },
  parseHTML() { return [{ tag: 'span[data-merge]', getAttrs: (el) => ({ name: (el as HTMLElement).getAttribute('data-merge') }) }]; },
  renderHTML({ node }) { return ['span', { 'data-merge': node.attrs.name, class: 'mfield' }, `«${node.attrs.name}»`]; },
  renderText({ node }) { return `«${node.attrs.name}»`; },
  addNodeView() {
    return ({ node, decorations }) => {
      const dom = document.createElement('span'); dom.className = 'mfield'; dom.dataset.merge = node.attrs.name;
      const paint = (decos: readonly unknown[]) => {
        const v = (decos as { spec?: { value?: string } }[]).map((d) => d.spec?.value).find((x) => x !== undefined);
        dom.textContent = v === undefined ? `«${node.attrs.name}»` : v || ' ';
      };
      paint(decorations);
      return { dom, update: (n, decos) => { if (n.type.name !== 'mergeField' || n.attrs.name !== node.attrs.name) return false; paint(decos); return true; } };
    };
  },
  addProseMirrorPlugins() {
    return [new Plugin<Record<string, string> | null>({
      key: previewKey,
      state: { init: () => null, apply: (tr, v) => { const m = tr.getMeta(previewKey); return m === undefined ? v : m; } },
      props: {
        decorations(state) {
          const row = previewKey.getState(state);
          if (!row) return null;
          const out: Decoration[] = [];
          state.doc.descendants((n, pos) => {
            if (n.type.name === 'mergeField' && Object.prototype.hasOwnProperty.call(row,n.attrs.name)) out.push(Decoration.node(pos, pos + n.nodeSize, {}, { value: row[n.attrs.name] }));
          });
          return DecorationSet.create(state.doc, out);
        },
      },
    })];
  },
});

type J = { type: string; attrs?: Record<string, any>; marks?: { type: string; attrs?: Record<string, any> }[]; content?: J[]; text?: string };

/** Dokument wynikowy: kopia na każdy rekord, rozdzielone podziałem strony. */
export function mergeDocument(doc: J, rows: Record<string, string>[]): J {
  const fill = (n: J, row: Record<string, string>, first: boolean): J[] => {
    // w kopiach zakładki i komentarze by się dublowały
    const marks = n.marks?.filter((m) => first ? true : m.type !== 'bookmark' && m.type !== 'comment');
    if (n.type === 'mergeField') {
      const name = n.attrs?.name;
      if (!Object.prototype.hasOwnProperty.call(row,name)) throw new Error('Brak kolumny: ' + name);
      const parts: J[] = [];
      row[name].split(/\r\n?|\n/).forEach((line,i) => {
        if (i) parts.push({type:'hardBreak'});
        if (line) parts.push({type:'text',text:line,marks});
      });
      return parts;
    }
    const out: J = { ...n };
    if (marks) out.marks = marks;
    if (n.content) out.content = n.content.flatMap((c) => fill(c, row, first));
    return [out];
  };
  const content: J[] = [];
  rows.forEach((row, i) => {
    if (i && content[content.length-1]?.type !== 'pageBreak' && doc.content?.[0]?.type !== 'pageBreak')
      content.push({ type: 'pageBreak' });
    content.push(...(doc.content ?? []).flatMap((n) => fill(n, row, i === 0)));
  });
  return { type: 'doc', content };
}
