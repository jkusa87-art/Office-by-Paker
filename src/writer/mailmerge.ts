// Korespondencja seryjna: dane z CSV/XLSX/ODS, pola «Nazwa» w dokumencie i scalanie.
import { Node } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { parseCsv } from '../sheets/csv';

export interface MergeData { fields: string[]; rows: Record<string, string>[] }

/** Pierwszy wiersz to nazwy pól; puste wiersze pomijamy. */
export function tableToData(table: string[][]): MergeData {
  const head = table[0] ?? [];
  const cols = head.map((h, i) => ({ name: h.trim(), i })).filter((c) => c.name);
  const rows = table.slice(1).filter((r) => r.some((v) => v.trim()))
    .map((r) => Object.fromEntries(cols.map((c) => [c.name, r[c.i] ?? ''])));
  return { fields: cols.map((c) => c.name), rows };
}

export async function readData(file: File): Promise<MergeData> {
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') return tableToData(parseCsv(await file.text()));
  const { exportCsv } = await import('../sheets/csv');
  const buf = await file.arrayBuffer();
  const wb = ext === 'ods' ? await (await import('../sheets/ods')).importOds(buf) : await (await import('../sheets/xlsx')).importXlsx(buf);
  return tableToData(parseCsv(exportCsv(wb, 0, ';')));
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
            if (n.type.name === 'mergeField' && n.attrs.name in row) out.push(Decoration.node(pos, pos + n.nodeSize, {}, { value: row[n.attrs.name] }));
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
      const v = row[n.attrs?.name] ?? '';
      return v ? [{ type: 'text', text: v.replace(/\s*\r?\n\s*/g, ' '), marks }] : [];
    }
    const out: J = { ...n };
    if (marks) out.marks = marks;
    if (n.content) out.content = n.content.flatMap((c) => fill(c, row, first));
    return [out];
  };
  const content: J[] = [];
  rows.forEach((row, i) => {
    if (i) content.push({ type: 'pageBreak' });
    content.push(...(doc.content ?? []).flatMap((n) => fill(n, row, i === 0)));
  });
  return { type: 'doc', content };
}
