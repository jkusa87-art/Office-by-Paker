import { T } from '../i18n';
import { normalizeNoteSettings, safeNoteStart, type NoteKind } from '../io/note-format';
import { Selection as PMSelection } from '@tiptap/pm/state';
import { calcHtml, calcTable, parseClipboardText, tableClipboardText } from './clipboard';
import { documentSaves } from '../ui';
import { mountPrintLayout, layoutColumns, measureBlocks, paginate, pageMarker } from './pagination';
import { documentGuard, draftQueue } from '../navigation';
import { Editor } from '@tiptap/core';
import { addRecent } from '../recent';
import { readMaybeEncrypted } from '../io/unlock';
import { fileImportGate } from '../io/importGate';
import { createExtensions } from './extensions';
import { editCharacterFormat } from './characterFormat';
import { selectTablePart, operateTable, convertTableToText, convertTextToTable } from './tableOperations';
import { listChanges, resolveChanges, keepSelectionAsDeleted } from './track';
import { esc, sizeToPt, tasksFromHtml } from '../io/util';
import { toast, dialog, download, readAsDataUrl } from '../ui';
import { printJob, type PrintJob } from '../printing';
import { mountShare } from '../share';
import { mountAiPanel } from '../ai/panel';
import { openWizard } from './wizard';
import { saveAsTemplate, openTemplates, toggleDictation, signatureDialog, isDictating } from './extras';
import { nextField, fillFieldsDialog } from './formfields';
import { mdToHtml } from '../ai/core';
import { mountFindBar } from '../findbar';
import { isPhone, mountMobile } from '../mobile';
import { mountSaveMenu, compactToolbar, allToolsItem, mountMenuBar, item, sheet, shortcutsTable, openSite } from '../menubar';
import { mountContextMenu } from './ctxmenu';
import { editCellPadding, editCellBorders, editCellDirection, editTableRowHeight, editTableRowSplit, editTableLayout } from './tableCommands';
import { SHAPE_LIST, currentShape, shapeMenu, editDocChart, insertControl, insertShape, insertTextBox } from './objects';
import { shapeSvg } from '../io/word-objects';
import { editParagraphFrame, editParagraphDirection, editParagraphBackground, editParagraphWidows, editParagraphContextSpacing } from './paragraphCommands';
import { mountImageResize } from './imgresize';
import { COLUMN_RULE, insertPageBreak, setColumns, toggleColumnLine } from './nodes';
import { insertOrientedPage, layoutSections, mixedGeometry, sectionAt, sectionElements, sectionPrintCss, setOrientation, type SheetLayout } from './pagesections';
import { mergeDocument, previewMeta, readData, type MergeData } from './mailmerge';
import { TITLE_PAGES, insertTitlePage } from './titlepage';
import { CAPTION_LABELS, addBookmark, bookmarkName, fullText, insertCaption, insertRef, listBookmarks, refTargets, removeBookmark, refreshDocumentFields } from './fields';
import { changeIndent, currentPara, setPara } from './paragraph';
import { PARA_KEYS, ParaFmt, parseLine } from '../io/para';
import { TEMPLATES } from './templates';
import { toggleAutoCorrect } from './autocorrect';
import { writerFindAdapter } from './find';
import { CaseMode, EMOJI, changeCase, marksShown, mountFormatPainter, mountOutline, mountRuler, moveBlock, stepFontSize, toggleFormattingMarks } from './everyday';
import { marginCss, pageCss, printsMarginBoxes } from './printPage';
import { hfParts, hfRich, trimHf } from '../io/tabs-lists';
import { PageSetup, PAPERS, defaultPage, normalizePage, printableArea, paperName, pageW, pageH, cmToPx, PAGE_NUMS, safePageNum, safePageStart, safePageFormat, pageNumPosition, formatPageNumber, customPaper, noteLabel } from '../io/page';

type Fmt = 'docx' | 'odt' | 'html' | 'txt';
const DRAFT_KEY = 'obp.writer.draft.v1';
const FONTS = ['Arial', 'Book Antiqua', 'Calibri', 'Cambria', 'Candara', 'Century Gothic', 'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Garamond', 'Georgia', 'Impact', 'Liberation Sans', 'Liberation Serif', 'Lucida Console', 'Palatino Linotype', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
const SIZES = ['8', '9', '10', '11', '12', '14', '16', '18', '20', '24', '28', '32', '36', '48', '72'];
const DEFAULT_SIZE = '11';
const SPACINGS = ['1', '1.15', '1.5', '2', '2.5', '3'];

const btn = (id: string, label: string, title: string, cls = '') =>
  `<button class="tb ${cls}" id="${id}" title="${title}" type="button">${label}</button>`;

export async function mountWriter(root: HTMLElement, initial: File | null) {
  root.innerHTML = `
  <div class="writer">
    <div class="topbar">
      <a class="home" href="#/" title="Wróć do pakietu">Office <b>by Paker</b></a>
      <span class="appname">Dokumenty</span>
      <input id="title" class="doc-title" value="${T('Dokument bez nazwy')}" spellcheck="false" title="Nazwa dokumentu">
      <div class="spacer"></div>
      <button class="btn" id="pagesetup" title="Układ strony: marginesy, orientacja, rozmiar, nagłówek i stopka">📄 Układ strony</button>
      <button class="btn" id="find" title="Znajdź i zamień (Ctrl+F / Ctrl+H)">🔍 Znajdź</button>
      <button class="btn" id="voice" title="Dyktowanie i polecenia głosowe (Ctrl+Shift+D)">🎙 Głos</button><button class="btn" id="wizard" title="Kreator dokumentu: list, umowa, odwołanie… krok po kroku">📝 Kreator</button><button class="btn" id="ai" title="Asystent AI (własny klucz API)">✨ Asystent</button>
      <button class="btn" id="new">Nowy</button>
      <button class="btn" id="open">Otwórz…</button>
      <div class="dd">
        <button class="btn primary" id="save">Zapisz jako ▾</button>
        <div class="dd-menu" id="savemenu">
          <button data-fmt="docx">Dokument Word (.docx)</button>
          <button data-fmt="odt">Dokument OpenDocument (.odt)</button>
          <button data-fmt="html">Strona HTML (.html)</button>
          <button data-fmt="txt">Zwykły tekst (.txt)</button>
          <hr><button data-fmt="print">Drukuj… (także do PDF)</button>
        </div>
      </div>
      <input type="file" id="fileinput" hidden accept=".docx,.docm,.dotx,.odt,.txt,.md,.html,.htm">
      <input type="file" id="imginput" hidden accept="image/png,image/jpeg,image/gif">
    </div>
    <div class="toolbar" id="toolbar">
      ${btn('undo', '↶', 'Cofnij (Ctrl+Z)')}${btn('redo', '↷', 'Ponów (Ctrl+Y)')}${btn('printbtn', '🖨', 'Drukuj (Ctrl+P)')}${btn('paint', '🖌', 'Kopiuj formatowanie: kliknij, potem zaznacz tekst (dwukrotne kliknięcie – wiele razy, Esc kończy)')}
      <span class="sep"></span>
      <select id="style" title="Styl akapitu"><option value="p">Tekst</option><option value="title">Tytuł</option><option value="subtitle">Podtytuł</option><option value="1">Nagłówek 1</option><option value="2">Nagłówek 2</option><option value="3">Nagłówek 3</option><option value="4">Nagłówek 4</option><option value="5">Nagłówek 5</option><option value="6">Nagłówek 6</option></select><select id="mystyle" title="Moje style akapitów (Style → Zapisz styl z zaznaczenia…)"><option value="">Moje style…</option></select>
      <select id="font" title="Czcionka"><option value="">Domyślna</option>${FONTS.map((f) => `<option value="${f}">${f}</option>`).join('')}</select>
${btn('fsdown', 'A−', 'Zmniejsz czcionkę (Ctrl+Shift+,)', 'txt')}<select id="size" class="narrow" title="Rozmiar (pt)">${SIZES.map((s) => `<option value="${s}">${s}</option>`).join('')}</select>${btn('fsup', 'A+', 'Zwiększ czcionkę (Ctrl+Shift+.)', 'txt')}
      <span class="sep"></span>
      ${btn('bold', '<b>B</b>', 'Pogrubienie (Ctrl+B)')}${btn('italic', '<i>I</i>', 'Pochylenie (Ctrl+I)')}${btn('underline', '<u>U</u>', 'Podkreślenie (Ctrl+U)')}${btn('strike', '<s>S</s>', 'Przekreślenie')}${btn('sup', 'x<sup>2</sup>', 'Indeks górny (Ctrl+.)')}${btn('sub', 'x<sub>2</sub>', 'Indeks dolny (Ctrl+,)')}
      <label class="tb colorbtn" title="Kolor tekstu">A<input type="color" id="color" value="#000000"></label>
      <label class="tb colorbtn hl" title="Zakreślenie">▇<input type="color" id="hilite" value="#ffff00"></label>
      <span class="sep"></span>
      ${btn('al-left', '≡', 'Do lewej')}${btn('al-center', '☰', 'Wyśrodkuj')}${btn('al-right', '≣', 'Do prawej')}${btn('al-justify', '▤', 'Wyjustuj')}
      <select id="lh" class="narrow" title="Interlinia"><option value="">↕ auto</option>${SPACINGS.map((v) => `<option value="${v}">↕ ${v.replace('.', ',')}</option>`).join('')}</select>
      ${btn('outdent', '⇤', 'Zmniejsz wcięcie (Ctrl+[)')}${btn('indent', '⇥', 'Zwiększ wcięcie (Ctrl+])')}${btn('para', '¶', 'Akapit: odstępy, interlinia, wcięcia…')}
      <span class="sep"></span>
      ${btn('task', '☑', 'Lista zadań z polami wyboru (Ctrl+Shift+9)')}${btn('ul', '• —', 'Lista punktowana (Ctrl+Shift+8)')}${btn('ol', '1. —', 'Lista numerowana (Ctrl+Shift+7)')}${btn('quote', '❝', 'Cytat')}
      <span class="sep"></span>
      ${btn('link', '🔗', 'Wstaw łącze')}${btn('image', '🖼', 'Wstaw obraz')}${btn('table', '▦', 'Wstaw tabelę')}${btn('shape', '⬟', 'Wstaw kształt')}${btn('tbox', '🅰', 'Wstaw pole tekstowe')}${btn('chart', '📊', 'Wstaw wykres')}${btn('hr', '—', 'Linia pozioma')}${btn('toc', 'Spis', 'Wstaw spis treści z nagłówków', 'txt')}${btn('cap', 'Podpis', 'Wstaw numerowany podpis (Rysunek, Tabela, Ilustracja)', 'txt')}${btn('lof', 'Spis ilustr.', 'Wstaw spis ilustracji z podpisów', 'txt')}${btn('bm', 'Zakładki', 'Dodaj zakładkę lub przejdź do niej', 'txt')}${btn('xref', 'Odsyłacz', 'Wstaw odsyłacz do nagłówka, podpisu lub zakładki', 'txt')}${btn('bib', 'Bibliografia', 'Wstaw sekcję bibliografii', 'txt')}${btn('secCols', 'Kolumny', 'Ustaw kolumny dla zaznaczonych akapitów', 'txt')}${btn('orient', 'Pion/poziom', 'Strony pionowe i poziome w jednym dokumencie', 'txt')}${btn('titlepage', 'Tytułowa', 'Wstaw stronę tytułową', 'txt')}${btn('merge', 'Seryjna', 'Korespondencja seryjna', 'txt')}${btn('eq', 'Równanie', 'Wstaw równanie (np. a/b, x^2, sqrt(x), alpha)', 'txt')}${btn('fn', 'Przypis', 'Wstaw przypis dolny', 'txt')}${btn('en', 'Przyp. końc.', 'Wstaw przypis końcowy (na końcu dokumentu)', 'txt')}${btn('cmt', '💬', 'Dodaj komentarz do zaznaczenia (Ctrl+Alt+M)')}${btn('cmtpanel', 'Komentarze', 'Pokaż/ukryj panel komentarzy i zmian', 'txt')}${btn('author', '👤', 'Ustaw imię autora (komentarze i zmiany)')}${btn('track', 'Śledź zmiany', 'Rejestruj wstawienia i usunięcia (Ctrl+Shift+E)', 'txt')}${btn('clear', 'Tx', 'Wyczyść formatowanie')}
      <span class="tablegroup" id="imggroup" hidden>
        <span class="sep"></span><span class="lbl">Obraz:</span>
        ${btn('i-s', '25%', 'Szerokość 25% strony', 'txt')}${btn('i-m', '50%', 'Szerokość 50% strony', 'txt')}${btn('i-l', '100%', 'Pełna szerokość', 'txt')}${btn('i-inl', 'w tekście', 'Obraz w linii tekstu', 'txt')}${btn('i-left', '◧ obtocz', 'Obraz po lewej, tekst opływa', 'txt')}${btn('i-right', 'obtocz ◨', 'Obraz po prawej, tekst opływa', 'txt')}
      </span>
      <span class="tablegroup" id="tablegroup" hidden>
        <span class="sep"></span><span class="lbl">Tabela:</span>
        ${btn('t-row', '+wiersz', 'Dodaj wiersz poniżej', 'txt')}${btn('t-col', '+kolumna', 'Dodaj kolumnę po prawej', 'txt')}
        ${btn('t-delrow', '−wiersz', 'Usuń wiersz', 'txt')}${btn('t-delcol', '−kolumna', 'Usuń kolumnę', 'txt')}
        ${btn('t-merge', 'scal', 'Scal zaznaczone komórki', 'txt')}${btn('t-split', 'rozdziel', 'Rozdziel komórkę', 'txt')}
        ${btn('t-head', 'nagłówek', 'Przełącz wiersz nagłówka', 'txt')}<label class="tb colorbtn" title="Tło komórek">▦<input type="color" id="t-bg" value="#fff2cc"></label>${btn('t-nobg', '⊘ tło', 'Usuń tło komórek', 'txt')}${btn('t-bd', 'ramki', 'Przełącz obramowanie komórek (są/brak)', 'txt')}${btn('t-valign', '↕', 'Przełącz wyrównanie pionowe komórek: góra, środek, dół')}${btn('t-del', 'usuń tabelę', 'Usuń tabelę', 'txt')}
      </span>
    </div>
    <div class="merge-bar" id="mergebar" hidden>
      <b>Korespondencja seryjna</b>
      <button type="button" class="btn" id="mm-load">Wczytaj dane (CSV, XLSX, ODS)…</button><span id="mm-name">brak danych</span>
      <button type="button" class="btn" id="mm-field">Wstaw pole…</button>
      <label><input type="checkbox" id="mm-prev"> Podgląd</label>
      <button type="button" class="btn" id="mm-first" title="Poprzedni rekord">◀</button><span id="mm-pos">–</span><button type="button" class="btn" id="mm-next" title="Następny rekord">▶</button>
      <button type="button" class="btn primary" id="mm-docx">Scal do .docx</button><button type="button" class="btn" id="mm-odt">Scal do .odt</button>
      <button type="button" class="btn" id="mm-close" title="Zamknij">✕</button>
      <input type="file" id="mm-file" hidden accept=".csv,.tsv,.txt,.xlsx,.xlsm,.ods">
    </div>
    <div class="canvas" id="canvas"><aside class="cmtpanel" id="cmtlist" hidden></aside><div class="sheet" id="sheet"><div class="pg-hd" id="pghd" data-notr></div><div class="pg-ft" id="pgft" data-notr></div><div class="fnlist" id="fnlist"></div></div></div>
    <div class="statusbar"><span id="stats" class="statlink" title="Liczba słów (Ctrl+Shift+C)"></span><button type="button" class="btn" id="goto-page" title="Przejdź do strony w układzie druku">Przejdź do strony…</button><span class="spacer"></span><span id="saved"></span>
      <label>Powiększenie <input type="range" id="zoom" min="50" max="200" step="10" value="100"> <span id="zoomv">100%</span></label></div>
  </div>`;

  const $ = <T extends HTMLElement>(id: string) => root.querySelector<T>('#' + id)!;
  const title = $<HTMLInputElement>('title');
  let dirty = false;
  let baseline = '';
  const state = () => JSON.stringify({ title: title.value, json: editor.getJSON(), fmt: lastFmt, page });
  const saves = documentSaves();
  let lastFmt: Fmt = 'docx';
  let page: PageSetup = defaultPage();
  let refreshNotes=()=>{};
  let ruler: ReturnType<typeof mountRuler> | null = null;
  const pageStyle = document.createElement('style'); pageStyle.id = 'obp-page-style'; document.head.appendChild(pageStyle);
  const hfHtml = (t: string, position:'left'|'center'|'right'|null) => {
    const n = '<span class="pgn">'+formatPageNumber(safePageStart(page.numStart),safePageFormat(page.numFormat))+'</span>'+(page.numTotal?' / <span class="pgtotal">1</span>':'');
    const text=esc(t).replace(/\r\n?|\n/g,'<br>');
    if (!position && hfRich(t)) {
      const num='<span class="pgn">'+formatPageNumber(safePageStart(page.numStart),safePageFormat(page.numFormat))+'</span>',all='<span class="pgtotal">1</span>';
      const html=(s:string)=>hfParts(s).map(p=>p.field==='page'?num:p.field==='total'?all:esc(p.text!)).join('');
      return '<span class="hf-rows">'+t.split(/\r\n?|\n/).map(line=>{
        const cells=line.split('\t');if(cells.length===1)return '<span class="hf-one">'+html(line)+'</span>';
        return '<span class="hf-row">'+[cells[0]!,cells[1]!,cells.slice(2).join(' ')].map((c)=>'<span>'+html(c)+'</span>').join('')+'</span>';
      }).join('')+'</span>';
    }
    if (position==='right') return '<span>'+text+'</span><span>'+n+'</span>';
    return '<span class="'+(position==='left'?'left':'mid')+'">'+(position?(t?text+'  ·  ':'')+n:text)+'</span>';
  };
  const markSize = (text: string, width: number) => Math.min(96, (width * 1.1) / Math.max(4, text.length * 0.62));
  const markImage = (text: string, w: number, h: number) => `url("data:image/svg+xml,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}"><text x="50%" y="50%" text-anchor="middle" dominant-baseline="middle" transform="rotate(-45 ${w / 2} ${h / 2})" font-family="Calibri,Arial,sans-serif" font-size="${markSize(text, Math.min(w, h))}" fill="#808080" fill-opacity="0.22">${esc(text)}</text></svg>`)}")`;
  /** Znak wodny na wydruku stron o różnym ułożeniu: obraz wielkości kartki zaczepiony w jej rogu. Przeglądarka musi go mieć wczytany przed drukowaniem. */
  const markPics = new Map<string, HTMLImageElement>();
  const markBox = (p: PageSetup) => {
    const w = cmToPx(pageW(p)), h = cmToPx(pageH(p)), css = markImage(page.watermark, w, h), src = css.slice(5, -2);
    if (!markPics.has(src)) { const img = new Image(); img.src = src; markPics.set(src, img); }
    return ` @top-left-corner { content:${css}; vertical-align:top; text-align:left; }`;
  };
  /** Znak wodny na ekranie: osobny na każdej stronie, bo strony w edytorze nie mają równych odstępów. */
  const markLayer = (tops: number[], w: number, h: number) => {
    const layer = document.createElement('div'); layer.className = 'pgwm';
    layer.style.setProperty('--mark', markImage(page.watermark, w, h));
    layer.append(...tops.map((top) => { const el = document.createElement('b'); el.style.cssText = `top:${top}px;width:${w}px;height:${h}px`; return el; }));
    return layer;
  };
  let marksKey = '';
  /** Zwykły dokument: znaki leżą pod treścią na jednej długiej kartce, a ostatnia strona ma pełną wysokość. */
  function showMarks(cuts: number[], paged: boolean) {
    const s = $('sheet').style, w = cmToPx(pageW(page)), h = cmToPx(pageH(page)), tops = [0, ...cuts], on = paged && !!page.watermark;
    $('sheet').classList.toggle('marked-pages', on);
    const key = on ? JSON.stringify([page.watermark, w, h, tops]) : '';
    if (key !== marksKey) { marksKey = key; pgPapers.replaceChildren(...(on ? [markLayer(tops, w, h)] : [])); }
    s.minHeight = (on ? tops[tops.length - 1]! : 0) + h + 'px';
    s.backgroundImage = page.watermark && !on ? markImage(page.watermark, w, h) : '';
  }
  const pageEdge = () => (page.border ? `${Math.max(1, page.border.size / 6)}px ${page.border.style === 'single' ? 'solid' : page.border.style} #${page.border.color}` : '');
  const edgeOffset = () => (page.border ? `-${page.border.space * 96 / 72 + page.border.size / 6}px` : '');
  /** Kartki o różnym ułożeniu: każda ma własne tło, a nagłówek i stopka stoją na pierwszej i ostatniej. */
  function showPapers(at: SheetLayout) {
    const s = $('sheet').style, first = at.papers[0]!, last = at.papers[at.papers.length - 1]!;
    s.minHeight = at.height + 'px'; s.backgroundImage = ''; s.outline = '';
    pgPapers.replaceChildren(...at.papers.map((p) => {
      const el = document.createElement('div'), w = cmToPx(pageW(p.page)), h = cmToPx(pageH(p.page));
      el.style.cssText = `left:${p.left}px;top:${p.top}px;width:${w}px;${p === last ? 'bottom:0' : `height:${p.bottom - p.top}px`}`;
      if (page.watermark) el.append(markLayer(p.pages, w, h));
      el.style.outline = pageEdge(); el.style.outlineOffset = edgeOffset();
      // Linię między kolumnami rysuje kartka, żeby nie przechodziła przez strony o innym ułożeniu.
      if (page.colLine) for (const [top, bottom] of p.lines) for (let i = 1; i < page.cols; i++) {
        const line = el.appendChild(document.createElement('i')), gap = cmToPx(page.colGap), text = w - cmToPx(p.page.ml) - cmToPx(p.page.mr), one = (text - (page.cols - 1) * gap) / page.cols;
        line.style.cssText = `position:absolute;border-left:${COLUMN_RULE};left:${cmToPx(p.page.ml) + i * (one + gap) - gap / 2}px;top:${top - p.top}px;height:${bottom - top}px`;
      }
      return el;
    }));
    for (const [el, p] of [[$('pghd'), first], [$('pgft'), last]] as const) { el.style.left = p.left + cmToPx(p.page.ml) + 'px'; el.style.right = p.left + cmToPx(p.page.mr) + 'px'; }
  }
  function applyPage() {
    const s = $('sheet').style;
    s.width = cmToPx(pageW(page)) + 'px'; s.setProperty('--paper-width', s.width); s.minHeight = cmToPx(pageH(page)) + 'px';
    s.padding = `${cmToPx(page.mt)}px ${cmToPx(page.mr)}px ${cmToPx(page.mb)}px ${cmToPx(page.ml)}px`;
    const hdNum=pageNumPosition(page.num,'header'),ftNum=pageNumPosition(page.num,'footer');
    const hd = $('pghd'), ft = $('pgft');
    hd.innerHTML = page.header || hdNum ? hfHtml(page.header, hdNum) : ''; ft.innerHTML = page.footer || ftNum ? hfHtml(page.footer, ftNum) : '';
    hd.style.cssText = `top:${page.headerDist===undefined?Math.max(4,cmToPx(page.mt)-30):cmToPx(page.headerDist)}px;left:${cmToPx(page.ml)}px;right:${cmToPx(page.mr)}px`;
    ft.style.cssText = `bottom:${page.footerDist===undefined?Math.max(4,cmToPx(page.mb)-30):cmToPx(page.footerDist)}px;left:${cmToPx(page.ml)}px;right:${cmToPx(page.mr)}px`;
    const at=(n:typeof hdNum,align?:string)=>n==='right'?' r':!n&&align?' at-'+align:'';
    hd.className = 'pg-hd' + at(hdNum,page.headerAlign); ft.className = 'pg-ft' + at(ftNum,page.footerAlign);
    for (const e of [hd, ft]) { if (page.hfSize) e.style.fontSize = page.hfSize + 'pt'; if (page.hfColor) e.style.color = page.hfColor; }
    s.outline = pageEdge(); s.outlineOffset = edgeOffset();
    const doc = $('sheet').querySelector<HTMLElement>('.doc');
    if (doc) { doc.style.columnCount = page.cols > 1 ? String(page.cols) : ''; doc.style.columnGap = page.cols > 1 ? cmToPx(page.colGap) + 'px' : ''; doc.style.columnRule = page.cols > 1 && page.colLine ? COLUMN_RULE : ''; }
    const wm = page.watermark;
    const pw = cmToPx(pageW(page)), ph = cmToPx(pageH(page)), size = markSize(wm, Math.min(pw, ph));
    s.backgroundImage = wm ? markImage(wm, pw, ph) : '';
    s.backgroundRepeat = 'repeat-y'; s.backgroundSize = `${pw}px ${ph}px`;
    scheduleMarks(); ruler?.layout(); refreshNotes();
    const wmPrint = wm ? ` #sheet { background-image:none !important; } body::after { content:"${wm.replace(/[\\"]/g, '\\$&')}"; position:fixed; left:0; right:0; top:45%; text-align:center; transform:rotate(-45deg); font:${size}px Calibri,Arial,sans-serif; color:rgba(128,128,128,.25); pointer-events:none; white-space:nowrap; }` : '';
    const numberingCss={decimal:'decimal',upperRoman:'upper-roman',lowerRoman:'lower-roman',upperLetter:'upper-alpha',lowerLetter:'lower-alpha'}[safePageFormat(page.numFormat)];
    const boxes = printsMarginBoxes();
    // Starsze przeglądarki nie znają pól na marginesie, więc zostaje w nich nagłówek przypięty do strony.
    const pinned = boxes ? '.pg-hd,.pg-ft { display:none !important; }' : `.pg-hd,.pg-ft { position:fixed !important; left:0 !important; right:0 !important; } .pg-hd { top:0 !important; } .pg-ft { bottom:0 !important; } .pgn::after { content:counter(page, ${numberingCss}); } .pgtotal::after { content:counter(pages); } .pgn,.pgtotal { font-size:0; } .pgn::after,.pgtotal::after { font-size:9pt; }`;
    pageStyle.textContent = `@media print {${wmPrint} #sheet { outline:none !important; } ${pageCss(page, boxes)} ${pinned} }`;
  }
  const gapStyle = document.head.appendChild(document.createElement('style'));
  const sectionStyle = document.head.appendChild(document.createElement('style'));
  const pgPapers = document.createElement('div'); pgPapers.className = 'pgpapers'; $('sheet').prepend(pgPapers);
  $('sheet').style.setProperty('--break-label', JSON.stringify(T('Podział strony')));
  let mixed = false;
  const pgMarks = $('sheet').appendChild(document.createElement('div')); pgMarks.className = 'pgmarks';
  let pgCount = 1;
  const updateMarks = () => {
    const mt = cmToPx(page.mt), mb = cmToPx(page.mb), C = cmToPx(pageH(page)) - mt - mb;
    const sheetEl = $('sheet'); if (!sheetEl) return; // widok już zamknięty
    const doc = sheetEl.querySelector<HTMLElement>('.doc');
    if (!doc || !doc.isConnected || C <= 0) return;
    gapStyle.textContent = '';
    const sections = sectionElements(doc);
    const boxes = printsMarginBoxes(), marks = boxes && !!page.watermark;
    if (!sections.length || !marks) markPics.clear();
    sectionStyle.textContent = sections.length ? `@media print { ${marks ? `body::after { content:none !important; } html, body, #app, .writer, .canvas, #sheet, .doc, .writer .page-sect { background:transparent !important; } @page {${markBox(page)} }` : ''} ${sectionPrintCss(doc, page, (p) => marginCss(p, boxes) + (marks ? markBox(p) : ''))} }` : '';
    const papers = sections.length > 0 && !doc.closest('.draft,.mobile');
    if (mixed && !papers) { mixed = false; pgPapers.replaceChildren(); sheetEl.classList.remove('mixed-pages'); applyPage(); return; }
    let cuts: number[], turns: boolean[] = [];
    if (papers) {
      if (!mixed) { mixed = true; sheetEl.classList.add('mixed-pages'); }
      marksKey = ''; sheetEl.classList.remove('marked-pages');
      const at = layoutSections(doc, sheetEl, gapStyle, page);
      showPapers(at); cuts = at.cuts.map((c) => c.top - mt); turns = at.cuts.map((c) => c.turn); ruler?.layout();
    } else if (page.cols > 1 && !doc.closest('.draft,.mobile')) {
      cuts = layoutColumns(doc, gapStyle, C);
    } else {
      const blocks = measureBlocks(doc, sheetEl);
      const layout = paginate(blocks, C);
      cuts = layout.cuts;
      const gaps = layout.gaps;
      const rules = gaps.map(({index,size}) => {
        const block = blocks[index];
        const prop = block.manual ? 'height' : 'padding-top';
        if (block.manual) size += block.bottom - block.top;
        return '#sheet .doc > :nth-child(' + (index + 1) + '){' + prop + ':' + size + 'px}';
      });
      gapStyle.textContent = doc.closest('.draft,.mobile') ? '' : '@media screen { ' + rules.join('') + ' }';
    }
    if (!papers) showMarks(cuts, !doc.closest('.draft,.mobile'));
    pgCount = cuts.length + 1;
    pgMarks.innerHTML = cuts.map((y,i) => '<div class="pgm'+(turns[i]?' turn':'')+'" data-page="'+(i+2)+'" style="top:' + Math.round(mt+y) + 'px"><span>strona ' + formatPageNumber(safePageStart(page.numStart)+i+1,safePageFormat(page.numFormat)) + '</span></div>').join('');
    for(const total of root.querySelectorAll('.pgtotal'))total.textContent=String(pgCount);
    const st = $('stats');
    if (st) st.textContent = (st.textContent ?? '').replace(/str\. ≈ [0-9]+/, 'str. ≈ ' + pgCount);
  };
  let marksRaf = 0; const scheduleMarks = () => { cancelAnimationFrame(marksRaf); marksRaf = requestAnimationFrame(updateMarks); };
  $('goto-page').addEventListener('click',()=>{
    updateMarks();
    if($('sheet').closest('.draft,.mobile')){toast(root,'Przełącz na układ druku, aby przejść do strony.');return;}
    const wrap=document.createElement('div');wrap.className='modal-bg';
    wrap.innerHTML='<form class="modal"><h3>Przejdź do strony</h3><label>Strona w dokumencie (1–'+pgCount+')<input type="number" step="1" min="1" max="'+pgCount+'" required value="1"></label><div class="row"><button class="btn" type="button">Anuluj</button><button class="btn primary">Przejdź</button></div></form>';
    root.appendChild(wrap);
    const input=wrap.querySelector('input')!;
    wrap.querySelector('button')!.addEventListener('click',()=>wrap.remove());
    wrap.addEventListener('mousedown',e=>{if(e.target===wrap)wrap.remove();});
    input.focus();input.select();
    wrap.querySelector('form')!.addEventListener('submit',e=>{
      e.preventDefault();const n=input.valueAsNumber;
      const marker=pageMarker($('sheet'),pgMarks,n,pgCount);
      if(!marker)return;wrap.remove();marker.scrollIntoView({block:'start',inline:'nearest'});
    });
  });
  applyPage();

  const editor = new Editor({
    element: $('sheet').appendChild(document.createElement('div')),
    extensions: createExtensions(),
    content: '<p></p>',
    editorProps: {
      attributes: { class: 'doc', spellcheck: 'true', lang: 'pl' },
      scrollMargin: { top: 48, bottom: 24, left: 5, right: 5 }, scrollThreshold: { top: 40, bottom: 16, left: 0, right: 0 },
      transformPastedHTML: calcHtml,
      clipboardTextParser: parseClipboardText,
      clipboardTextSerializer: tableClipboardText,
      handlePaste: (_v, ev, slice) => {
        if (slice.content.firstChild?.type.spec.tableRole || ev.clipboardData?.getData?.('text/html')?.match(/<table\b/i)) return false;
        const f = Array.from(ev.clipboardData?.files ?? []).find((x) => x.type.startsWith('image/'));
        if (f) { void insertImage(f); return true; }
        return false;
      },
      handleDrop: (_v, ev) => {
        const f = Array.from((ev as DragEvent).dataTransfer?.files ?? []).find((x) => x.type.startsWith('image/'));
        if (f) { void insertImage(f); return true; }
        return false;
      },
    },
  });
  const unmountPrint = mountPrintLayout(editor.view.dom);
  let lastWidth = -1;
  const resizePages = new ResizeObserver(entries => {
    const width = entries[0].contentRect.width;
    if (width !== lastWidth) { lastWidth = width; scheduleMarks(); }
  });
  resizePages.observe(editor.view.dom);
  editor.view.dom.addEventListener('load', scheduleMarks, true);
  document.fonts?.addEventListener('loadingdone', scheduleMarks);
  // linijka z wcięciami (Widok → Linijka)
  const RULER_KEY = 'obp.writer.ruler', OUTLINE_KEY = 'obp.writer.outline';
  const pref = (k: string, d: boolean) => { try { const v = localStorage.getItem(k); return v === null ? d : v === '1'; } catch { return d; } };
  const setPref = (k: string, v: boolean) => { try { localStorage.setItem(k, v ? '1' : '0'); } catch { /* bez zapamiętania */ } };
  ruler = mountRuler(editor, $('sheet'), () => {
    if (mixed) {
      const here = sectionAt(editor)?.attrs as { land: boolean; dims: string | null } | undefined, at = mixedGeometry(editor.view.dom, page, here ?? null);
      return { width: at.width, ml: at.own[0], mr: at.own[1], pl: at.pad[0], pr: at.pad[1], mt: parseFloat($('sheet').style.paddingTop) || 0, cm: cmToPx(1) };
    }
    return { width: cmToPx(pageW(page)), ml: cmToPx(page.ml), mr: cmToPx(page.mr), mt: cmToPx(page.mt), cm: cmToPx(1) };
  });
  editor.on('selectionUpdate', () => { if (mixed) ruler?.layout(); });
  ruler.set(pref(RULER_KEY, true));
  applyPage(); // teraz istnieje już treść (kolumny)

  function pasteTarget(requireEditable=true) {
    const { doc, selection } = editor.state, editable=editor.isEditable;
    return () => !editor.isDestroyed && root.isConnected &&
      (!requireEditable || (editable && editor.isEditable)) &&
      editor.state.doc === doc && editor.state.selection.eq(selection);
  }
  async function insertImage(f: Blob) {
    const active = pasteTarget();
    try {
      const src = await readAsDataUrl(f);
      if (!active() || !editor.isEditable) return;
      keepSelectionAsDeleted(editor);
      editor.chain().focus().setImage({ src }).run();
    } catch {
      if(active())toast(root,'Nie udało się odczytać obrazu. Wybierz inny plik.');
    }
  }

  // ---------- wczytywanie / zapis
  let resetMerge = () => {};
  function setHtml(html: string) {
    resetMerge();
    editor.commands.setContent(tasksFromHtml(html), { emitUpdate: true, parseOptions: { preserveWhitespace: 'full' } });
  }
  /** Cofanie zaczyna się od otwartego pliku: bez tego Ctrl+Z kasowało całą wczytaną treść. */
  function forgetHistory() {
    const plugins = editor.state.plugins, rest = plugins.filter((p) => !/^history\$/.test((p as unknown as { key: string }).key));
    if (rest.length !== plugins.length) editor.view.updateState(editor.state.reconfigure({ plugins: rest }).reconfigure({ plugins }));
  }
  const textToHtml = (t: string) =>
    t.replace(/\r\n?/g, '\n').split('\n').map((l) => `<p>${esc(l)}</p>`).join('');

  const fileOpens = fileImportGate(state, () => !editor.isDestroyed && root.isConnected, () => toast(root, 'Przerwano otwieranie: dokument został zmieniony. Spróbuj ponownie.'));
  window.addEventListener('paker:leave', fileOpens.close, {once:true});
  async function openFile(file: File) {
    if (baseline && (dirty || state() !== baseline) && !confirm('Otworzyć inny plik i porzucić niezapisane zmiany?')) return;
    const current = fileOpens.begin();
    const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
    try {
      const dec = (ext === 'docx' || ext === 'docm' || ext === 'dotx' || ext === 'dotm' || ext === 'odt') ? await readMaybeEncrypted(root, file, current) : null;
      if (!current() || ((ext === 'docx' || ext === 'docm' || ext === 'dotx' || ext === 'dotm' || ext === 'odt') && !dec)) return;
      let html: string, importedPage = defaultPage(), format: Fmt;
      if (ext === 'docx' || ext === 'docm' || ext === 'dotx' || ext === 'dotm') { const { importDocx } = await import('../io/docx-import'); const r = await importDocx(dec!); html = r.html; importedPage = r.page ?? defaultPage(); format = 'docx'; }
      else if (ext === 'odt') { const { importOdt } = await import('../io/odt-import'); const r = await importOdt(dec!); html = r.html; importedPage = r.page ?? defaultPage(); format = 'odt'; }
      else if (ext === 'html' || ext === 'htm') { html = await file.text(); format = 'html'; }
      else if (ext === 'txt' || ext === 'md') { html = textToHtml(await file.text()); format = 'txt'; }
      else { toast(root, `Nieobsługiwany format: .${ext}`); return; }
      if (!current()) return;
      if (ext === 'docm' || ext === 'dotx' || ext === 'dotm') { toast(root, ext === 'docm' || ext === 'dotm' ? 'Plik z makrami: makra są pomijane, a zapis będzie zwykłym DOCX.' : 'Szablon otwarty jako dokument.'); }
      setHtml(html); forgetHistory(); page = importedPage; applyPage(); lastFmt = format;
      title.value = file.name.replace(/\.[^.]+$/, '');
      editor.commands.setTextSelection(0);
      drafts.cancel();
      saves.reset(); dirty = false; baseline = state();
      void addRecent(file, 'dokumenty');
      toast(root, `Otwarto: ${file.name}`);
    } catch (e) {
      if (current()) toast(root, `Nie udało się otworzyć pliku: ${(e as Error).message}`);
    }
  }

  function docJob(): PrintJob {
    const w = pageW(page) * 10, h = pageH(page) * 10;
    return { name: (title.value.trim() || 'Dokument').replace(/[\\/:*?"<>|]+/g, '_'), paper: { width: Math.min(w, h), height: Math.max(w, h) }, landscape: w > h };
  }

  async function save(fmt: Fmt | 'print', deliver = download, reuse = false) {
    if (fmt === 'print') {
      try { await printJob(docJob()); } catch (e) { toast(root, `Nie udało się drukować: ${(e as Error).message}`); }
      return;
    }
    const name = (title.value.trim() || 'Dokument').replace(/[\\/:*?"<>|]+/g, '_');
    const capturing = deliver !== download;
    if (!capturing) deliver = saves.writer(reuse);
    const savingState = state();
    try {
      const snapshot = JSON.parse(savingState);
      if (fmt === 'docx') {
        const { exportDocx } = await import('../io/docx-export');
        if (!(await deliver(`${name}.docx`, (await exportDocx(snapshot.json, name, snapshot.page)) as BlobPart, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'))) return;
      } else if (fmt === 'odt') {
        const { exportOdt } = await import('../io/odt-export');
        if (!(await deliver(`${name}.odt`, (await exportOdt(snapshot.json, name, snapshot.page)) as BlobPart, 'application/vnd.oasis.opendocument.text'))) return;
      } else if (fmt === 'html') {
        const html = `<!doctype html><html lang="pl"><head><meta charset="utf-8"><title>${esc(name)}</title><style>body{font-family:Calibri,Arial,sans-serif;max-width:800px;margin:2em auto;line-height:1.5}p[data-pstyle=title]{font-size:26pt;font-weight:700}p[data-pstyle=subtitle]{font-size:14pt;color:#555}table{border-collapse:collapse}td,th{border:1px solid #999;padding:4px 8px}img{max-width:100%}@page obp-l{size:landscape}@page obp-p{size:portrait}.page-sect{page:obp-l}.page-sect[data-orient=portrait]{page:obp-p}</style></head><body>${staticToc(editor.getHTML())}</body></html>`;
        if (!(await deliver(`${name}.html`, html, 'text/html'))) return;
      } else {
        if (!(await deliver(`${name}.txt`, editor.getText({ blockSeparator: '\n' }), 'text/plain'))) return;
      }
      if (capturing) return;
      if (state() !== savingState) return;
      lastFmt = fmt; if (fmt === 'docx' || fmt === 'odt') { dirty = false; baseline = state(); persistDraft(); }
      $('saved').textContent = `Zapisano ${new Date().toLocaleTimeString('pl-PL', { hour: '2-digit', minute: '2-digit' })}`;
      return true;
    } catch (e) {
      if (capturing) throw e;
      toast(root, `Błąd zapisu: ${(e as Error).message}`);
    }
  }

  // ---------- szkic w localStorage
  let restoredSelection = false;
  const draftState = () => {
    const {from, to} = editor.state.selection;
    return JSON.stringify({title:title.value, json:editor.getJSON(), fmt:lastFmt, page, from, to, selection:editor.state.selection.toJSON()});
  };
  const drafts = draftQueue(() => {
    localStorage.setItem(DRAFT_KEY, draftState());
    if ($('saved').textContent === 'Błąd zapisu szkicu') $('saved').textContent = 'Zapisano roboczo';
  }, 1500, () => {
    $('saved').textContent = 'Błąd zapisu szkicu';
    toast(root, 'Nie udało się zapisać szkicu. Zapisz plik ręcznie.');
  });
  const persistDraft = () => { drafts.schedule(); drafts.flush(); };
  baseline = state();
  if (initial) await openFile(initial);
  else {
    try {
      const d = JSON.parse(localStorage.getItem(DRAFT_KEY) ?? 'null');
      if (d?.json?.type === 'doc') {
        editor.commands.setContent(d.json); forgetHistory();
        if (typeof d.title === 'string') title.value = d.title;
        lastFmt = ['docx','odt','txt','html'].includes(d.fmt) ? d.fmt : 'docx';
        if (d.page) { page = normalizePage(d.page); applyPage(); }
        if (d.selection && ['text','node','cell','all'].includes(d.selection.type)) {
          try {
            const tr = editor.state.tr;
            const selection = PMSelection.fromJSON(tr.doc, d.selection);
            editor.view.dispatch(tr.setSelection(selection));
            restoredSelection = true;
          } catch { /* Older drafts and invalid positions use the legacy range below. */ }
        }
        if (!restoredSelection && Number.isInteger(d.from) && Number.isInteger(d.to) && d.from > 0 && d.from <= d.to && d.to < editor.state.doc.content.size) {
          restoredSelection = editor.commands.setTextSelection({from:d.from,to:d.to});
        }
        toast(root, 'Przywrócono ostatnią wersję roboczą');
      }
    } catch { /* ignoruj */ }
  }

  // ---------- pasek narzędzi
  const run = (fn: () => unknown) => () => { fn(); editor.view.focus(); };
  const on = (id: string, fn: () => unknown) => $(id).addEventListener('click', run(fn));
  on('undo', () => editor.chain().undo().run());
  on('redo', () => editor.chain().redo().run());
  on('bold', () => editor.chain().toggleBold().run());
  on('italic', () => editor.chain().toggleItalic().run());
  on('underline', () => editor.chain().toggleUnderline().run());
  const addCommentShortcut = (e: KeyboardEvent) => {
    if(e.defaultPrevented||e.isComposing||e.repeat||e.getModifierState('AltGraph')||editor.isDestroyed||!editor.isEditable||!root.isConnected)return;
    if(e.target instanceof Element && e.target.closest('input,textarea,select,.modal-bg,.wiz,.ai-panel'))return;
    if (e.ctrlKey && e.altKey && !e.metaKey && e.key.toLowerCase() === 'm') { e.preventDefault(); addComment(); }
  };
  document.addEventListener('keydown', addCommentShortcut);
  window.addEventListener('paker:leave', () => document.removeEventListener('keydown', addCommentShortcut), {once:true});
  on('toc', () => {
    let has = false; editor.state.doc.descendants((n) => { if (n.type.name === 'toc') has = true; });
    if (has) { toast(root, 'Spis treści już jest w dokumencie — odświeża się sam.'); return; }
    editor.chain().focus().insertContent({ type: 'toc' }).run();
    toast(root, 'Wstawiono spis treści. Aktualizuje się automatycznie po zmianie nagłówków.');
  });
  const pickCaption = () => {
    const active=pasteTarget();
    return sheet(root, 'Wstaw podpis', `<div class="tpls">${CAPTION_LABELS.map((l) => `<button type="button" data-v="${l}"><b>${l}</b><span>numerowany automatycznie</span></button>`).join('')}</div>`, (label) => {
    if(!active()||!editor.isEditable||!CAPTION_LABELS.includes(label))return;
    insertCaption(editor, label);
    toast(root, 'Wstawiono podpis. Dopisz opis – numeracja i spis ilustracji aktualizują się same.');
    });
  };
  on('cap', () => pickCaption());
  const askBookmark = async () => {
    const { from, to, empty, $from } = editor.state.selection;
    const range = empty ? [$from.start(), $from.end()] : [from, to];
    let markable=false;
    if(range[0]<range[1])editor.state.doc.nodesBetween(range[0],range[1],(n,_pos,parent)=>{
      if(n.isInline&&parent?.type.allowsMarkType(editor.schema.marks.bookmark))markable=true;
      return !markable;
    });
    if (!markable || (empty && !$from.parent.isTextblock)) { toast(root, 'Zaznacz tekst, który ma być zakładką.'); return; }
    const current = pasteTarget();
    const r = await dialog(root, 'Nowa zakładka', [{ label: 'Nazwa (litery, cyfry, _)', value: '' }]);
    if (!current()) return;
    const name = bookmarkName(r?.[0] ?? '');
    if (!name) { if (r) toast(root, 'Nazwa zakładki musi zaczynać się od litery.'); return; }
    if(listBookmarks(editor.state.doc).some(b=>b.name===name)){
      toast(root, 'Zakładka o tej nazwie już istnieje. Wybierz inną nazwę lub najpierw usuń poprzednią.');return;
    }
    addBookmark(editor, name, range[0], range[1]);
    toast(root, `Dodano zakładkę „${name}”.`);
  };
  const showBookmarks = () => {
    const doc=editor.state.doc;
    const list = listBookmarks(doc).filter((b) => !b.name.startsWith('_'));
    sheet(root, 'Zakładki', `<div class="tpls"><button type="button" data-v="+"><b>＋ Dodaj zakładkę…</b><span>z zaznaczenia lub bieżącego akapitu</span></button>${list.map((b) => `<button type="button" data-v="go:${esc(b.name)}"><b>${esc(b.name)}</b><span>${esc(b.text.slice(0, 80))}</span></button><button type="button" data-v="del:${esc(b.name)}"><span>✕ usuń „${esc(b.name)}”</span></button>`).join('')}</div>`, (v) => {
      if (v === '+') { void askBookmark(); return; }
      const name = v.slice(v.indexOf(':') + 1);
      if (v.startsWith('del:')) {
        if(!editor.isDestroyed&&root.isConnected&&editor.isEditable&&editor.state.doc===doc&&list.some(b=>b.name===name))removeBookmark(editor,name);
        return;
      }
      const b = listBookmarks(editor.state.doc).find((x) => x.name === name);
      if (b) editor.chain().focus().setTextSelection({ from: b.from, to: b.to }).scrollIntoView().run();
    });
  };
  const pickRef = () => {
    const current = pasteTarget();
    const targets = refTargets(editor.state.doc);
    if (!targets.length) { toast(root, 'Nie ma jeszcze do czego się odwołać – dodaj nagłówek, podpis albo zakładkę.'); return; }
    const kinds = { bookmark: 'zakładka', heading: 'nagłówek', caption: 'podpis' };
    sheet(root, 'Wstaw odsyłacz', `<div class="tpls">${targets.map((t, i) => `<button type="button" data-v="${i}"><b>${esc(t.title.slice(0, 90))}</b><span>${kinds[t.kind]}</span></button>`).join('')}</div>`, (i) => {
      const target = targets[Number(i)];
      if (!current() || !target) { toast(root, 'Dokument lub zaznaczenie zostało zmienione — odsyłacz anulowany.'); return; }
      insertRef(editor, target);
    });
  };
  const pickTitlePage = () => {
    const current=pasteTarget(), originalPage=page;
    const active=()=>current()&&page===originalPage&&editor.isEditable;
    return sheet(root, 'Strona tytułowa', `<div class="tpls">${TITLE_PAGES.map((t) => `<button type="button" data-v="${t.id}"><b>${t.name}</b><span>${t.desc}</span></button>`).join('')}</div>`, (id) => {
    if(!active())return;
    let author = ''; try { author = localStorage.getItem('obp.author') ?? ''; } catch { /* brak */ }
    void dialog(root, 'Strona tytułowa', [
      { label: 'Tytuł', value: title.value === T('Dokument bez nazwy') ? '' : title.value }, { label: 'Podtytuł', value: '' }, { label: 'Autor', value: author },
      { label: 'Firma / uczelnia', value: '' }, { label: 'Miejsce i data', value: new Date().toLocaleDateString('pl-PL') },
    ]).then((r) => {
      if (!r || !active()) return;
      const [t, subtitle, au, org, date] = r.map((x) => (x ?? '').trim());
      if(!insertTitlePage(editor, id, { title: t || 'Tytuł dokumentu', subtitle, author: au, org, date }))return;
      // pierwsza strona bez nagłówka, stopki i numeru
      if ((page.header || page.footer || page.num !== 'none') && !page.diffFirst) { page = { ...page, diffFirst: true, headerFirst: '', footerFirst: '', numFirst:'none' }; applyPage(); }
      dirty = true; persistDraft();
    });
  });
  };
  on('titlepage', () => pickTitlePage());

  let merge: MergeData = { fields: [], rows: [] };
  let mergeRow = 0;
  const mbar = $('mergebar');
  const showPreview = () => {
    const on = $<HTMLInputElement>('mm-prev').checked && merge.rows.length > 0;
    mergeRow = Math.max(0, Math.min(mergeRow, merge.rows.length - 1));
    editor.view.dispatch(editor.state.tr.setMeta(previewMeta, on ? merge.rows[mergeRow]! : null));
    $('mm-pos').textContent = merge.rows.length ? `${mergeRow + 1} / ${merge.rows.length}` : '–';
  };
  let mergeRequest = 0;
  resetMerge = () => {
    mergeRequest++;
    merge = {fields:[],rows:[]}; mergeRow = 0;
    $('mm-name').textContent = 'brak danych';
    $<HTMLInputElement>('mm-prev').checked = false;
    showPreview();
  };
  on('merge', () => { mbar.hidden = !mbar.hidden; if (mbar.hidden) { $<HTMLInputElement>('mm-prev').checked = false; showPreview(); } });
  $('mm-close').addEventListener('click', () => { mbar.hidden = true; $<HTMLInputElement>('mm-prev').checked = false; showPreview(); });
  $('mm-load').addEventListener('click', () => $<HTMLInputElement>('mm-file').click());
  $<HTMLInputElement>('mm-file').addEventListener('change', async (e) => {
    const input = e.target as HTMLInputElement, f = input.files?.[0]; input.value = '';
    if (!f) return;
    resetMerge();
    const request = mergeRequest;
    try {
      const data = await readData(f);
      if (request !== mergeRequest || editor.isDestroyed) return;
      if (!data.fields.length || !data.rows.length) { toast(root, 'Plik nie ma danych. Pierwszy wiersz to nazwy pól, kolejne to rekordy.'); return; }
      merge = data; mergeRow = 0;
      $('mm-name').textContent = `${f.name} (${data.rows.length})`;
      showPreview();
      toast(root, `Wczytano rekordów: ${data.rows.length}. Teraz wstaw pola w treści.`);
    } catch (err) { if (request !== mergeRequest || editor.isDestroyed) return; toast(root, `Nie udało się wczytać danych: ${(err as Error).message}`); }
  });
  $('mm-field').addEventListener('click', () => {
    const current=pasteTarget(), source=merge;
    const put = (name: string) => {
      if(!name||!current()||!editor.isEditable||merge!==source)return false;
      return editor.chain().focus().insertContent({ type: 'mergeField', attrs: { name } }).run();
    };
    if (!merge.fields.length) { void dialog(root, 'Pole korespondencji', [{ label: 'Nazwa pola (nagłówek kolumny)', value: '' }]).then((r) => { const n = r?.[0]?.trim(); if (n) put(n); }); return; }
    sheet(root, 'Wstaw pole', `<div class="tpls">${merge.fields.map((f, i) => `<button type="button" data-v="${i}"><b>«${esc(f)}»</b><span>${esc((merge.rows[0]?.[f] ?? '').slice(0, 60))}</span></button>`).join('')}</div>`, (i) => { if(put(source.fields[Number(i)]!))showPreview(); });
  });
  $('mm-prev').addEventListener('change', showPreview);
  $('mm-first').addEventListener('click', () => { mergeRow--; showPreview(); });
  $('mm-next').addEventListener('click', () => { mergeRow++; showPreview(); });
  const saveMerged = async (fmt: 'docx' | 'odt') => {
    if (!merge.rows.length) { toast(root, 'Najpierw wczytaj dane (CSV, XLSX lub ODS).'); return; }
    const name = (title.value.trim() || 'Dokument').replace(/[\\/:*?"<>|]+/g, '_') + ' - seryjnie';
    const rows = merge.rows;
    try {
      let hasFields = false;
      editor.state.doc.descendants(n => { if (n.type.name === 'mergeField') hasFields = true; });
      if (!hasFields) { toast(root,'Wstaw pole korespondencji przed scaleniem.'); return; }
      const doc = refreshDocumentFields(editor.schema.nodeFromJSON(mergeDocument(editor.getJSON() as any, rows))).toJSON();
      if (fmt === 'docx') { const { exportDocx } = await import('../io/docx-export'); download(`${name}.docx`, (await exportDocx(doc, name, page)) as BlobPart, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'); }
      else { const { exportOdt } = await import('../io/odt-export'); download(`${name}.odt`, (await exportOdt(doc, name, page)) as BlobPart, 'application/vnd.oasis.opendocument.text'); }
      toast(root, `Scalono rekordów: ${rows.length}.`);
    } catch (err) { toast(root, `Błąd scalania: ${(err as Error).message}`); }
  };
  $('mm-docx').addEventListener('click', () => void saveMerged('docx'));
  $('mm-odt').addEventListener('click', () => void saveMerged('odt'));

  on('secCols', () => {
    const current=pasteTarget(), originalGap=page.colGap;
    return sheet(root, 'Kolumny zaznaczonych akapitów', `<div class="tpls">${[['1', 'Jedna', 'zdejmij kolumny z tego fragmentu'], ['2', 'Dwie', 'fragment w dwóch kolumnach'], ['3', 'Trzy', 'fragment w trzech kolumnach'], ['line', 'Linia między kolumnami', 'włącz lub wyłącz linię w tym fragmencie']].map(([v, n, d]) => `<button type="button" data-v="${v}"><b>${n}</b><span>${d}</span></button>`).join('')}</div>`, (v) => {
    if(!current()||!editor.isEditable||page.colGap!==originalGap)return;
    if(v==='line'){
      const now=toggleColumnLine(editor);
      if(now===null&&page.cols>1){page=normalizePage({...page,colLine:!page.colLine});applyPage();dirty=true;persistDraft();toast(root,page.colLine?'Włączono linię między kolumnami.':'Wyłączono linię między kolumnami.');}
      else toast(root,now===null?'Najpierw ustaw dwie lub trzy kolumny.':now?'Włączono linię między kolumnami.':'Wyłączono linię między kolumnami.');
      return;
    }
    if(!['1','2','3'].includes(v))return;
    if(setColumns(editor, Number(v), originalGap))toast(root, Number(v) > 1 ? 'Zaznaczone akapity są teraz w kolumnach.' : 'Usunięto kolumny z fragmentu.');
    else toast(root,'Nie zmieniono układu kolumn w tym zaznaczeniu.');
    });
  });
  on('orient', () => {
    const current = pasteTarget();
    return sheet(root, 'Strony pionowe i poziome', `<div class="tpls">${[['l', 'Zaznaczenie na stronie poziomej', 'zaznaczone akapity albo tabela z kursorem'], ['p', 'Zaznaczenie na stronie pionowej', 'zaznaczone akapity albo tabela z kursorem'], ['nl', 'Nowa strona pozioma', 'pusta strona za bieżącym akapitem'], ['np', 'Nowa strona pionowa', 'pusta strona za bieżącym akapitem']].map(([v, n, d]) => `<button type="button" data-v="${v}"><b>${n}</b><span>${d}</span></button>`).join('')}</div>`, (v) => {
      if (!current() || !editor.isEditable) return;
      const land = v.endsWith('l');
      if (v.length === 2) { insertOrientedPage(editor, land, page.landscape); return; }
      if (!setOrientation(editor, land, page.landscape)) toast(root, 'Ten fragment ma już takie ułożenie strony.');
    });
  });
  on('xref', () => pickRef());
  on('bm', () => showBookmarks());
  on('lof', () => {
    let has = false; editor.state.doc.descendants((nd) => { if (nd.type.name === 'lof') has = true; });
    if (has) { toast(root, 'Spis ilustracji już jest w dokumencie.'); return; }
    editor.chain().focus().insertContent({ type: 'lof' }).run();
  });
  on('bib', () => {
    editor.chain().focus().insertContent([
      { type: 'heading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Bibliografia' }] },
      { type: 'orderedList', content: [{ type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Autor, Tytuł, Wydawnictwo, rok.' }] }] }] },
    ]).run();
    toast(root, 'Wstawiono bibliografię. Pozycje możesz uzupełniać i sortować ręcznie.');
  });
  on('en', () => {
    const current=pasteTarget();
    void dialog(root, 'Przypis końcowy', [{ label: 'Treść przypisu', value: '' }]).then((r) => {
      const t = r?.[0]?.trim(); if (!t || !current() || !editor.isEditable) return;
      editor.chain().focus().insertContent({ type: 'footnote', attrs: { text: t, kind: 'end' } }).run();
    });
  });
  const EQ_HINT = 'Zapis: a/b ułamek, x^2 potęga, x_i indeks, sqrt(x) pierwiastek, alpha pi sigma… litery greckie, <= >= != +-';
  const editEq = (pos: number | null, cur: string) => {
    const current = pasteTarget();
    void dialog(root, 'Równanie', [{ label: EQ_HINT, value: cur }]).then((r) => {
      if (r == null || !current()) return;
      const t = r[0].trim();
      if (pos == null) { if (t) editor.chain().focus().insertContent({ type: 'equation', attrs: { src: t } }).run(); return; }
      const node = editor.state.doc.nodeAt(pos); if (!node) return;
      const tr = editor.state.tr;
      if (!t) tr.delete(pos, pos + node.nodeSize); else tr.setNodeMarkup(pos, undefined, { src: t });
      editor.view.dispatch(tr);
    });
  };
  const pickShape = () => sheet(root, 'Kształty', `<div class="shape-pick">${SHAPE_LIST.map(([k, l]) => `<button type="button" data-v="${k}" title="${esc(T(l))}" aria-label="${esc(T(l))}"><svg viewBox="-6 -6 112 112" width="38" height="38" aria-hidden="true">${k === 'line' ? '<path d="M0 50L100 50" stroke="#dd6b20" stroke-width="6"/>' : k === 'ellipse' ? '<ellipse cx="50" cy="50" rx="50" ry="38"/>' : k === 'rect' || k === 'roundRect' ? `<rect y="14" width="100" height="72" rx="${k === 'rect' ? 0 : 16}"/>` : `<path d="${shapeSvg({ prst: k, w: 100, h: 100, wrap: 'none' })}"/>`}</svg></button>`).join('')}</div>`, (k) => insertShape(editor, k));
  const chartDialog = () => void editDocChart(editor, root, Math.floor(printableArea(page).w));
  on('shape', pickShape); on('tbox', () => insertTextBox(editor)); on('chart', chartDialog);
  editor.view.dom.addEventListener('paker:chart', chartDialog);
  on('eq', () => {
    const sel = editor.state.selection as any;
    if (sel.node?.type.name === 'equation') editEq(sel.from, String(sel.node.attrs.src));
    else editEq(null, '');
  });
  $('sheet').addEventListener('dblclick', (e) => {
    const el = (e.target as HTMLElement).closest('.eq'); if (!el) return;
    const pos = editor.view.posAtDOM(el, 0);
    const node = editor.state.doc.nodeAt(pos);
    if (node?.type.name === 'equation') editEq(pos, String(node.attrs.src));
  });
  on('fn', () => {
    const current=pasteTarget();
    void dialog(root, 'Przypis dolny', [{ label: 'Treść przypisu', value: '' }]).then((r) => {
      const t = r?.[0]?.trim(); if (!t || !current() || !editor.isEditable) return;
      editor.chain().focus().insertContent({ type: 'footnote', attrs: { text: t } }).run();
    });
  });
  // ---------- komentarze
  const cmtMarks = () => {
    const out: { id: string; from: number; to: number; text: string; author: string; date: string }[] = [];
    editor.state.doc.descendants((n, pos) => {
      for (const m of n.marks) if (m.type.name === 'comment') {
        const ex = out.find((o) => o.id === m.attrs.id && o.to === pos);
        if (ex) ex.to = pos + n.nodeSize; else out.push({ id: m.attrs.id, from: pos, to: pos + n.nodeSize, text: m.attrs.text, author: m.attrs.author, date: m.attrs.date });
      }
    });
    return out;
  };
  const removeComment = (id: string) => {
    const tr = editor.state.tr; const mt = editor.schema.marks.comment;
    for (const o of cmtMarks().filter((x) => x.id === id)) tr.removeMark(o.from, o.to, mt);
    editor.view.dispatch(tr);
  };
  let cmtOpen = false;
  const renderComments = () => {
    const list = cmtMarks(); const seen = new Set<string>(); const uniq = list.filter((o) => !seen.has(o.id) && seen.add(o.id));
    const el = $('cmtlist');
    el.hidden = !(cmtOpen || uniq.length) ? true : !cmtOpen && !uniq.length;
    if (!cmtOpen && !uniq.length) { el.hidden = true; return; }
    el.hidden = !cmtOpen;
    const chs = listChanges(editor.state.doc);
    const chHtml = `<div class="cmt-h" style="margin-top:12px">Zmiany (${chs.length})</div>` + (chs.length ? `<div class="cmt-b"><button data-a="acc-all">Akceptuj wszystkie</button><button data-a="rej-all">Odrzuć wszystkie</button></div>` : '<div class="cmt-e">Brak śledzonych zmian. Włącz „Śledź zmiany”, aby je rejestrować.</div>') +
      chs.map((c) => `<div class="cmt-i chg-i ${c.kind}" data-k="${esc(c.kind + c.id)}"><div class="cmt-a">${c.kind === 'ins' ? 'Wstawiono' : 'Usunięto'} · ${esc(c.author || 'Autor')}${c.date ? ' · ' + esc(new Date(c.date).toLocaleDateString('pl-PL')) : ''}</div><div class="cmt-t">„${esc(c.text.slice(0, 80))}”</div><div class="cmt-b"><button data-a="acc">Akceptuj</button><button data-a="rej">Odrzuć</button></div></div>`).join('');
    el.innerHTML = `<div class="cmt-h">Komentarze (${uniq.length})</div>` + (uniq.map((o) => `<div class="cmt-i" data-id="${esc(o.id)}"><div class="cmt-a">${esc(o.author || 'Autor')}${o.date ? ' · ' + esc(new Date(o.date).toLocaleDateString('pl-PL')) : ''}</div><div class="cmt-q">„${esc(editor.state.doc.textBetween(o.from, Math.min(o.to, o.from + 60), ' '))}”</div><div class="cmt-t">${esc(o.text)}</div><div class="cmt-b"><button data-a="edit">Edytuj</button><button data-a="del">Usuń</button></div></div>`).join('') || '<div class="cmt-e">Brak komentarzy. Zaznacz tekst i kliknij 💬.</div>') + chHtml;
  };
  editor.on('update', renderComments);
  $('cmtlist').addEventListener('click', (e) => {
    const t = e.target as HTMLElement; const act = t.closest<HTMLElement>('button')?.dataset.a;
    if (act === 'acc-all' || act === 'rej-all') { resolveChanges(editor, null, act === 'acc-all'); return; }
    const item = t.closest<HTMLElement>('.cmt-i'); if (!item) return;
    if (item.dataset.k) {
      if (act === 'acc' || act === 'rej') { resolveChanges(editor, [item.dataset.k], act === 'acc'); return; }
      const c = listChanges(editor.state.doc).find((x) => x.kind + x.id === item.dataset.k);
      if (c) editor.chain().focus().setTextSelection({ from: c.ranges[0][0], to: c.ranges[c.ranges.length - 1][1] }).scrollIntoView().run();
      return;
    }
    const id = item.dataset.id!; const o = cmtMarks().find((x) => x.id === id); if (!o) return;
    const a = t.closest<HTMLElement>('button')?.dataset.a;
    if (a === 'del') { removeComment(id); return; }
    if (a === 'edit') { editComment(o); return; }
    editor.chain().focus().setTextSelection({ from: o.from, to: o.to }).scrollIntoView().run();
  });
  function editComment(o: { id: string; from: number; to: number; text: string; author: string; date: string }) {
    const doc=editor.state.doc;
    void dialog(root, 'Komentarz (puste = usuń)', [{ label: 'Treść', value: o.text }]).then((r) => {
      if (r == null || editor.isDestroyed || !root.isConnected || !editor.isEditable || editor.state.doc!==doc) return; const t = r[0].trim();
      if (!t) { removeComment(o.id); return; }
      const tr = editor.state.tr; const mt = editor.schema.marks.comment;
      for (const x of cmtMarks().filter((m) => m.id === o.id)) { tr.removeMark(x.from, x.to, mt); tr.addMark(x.from, x.to, mt.create({ id: o.id, text: t, author: o.author, date: o.date })); }
      editor.view.dispatch(tr);
    });
  }
  const addComment = () => {
    const { from, to, empty } = editor.state.selection;
    if (empty) { toast(root, 'Zaznacz fragment tekstu, który chcesz skomentować.'); return; }
    const current = pasteTarget();
    let author = ''; try { author = localStorage.getItem('obp.author') ?? ''; } catch { /* brak */ }
    void dialog(root, 'Nowy komentarz', [{ label: 'Treść komentarza', value: '' }, { label: 'Autor', value: author || 'Autor' }]).then((r) => {
      const t = r?.[0]?.trim(); if (!t || !current()) return;
      const au = (r![1] ?? '').trim() || 'Autor'; try { localStorage.setItem('obp.author', au); } catch { /* brak */ }
      const mt = editor.schema.marks.comment;
      editor.view.dispatch(editor.state.tr.addMark(from, to, mt.create({ id: 'c' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), text: t, author: au, date: new Date().toISOString() })));
      cmtOpen = true; renderComments();
    });
  };
  on('cmt', addComment);
  on('author', () => {
    let au = ''; try { au = localStorage.getItem('obp.author') ?? ''; } catch { /* brak */ }
    void dialog(root, 'Autor komentarzy i zmian', [{ label: 'Imię i nazwisko', value: au || 'Autor' }]).then((r) => {
      const n = r?.[0]?.trim(); if (!n) return;
      try { localStorage.setItem('obp.author', n); } catch { /* brak */ }
      const s = trackSt(); if (s) s.author = n;
      toast(root, `Autor: ${n}.`);
    });
  });
  const trackSt = () => (editor.storage as any).trackChanges as { enabled: boolean; author: string };
  const toggleTrack = () => {
    const s = trackSt(); s.enabled = !s.enabled;
    if (s.enabled) { try { s.author = localStorage.getItem('obp.author') || 'Autor'; } catch { s.author = 'Autor'; } cmtOpen = true; }
    $('track').classList.toggle('active', s.enabled); renderComments();
    toast(root, s.enabled ? `Śledzenie zmian włączone (autor: ${s.author}).` : 'Śledzenie zmian wyłączone.');
  };
  on('track', toggleTrack);
  const toggleTrackShortcut = (e: KeyboardEvent) => {
    if (e.ctrlKey && e.shiftKey && e.key.toLowerCase() === 'e') { e.preventDefault(); toggleTrack(); }
  };
  document.addEventListener('keydown', toggleTrackShortcut);
  window.addEventListener('paker:leave', () => document.removeEventListener('keydown', toggleTrackShortcut), {once:true});
  on('cmtpanel', () => { cmtOpen = !cmtOpen; renderComments(); });
  renderComments();
  on('strike', () => editor.chain().toggleStrike().run());
  on('sup', () => editor.chain().toggleSuperscript().run());
  on('sub', () => editor.chain().toggleSubscript().run());
  on('al-left', () => editor.chain().setTextAlign('left').run());
  on('al-center', () => editor.chain().setTextAlign('center').run());
  on('al-right', () => editor.chain().setTextAlign('right').run());
  on('al-justify', () => editor.chain().setTextAlign('justify').run());
  on('indent', () => changeIndent(editor, 1));
  on('outdent', () => changeIndent(editor, -1));
  $<HTMLSelectElement>('lh').addEventListener('change', (e) => {
    const v = (e.target as HTMLSelectElement).value;
    setPara(editor, () => ({ lineHeight: v || null }));
    editor.view.focus();
  });
  const syncLh = () => { const v = String(editor.state.selection.$from.parent.attrs.lineHeight ?? ''); $<HTMLSelectElement>('lh').value = SPACINGS.includes(v) ? v : ''; };
  editor.on('selectionUpdate', syncLh); editor.on('update', syncLh);
  const paraDialog = async () => {
    const current = pasteTarget();
    const c = currentPara(editor);
    const pl = (v: number) => String(v).replace('.', ',');
    const r = await dialog(root, 'Akapit', [
      { label: 'Odstęp przed (pt)', value: pl(c.spaceBefore) }, { label: 'Odstęp po (pt)', value: pl(c.spaceAfter) },
      { label: 'Interlinia (np. 1,5 · 14pt dokładnie · min14pt)', value: c.lineHeight.replace('.', ',') },
      { label: 'Wcięcie z lewej (cm)', value: pl(c.indentLeft) }, { label: 'Wcięcie z prawej (cm)', value: pl(c.indentRight) },
      { label: 'Pierwszy wiersz (cm, ujemne = wysunięcie)', value: pl(c.indentFirst) },
    ]);
    if (!r || !current() || !editor.isEditable) return;
    const before = [c.spaceBefore, c.spaceAfter, c.lineHeight, c.indentLeft, c.indentRight, c.indentFirst];
    const limits: [number, number][] = [[0, 300], [0, 300], [0, 0], [0, 15], [0, 15], [-10, 15]];
    const change: ParaFmt = {};
    for (let i = 0; i < PARA_KEYS.length; i++) {
      const k = PARA_KEYS[i];
      const raw = r[i].trim().replace(',', '.').replace(/\s+/g, '');
      if (raw === String(before[i]).replace(',', '.')) continue; // bez zmian – nie nadpisujemy
      if (!raw) { change[k] = null; continue; }
      if (k === 'lineHeight') { if (parseLine(raw)) change[k] = raw; else toast(root, `Nieprawidłowa interlinia: ${r[i]}`); continue; }
      const n = Number(raw);
      if (isFinite(n)) (change as any)[k] = Math.min(limits[i][1], Math.max(limits[i][0], n));
    }
    if (Object.keys(change).length) setPara(editor, () => change);
    editor.view.focus();
  };
  on('para', () => void paraDialog());
  on('ul', () => editor.chain().toggleBulletList().run());
  on('ol', () => editor.chain().toggleOrderedList().run());
  on('quote', () => editor.chain().toggleBlockquote().run());
  on('hr', () => editor.chain().setHorizontalRule().run());
  on('clear', () => {
    const chain = editor.chain();
    for (const mark of ['bold','italic','underline','strike','superscript','subscript','highlight','textStyle','characterFormat','code']) {
      if (editor.schema.marks[mark]) chain.unsetMark(mark);
    }
    chain.run();
  });
  // ---------- codzienne funkcje (jak w LibreOffice i Dokumentach Google)
  on('printbtn', () => void save('print'));
  on('task', () => editor.chain().toggleList('taskList', 'taskItem').run());
  const curPt = () => sizeToPt(editor.getAttributes('textStyle').fontSize) ?? Number(DEFAULT_SIZE);
  $('fsup').addEventListener('click', () => stepFontSize(editor, 1, curPt()));
  $('fsdown').addEventListener('click', () => stepFontSize(editor, -1, curPt()));
  const painter = mountFormatPainter(editor, $('paint'), (on) => { if (on) toast(root, 'Zaznacz tekst, który ma dostać to formatowanie (Esc – koniec).'); });
  const outline = mountOutline(editor, $('canvas'), () => { outline.set(false); setPref(OUTLINE_KEY, false); });
  outline.set(pref(OUTLINE_KEY, false));
  const caseTo = (m: CaseMode) => () => { changeCase(editor, m); editor.view.focus(); };
  const spaceToggle = (k: 'spaceBefore' | 'spaceAfter', add: number) => () => { const on = currentPara(editor)[k] > 0; setPara(editor, () => ({ [k]: on ? 0 : add })); editor.view.focus(); };
  const insText = (t: string) => () => { editor.chain().focus().insertContent({ type: 'text', text: t }).run(); };
  const onDailyKey = (e: KeyboardEvent) => {
    if (!root.isConnected || !(e.ctrlKey || e.metaKey) || e.altKey) return;
    if (e.shiftKey && (e.code === 'Period' || e.code === 'Comma')) { e.preventDefault(); stepFontSize(editor, e.code === 'Period' ? 1 : -1, curPt()); }
    else if (!e.shiftKey && e.key.toLowerCase() === 'k') { e.preventDefault(); $('link').click(); }
  };
  document.addEventListener('keydown', onDailyKey);
  window.addEventListener('paker:leave', () => document.removeEventListener('keydown', onDailyKey), { once: true });
  on('t-row', () => editor.chain().addRowAfter().run());
  on('t-col', () => editor.chain().addColumnAfter().run());
  on('t-delrow', () => editor.chain().deleteRow().run());
  on('t-delcol', () => editor.chain().deleteColumn().run());
  on('t-merge', () => editor.chain().mergeCells().run());
  on('t-split', () => editor.chain().splitCell().run());
  $<HTMLInputElement>('t-bg').addEventListener('input', (e) => { editor.chain().focus().setCellAttribute('bg', (e.target as HTMLInputElement).value).run(); });
  on('t-valign', () => {
    const current=editor.getAttributes('tableCell').valign??editor.getAttributes('tableHeader').valign??'top';
    editor.chain().focus().setCellAttribute('valign',current==='top'?'center':current==='center'?'bottom':'top').run();
  });
  on('t-nobg', () => editor.chain().focus().setCellAttribute('bg', null).run());
  on('t-bd', () => { const a = editor.getAttributes('tableCell').bd ?? editor.getAttributes('tableHeader').bd; editor.chain().focus().setCellAttribute('bd', a === 'none' ? null : 'none').run(); });
  const imageArea = () => {
    const { $from } = editor.state.selection;
    const block = editor.view.domAtPos($from.pos).node;
    const parent = block instanceof HTMLElement ? block : block.parentElement;
    const paragraph = parent?.closest('p,h1,h2,h3,h4,h5,h6');
    // clientWidth is independent of browser zoom and includes the actual
    // column or table cell constraints.
    return paragraph?.clientWidth || printableArea(page).w;
  };
  const imgW = (frac: number) => { const w = Math.round(imageArea() * frac); editor.chain().focus().updateAttributes('image', { width: w, height: null }).run(); };
  on('i-s', () => imgW(0.25)); on('i-m', () => imgW(0.5)); on('i-l', () => imgW(1));
  on('i-inl', () => editor.chain().focus().updateAttributes('image', { wrap: null }).run());
  on('i-left', () => editor.chain().focus().updateAttributes('image', { wrap: 'left' }).run());
  on('i-right', () => editor.chain().focus().updateAttributes('image', { wrap: 'right' }).run());
  on('t-head', () => editor.chain().toggleHeaderRow().run());
  on('t-del', () => editor.chain().deleteTable().run());
  on('image', () => $<HTMLInputElement>('imginput').click());
  $<HTMLInputElement>('imginput').addEventListener('change', (e) => {
    const f = (e.target as HTMLInputElement).files?.[0];
    if (f) void insertImage(f);
    (e.target as HTMLInputElement).value = '';
  });
  $('link').addEventListener('click', async () => {
    const current = pasteTarget();
    const prev = editor.getAttributes('link').href ?? 'https://';
    const r = await dialog(root, 'Łącze', [{ label: 'Adres URL (puste = usuń łącze)', value: prev }]);
    if (!r || !current()) return;
    const url = r[0].trim();
    if (!url || url === 'https://') editor.chain().focus().extendMarkRange('link').unsetLink().run();
    else if (/^(https?:|mailto:|tel:|#)/i.test(url)) editor.chain().focus().extendMarkRange('link').setLink({ href: url }).run();
    else editor.chain().focus().extendMarkRange('link').setLink({ href: 'https://' + url }).run();
  });
  $('table').addEventListener('click', async () => {
    const current = pasteTarget();
    const r = await dialog(root, 'Wstaw tabelę', [{ label: 'Wiersze', value: '3', type: 'number' }, { label: 'Kolumny', value: '3', type: 'number' }]);
    if (!r || !current()) return;
    const rows = Number(r[0]), cols = Number(r[1]);
    if (!r.every(v => /^\d+$/.test(v.trim())) || !Number.isInteger(rows) || !Number.isInteger(cols) || rows < 1 || rows > 50 || cols < 1 || cols > 20) {
      toast(root, 'Wpisz całkowitą liczbę wierszy (1–50) i kolumn (1–20).'); return;
    }
    editor.chain().focus().insertTable({ rows, cols, withHeaderRow: true }).run();
  });

  // ---------- własne style akapitów (formatowanie zapamiętane z zaznaczenia)
  interface MyStyle { name: string; attrs: Record<string, any>; align?: string; b?: boolean; i?: boolean; u?: boolean; color?: string; font?: string; size?: string }
  const STYLES_KEY = 'obp-my-styles';
  const loadStyles = (): MyStyle[] => {
    try {
      const value: unknown = JSON.parse(localStorage.getItem(STYLES_KEY) ?? '[]');
      if (!Array.isArray(value)) return [];
      return value.filter((s): s is MyStyle => !!s && typeof s.name === 'string' && !!s.name.trim() &&
        !!s.attrs && typeof s.attrs === 'object' && !Array.isArray(s.attrs));
    } catch { return []; }
  };
  const saveStyles = (l: MyStyle[]) => { try { localStorage.setItem(STYLES_KEY, JSON.stringify(l)); } catch { /* brak miejsca */ } fillStyles(); };
  let displayedStyles: MyStyle[] = [];
  function fillStyles() {
    const sel = $<HTMLSelectElement>('mystyle');
    displayedStyles = loadStyles();
    sel.classList.toggle('tb-extra', !displayedStyles.length); // lista pojawia się po zapisaniu własnego stylu
    sel.innerHTML = '<option value="">Moje style…</option>' + displayedStyles.map((x, i) => `<option value="${i}">${esc(x.name)}</option>`).join('');
  }
  fillStyles();
  function setListStyle(ls: string | null) {
    if (!editor.isActive('orderedList')) editor.chain().focus().toggleOrderedList().run();
    editor.chain().focus().updateAttributes('orderedList', { ls }).run();
  }
  async function saveMyStyle() {
    const current = pasteTarget(false);
    const pa = editor.isActive('heading') ? editor.getAttributes('heading') : editor.getAttributes('paragraph');
    const attrs: Record<string, any> = {};
    for (const k of ['spaceBefore', 'spaceAfter', 'lineHeight', 'indentLeft', 'indentRight', 'indentFirst']) if (pa[k] != null) attrs[k] = pa[k];
    const ts = editor.getAttributes('textStyle');
    const snapshot: Omit<MyStyle,'name'> = { attrs, align: pa.textAlign && pa.textAlign !== 'left' ? pa.textAlign : undefined, b: editor.isActive('bold') || undefined, i: editor.isActive('italic') || undefined, u: editor.isActive('underline') || undefined, color: ts.color || undefined, font: ts.fontFamily || undefined, size: ts.fontSize || undefined };
    const previous = loadStyles();
    const r = await dialog(root, 'Zapisz styl z zaznaczenia', [{ label: 'Nazwa stylu', value: '' }]);
    const name = r?.[0]?.trim(); if (!name || !current()) return;
    const latest = loadStyles(), original = previous.find(x=>x.name===name);
    if(JSON.stringify(latest.find(x=>x.name===name))!==JSON.stringify(original)){toast(root,'Styl został zmieniony. Spróbuj ponownie.');return;}
    const st: MyStyle = { name, ...snapshot };
    const l = latest.filter((x) => x.name !== name); l.push(st); saveStyles(l);
    toast(root, `Zapisano styl „${name}”`);
  }
  function applyMyStyle(st: MyStyle) {
    const { from, to, empty } = editor.state.selection;
    const $f = editor.state.selection.$from;
    const a = empty ? $f.start() : from, b = empty ? $f.end() : to;
    const blank: Record<string, any> = { sname: st.name, spaceBefore: null, spaceAfter: null, lineHeight: null, indentLeft: null, indentRight: null, indentFirst: null, ...st.attrs };
    const c = editor.chain().focus();
    c.updateAttributes('paragraph', blank).updateAttributes('heading', blank);
    c.setTextAlign(st.align ?? 'left');
    c.setTextSelection({ from: a, to: Math.max(a, b) });
    st.b ? c.setBold() : c.unsetBold(); st.i ? c.setItalic() : c.unsetItalic(); st.u ? c.setUnderline() : c.unsetUnderline();
    st.color ? c.setColor(st.color) : c.unsetColor(); st.font ? c.setFontFamily(st.font) : c.unsetFontFamily(); st.size ? c.setFontSize(st.size) : c.unsetFontSize();
    c.setTextSelection(empty ? from : { from, to }).run();
  }
  $<HTMLSelectElement>('mystyle').addEventListener('change', (e) => {
    const sel = e.target as HTMLSelectElement; const displayed = sel.value === '' ? undefined : displayedStyles[Number(sel.value)]; sel.value = '';
    if (!displayed) return;
    const st = loadStyles().find(x => x.name === displayed.name && JSON.stringify(x) === JSON.stringify(displayed));
    if (!st) { fillStyles(); toast(root,'Lista stylów została zmieniona. Wybierz styl ponownie.'); return; }
    applyMyStyle(st);
  });
  async function deleteMyStyle() {
    const l = loadStyles(); if (!l.length) { toast(root, 'Brak własnych stylów'); return; }
    const r = await dialog(root, 'Usuń własny styl', [{ label: `Nazwa stylu (${l.map((x) => x.name).join(', ')})`, value: '' }]);
    const name = r?.[0]?.trim(); if (!name) return;
    const original = l.find(x => x.name === name), latest = loadStyles();
    if (!original || !latest.some(x => x.name === name && JSON.stringify(x) === JSON.stringify(original))) return;
    saveStyles(latest.filter(x => x.name !== name || JSON.stringify(x) !== JSON.stringify(original)));
  }
  $<HTMLSelectElement>('style').addEventListener('change', (e) => {
    const v = (e.target as HTMLSelectElement).value;
    const c = editor.chain().focus();
    if (v === 'p' || v === 'title' || v === 'subtitle') c.setParagraph().updateAttributes('paragraph', { pstyle: v === 'p' ? null : v }).run(); else c.setHeading({ level: Number(v) as 1 | 2 | 3 | 4 | 5 | 6 }).run();
  });
  $<HTMLSelectElement>('font').addEventListener('change', (e) => {
    const v = (e.target as HTMLSelectElement).value;
    const c = editor.chain().focus();
    if (v) c.setFontFamily(v).run(); else c.unsetFontFamily().run();
  });
  $<HTMLSelectElement>('size').addEventListener('change', (e) => {
    const v = (e.target as HTMLSelectElement).value;
    const c = editor.chain().focus();
    if (Number.isFinite(Number(v)) && Number(v) > 0) c.setFontSize(`${v}pt`).run();
  });
  $<HTMLInputElement>('color').addEventListener('input', (e) => editor.chain().focus().setColor((e.target as HTMLInputElement).value).run());
  $<HTMLInputElement>('hilite').addEventListener('input', (e) => editor.chain().focus().setHighlight({ color: (e.target as HTMLInputElement).value }).run());

  // ---------- pasek menu
  const press = (id: string) => () => $(id).click();
  const zoomBy = (v: number | null) => { const z = $<HTMLInputElement>('zoom'); z.value = String(v === null ? 100 : Number(z.value) + v); z.dispatchEvent(new Event('input')); };
  const paste = async (plain: boolean) => {
    editor.commands.focus();
    try {
      const clipboard = navigator.clipboard;
      const active = pasteTarget();
      const event = new Event('paste') as ClipboardEvent;
      if (!plain && clipboard?.read) {
        try {
          const items = await clipboard.read();
          const rich = items.find(it => it.types.includes('text/html'));
          if (rich) {
            const html = await (await rich.getType('text/html')).text();
            if (!active()) return;
            if (html.trim() && editor.view.pasteHTML(html,event)) return;
          }
          const picture = items.find(it => it.types.includes('image/png'));
          if (picture) {
            const file = await picture.getType('image/png');
            if (active()) await insertImage(file);
            return;
          }
        } catch { /* Older browsers may only grant readText. */ }
      }
      if (!active()) return;
      const text = await clipboard.readText();
      if (!text || !active()) return;
      const table = !plain && calcTable(text);
      if (table) editor.view.pasteHTML(table,event);
      else editor.view.pasteText(text,event);
    } catch { toast(root, 'Nie udało się odczytać schowka — użyj Ctrl+V.'); }
  };
  const inTable = { disabled: () => !editor.isActive('table') };
  const mark = (name: string, attrs?: Record<string, unknown>) => ({ checked: () => editor.isActive(name, attrs) });
  const chain = (f: (c: ReturnType<typeof editor.chain>) => { run: () => boolean }) => () => { f(editor.chain().focus()).run(); };
  const CHARS = '§ ° ± × ÷ ≈ ≠ ≤ ≥ → ← ↑ ↓ • … – — „ ” « » € £ ¥ © ® ™ ½ ¼ ¾ ² ³ µ Ω π Σ √ ∞ ✓ ✗ ★ ☎ ✉ № ‰'.split(' ');
  const pickCharacter = (emoji:boolean) => {
    const active=pasteTarget(), options=emoji?EMOJI:CHARS;
    return sheet(root,emoji?'Emoji':'Znak specjalny',`<div class="chargrid${emoji?' emoji':''}">${options.map(c=>`<button type="button" data-v="${esc(c)}">${esc(c)}</button>`).join('')}</div>`,c=>{
      if(active()&&editor.isEditable&&options.includes(c))editor.chain().focus().insertContent({type:'text',text:c}).run();
    });
  };
  const autoSt = () => (editor.storage as unknown as { autoCorrect: { enabled: boolean } }).autoCorrect;
  const pickTemplate = () => sheet(root, 'Nowy z szablonu', `<div class="tpls">${TEMPLATES.map((x) => `<button type="button" data-v="${x.id}"><b>${esc(x.name)}</b><span>${esc(x.desc)}</span></button>`).join('')}</div>`, (id) => {
    const tpl = TEMPLATES.find((x) => x.id === id);
    if (!tpl || (dirty && !confirm('Są niezapisane zmiany. Utworzyć dokument z szablonu?'))) return;
    fileOpens.invalidate();
    saves.reset(); page = defaultPage(); applyPage(); setHtml(tpl.html); title.value = tpl.name; dirty = false;
  });
  mountImageResize(editor, imageArea);
  mountContextMenu(editor, { root, get pageW() { return imageArea(); }, paste, press: (id) => press(id === 'caption' ? 'cap' : id)(), addComment });
  mountMenuBar(root.querySelector('.toolbar')!, [
    ['Plik', [
      item('Nowy', press('new')), item('Nowy z szablonu…', () => pickTemplate()), item('Otwórz…', press('open'), 'Ctrl+O'), item('Zapisz', () => void save(lastFmt, download, true), 'Ctrl+S'), '-',
      item('Zapisz jako Word (.docx)', () => void save('docx')), item('Zapisz jako OpenDocument (.odt)', () => void save('odt')),
      item('Zapisz jako stronę HTML', () => void save('html')), item('Zapisz jako tekst (.txt)', () => void save('txt')), '-',
      item('Układ strony…', press('pagesetup')), item('Drukuj…', () => void save('print'), 'Ctrl+P'), item('Udostępnij…', press('share')),
    ]],
    ['Edycja', [
      item('Cofnij', press('undo'), 'Ctrl+Z'), item('Ponów', press('redo'), 'Ctrl+Y'), '-',
      item('Wytnij', () => { editor.commands.focus(); document.execCommand('cut'); }, 'Ctrl+X'), item('Kopiuj', () => { editor.commands.focus(); document.execCommand('copy'); }, 'Ctrl+C'),
      item('Wklej', () => void paste(false), 'Ctrl+V'), item('Wklej bez formatowania', () => void paste(true), 'Ctrl+Shift+V'),
      item('Zaznacz wszystko', chain((c) => c.selectAll()), 'Ctrl+A'), '-',
      item('Przenieś akapit w górę', () => { moveBlock(editor, -1); }, 'Alt+Shift+↑'), item('Przenieś akapit w dół', () => { moveBlock(editor, 1); }, 'Alt+Shift+↓'), '-',
      item('Znajdź i zamień…', press('find'), 'Ctrl+H'), '-',
      item('Śledź zmiany', press('track'), 'Ctrl+Shift+E', { checked: () => trackSt().enabled }),
      item('Akceptuj wszystkie zmiany', () => { resolveChanges(editor, null, true); renderComments(); }),
      item('Odrzuć wszystkie zmiany', () => { resolveChanges(editor, null, false); renderComments(); }),
    ]],
    ['Widok', [
      allToolsItem(root),
      item('Linijka', () => { ruler!.set(!ruler!.shown); setPref(RULER_KEY, ruler!.shown); }, '', { checked: () => !!ruler?.shown }),
      item('Konspekt dokumentu', () => { outline.set(!outline.shown); setPref(OUTLINE_KEY, outline.shown); }, '', { checked: () => outline.shown }),
      item('Znaki niedrukowane (¶, spacje, tabulatory)', () => toggleFormattingMarks(editor), 'Ctrl+F10', { checked: () => marksShown(editor) }),
      item('Widok roboczy (bez marginesów)', () => { root.querySelector('.writer')!.classList.toggle('draft'); scheduleMarks(); }, '', { checked: () => !!root.querySelector('.writer.draft') }),
      item('Komentarze i zmiany', press('cmtpanel')), '-',
      item('Powiększ', () => zoomBy(10)), item('Pomniejsz', () => zoomBy(-10)), item('Rozmiar 100%', () => zoomBy(null)), '-',
      item('Pełny ekran', () => { void (document.fullscreenElement ? document.exitFullscreen() : document.documentElement.requestFullscreen()); }, 'F11'),
    ]],
    ['Wstaw', [
      item('Podział strony', () => { insertPageBreak(editor); }, 'Ctrl+Enter', { disabled: () => editor.isActive('table') }), '-',
      item('Obraz…', press('image')), item('Tabela…', press('table')), item('Wykres…', chartDialog), item('Kształt…', pickShape), item('Pole tekstowe', () => { insertTextBox(editor); }), item('Łącze…', press('link')), item('Linia pozioma', press('hr')), '-',
      item('Komentarz', press('cmt'), 'Ctrl+Alt+M'), item('Równanie…', press('eq')), item('Przypis dolny…', press('fn')), item('Przypis końcowy…', press('en')), item('Ustawienia przypisów dolnych…', ()=>void editNoteSettings('foot')), item('Ustawienia przypisów końcowych…', ()=>void editNoteSettings('end')), item('Podpis…', press('cap')), item('Zakładki…', press('bm')), item('Odsyłacz…', press('xref')), '-',
      item('Strona tytułowa…', press('titlepage')), item('Spis treści', press('toc')), item('Spis ilustracji', press('lof')), item('Bibliografia', press('bib')), '-',
      item('Tabulator', insText('\t'), 'Tab'), item('Podział wiersza (w tym samym akapicie)', chain((c) => c.setHardBreak()), 'Shift+Enter'), item('Spacja nierozdzielająca', insText('\u00a0'), 'Ctrl+Shift+Spacja'),
      item('Lista zadań (pola wyboru)', press('task'), 'Ctrl+Shift+9'),
      item('Formularz: lista wyboru…', () => void insertControl(editor, root, 'dropdown')), item('Formularz: pole wyboru', () => void insertControl(editor, root, 'checkbox')), item('Formularz: data', () => void insertControl(editor, root, 'date')), item('Formularz: pole do wpisania', () => void insertControl(editor, root, 'text')),
      item('Emoji…', () => pickCharacter(true)),
      item('Znak specjalny…', () => pickCharacter(false)),
      item('Dzisiejsza data', () => { editor.chain().focus().insertContent({ type: 'text', text: new Date().toLocaleDateString('pl-PL') }).run(); }),
      item('Nagłówek i stopka…', press('pagesetup')),
    ]],
    ['Format', [
      item('Pogrubienie', press('bold'), 'Ctrl+B', mark('bold')), item('Pochylenie', press('italic'), 'Ctrl+I', mark('italic')), item('Podkreślenie', press('underline'), 'Ctrl+U', mark('underline')),
      item('Przekreślenie', press('strike'), 'Ctrl+Shift+S', mark('strike')), item('Indeks górny', press('sup'), 'Ctrl+.', mark('superscript')), item('Indeks dolny', press('sub'), 'Ctrl+,', mark('subscript')),
      item('Dodatkowy format znaków…', () => void editCharacterFormat(editor,root,pasteTarget())), '-',
      item('Zwiększ rozmiar czcionki', press('fsup'), 'Ctrl+Shift+.'), item('Zmniejsz rozmiar czcionki', press('fsdown'), 'Ctrl+Shift+,'),
      item('Kopiuj formatowanie (pędzel)', () => painter.toggle(), '', { checked: () => painter.active() }),
      item('Bez zakreślenia', chain((c) => c.unsetHighlight())), item('Kolor tekstu: automatyczny', chain((c) => c.unsetColor())), '-',
      item('WIELKIE LITERY', caseTo('upper')), item('małe litery', caseTo('lower')), item('Każde Słowo Wielką', caseTo('title')), item('Jak w zdaniu', caseTo('sentence')), item('zAMIEŃ wIELKOŚĆ lITER', caseTo('toggle')), '-',
      item('Wyrównaj do lewej', press('al-left'), 'Ctrl+L'), item('Wyśrodkuj', press('al-center'), 'Ctrl+E'), item('Wyrównaj do prawej', press('al-right'), 'Ctrl+R'), item('Wyjustuj', press('al-justify'), 'Ctrl+J'), '-',
      item('Akapit…', press('para')),
      item('Kierunek akapitu…', () => void editParagraphDirection(editor,root)),
      item('Tło akapitu…', () => void editParagraphBackground(editor,root)),
      item('Obramowanie akapitu…', () => void editParagraphFrame(editor,root)),
      item('Kontrola wdów i sierot…', () => void editParagraphWidows(editor,root)),
      item('Odstępy akapitów tego samego stylu…', () => void editParagraphContextSpacing(editor,root)),
      item('Odstęp przed akapitem', spaceToggle('spaceBefore', 12), '', { checked: () => currentPara(editor).spaceBefore > 0 }),
      item('Odstęp po akapicie', spaceToggle('spaceAfter', 8), '', { checked: () => currentPara(editor).spaceAfter > 0 }), item('Zwiększ wcięcie', press('indent'), 'Ctrl+]'), item('Zmniejsz wcięcie', press('outdent'), 'Ctrl+['), '-',
      item('Lista punktowana', press('ul'), 'Ctrl+Shift+8', mark('bulletList')), item('Lista numerowana', press('ol'), 'Ctrl+Shift+7', mark('orderedList')), item('Lista zadań', press('task'), 'Ctrl+Shift+9', mark('taskList')),
      item('Numeracja: 1. a. i.', () => setListStyle(null)), item('Numeracja wielopoziomowa: 1. 1.1. 1.1.1.', () => setListStyle('legal')), item('Numeracja konspektu: I. A. 1. a.', () => setListStyle('outline')), '-',
      item('Wyczyść formatowanie', press('clear')),
    ]],
    ['Style', [
      item('Tekst', chain((c) => c.setParagraph().updateAttributes('paragraph', { pstyle: null })), '', { checked: () => editor.isActive('paragraph') && !editor.getAttributes('paragraph').pstyle }),
      item('Tytuł', chain((c) => c.setParagraph().updateAttributes('paragraph', { pstyle: 'title' })), '', mark('paragraph', { pstyle: 'title' })),
      item('Podtytuł', chain((c) => c.setParagraph().updateAttributes('paragraph', { pstyle: 'subtitle' })), '', mark('paragraph', { pstyle: 'subtitle' })),
      ...([1, 2, 3, 4, 5, 6] as const).map((level) => item(`Nagłówek ${level}`, chain((c) => c.setHeading({ level })), `Ctrl+Alt+${level}`, mark('heading', { level }))),
      '-', item('Zapisz styl z zaznaczenia…', () => void saveMyStyle()), item('Usuń własny styl…', () => void deleteMyStyle()),
      '-', item('Cytat', press('quote'), '', mark('blockquote')), item('Tekst wstępnie sformatowany', chain((c) => c.toggleCodeBlock()), '', mark('codeBlock')),
    ]],
    ['Tabela', [
      item('Wstaw tabelę…', press('table')), item('Zamień zaznaczony tekst tabulatorowy na tabelę', () => convertTextToTable(editor,root)),
      item('Zamień tekst rozdzielony średnikami na tabelę', () => convertTextToTable(editor,root,';')),
      item('Zamień tekst rozdzielony przecinkami na tabelę', () => convertTextToTable(editor,root,',')), '-',
      item('Zaznacz wiersz', () => selectTablePart(editor,'row'), '', inTable), item('Zaznacz kolumnę', () => selectTablePart(editor,'column'), '', inTable), item('Zaznacz całą tabelę', () => selectTablePart(editor,'all'), '', inTable), '-',
      item('Sortuj wiersze rosnąco według bieżącej kolumny', () => operateTable(editor,root,'sort-asc'), '', inTable), item('Sortuj wiersze malejąco według bieżącej kolumny', () => operateTable(editor,root,'sort-desc'), '', inTable),
      item('Wyrównaj szerokości kolumn', () => operateTable(editor,root,'equal-width'), '', inTable), item('Wyrównaj minimalne wysokości wierszy', () => operateTable(editor,root,'equal-height'), '', inTable), '-',
      item('Powiel bieżący wiersz', () => operateTable(editor,root,'duplicate-row'), '', inTable), item('Powiel bieżącą kolumnę', () => operateTable(editor,root,'duplicate-column'), '', inTable),
      item('Przenieś wiersz w górę', () => operateTable(editor,root,'row-up'), '', inTable), item('Przenieś wiersz w dół', () => operateTable(editor,root,'row-down'), '', inTable),
      item('Przenieś kolumnę w lewo', () => operateTable(editor,root,'column-left'), '', inTable), item('Przenieś kolumnę w prawo', () => operateTable(editor,root,'column-right'), '', inTable),
      item('Zamień tabelę na tekst z tabulatorami (bez stylu komórek)', () => convertTableToText(editor,root), '', inTable),
      item('Zamień tabelę na tekst ze średnikami (bez stylu komórek)', () => convertTableToText(editor,root,';'), '', inTable),
      item('Zamień tabelę na tekst z przecinkami (bez stylu komórek)', () => convertTableToText(editor,root,','), '', inTable), '-',

      item('Wiersz powyżej', chain((c) => c.addRowBefore()), '', inTable), item('Wiersz poniżej', press('t-row'), '', inTable),
      item('Kolumna z lewej', chain((c) => c.addColumnBefore()), '', inTable), item('Kolumna z prawej', press('t-col'), '', inTable), '-',
      item('Usuń wiersz', press('t-delrow'), '', inTable), item('Usuń kolumnę', press('t-delcol'), '', inTable), item('Usuń tabelę', press('t-del'), '', inTable), '-',
      item('Scal komórki', press('t-merge'), '', inTable), item('Rozdziel komórkę', press('t-split'), '', inTable), item('Wiersz nagłówka', press('t-head'), '', inTable), item('Usuń tło komórek', press('t-nobg'), '', inTable), item('Obramowanie komórek: przełącz', press('t-bd'), '', inTable), item('Wyrównanie pionowe komórek: przełącz', press('t-valign'), '', inTable),
      item('Marginesy komórek…', () => void editCellPadding(editor,root), '', inTable), item('Obramowanie krawędzi…', () => void editCellBorders(editor,root), '', inTable),
      item('Kierunek tekstu komórek…', () => void editCellDirection(editor,root), '', inTable), item('Wysokość wierszy…', () => void editTableRowHeight(editor,root), '', inTable),
      item('Podział wierszy między stronami…', () => void editTableRowSplit(editor,root), '', inTable),
      item('Układ tabeli…', () => void editTableLayout(editor,root), '', inTable),
    ]],
    ['Narzędzia', [
      item('Korespondencja seryjna…', press('merge')), item('Kolumny zaznaczenia…', press('secCols')), item('Strony pionowe i poziome…', press('orient')), item('Kolumny i znak wodny…', press('pagesetup')), '-',
      item('Liczba słów…', press('stats'), 'Ctrl+Shift+C'),
      item('Sprawdzanie pisowni', () => { editor.view.dom.spellcheck = !editor.view.dom.spellcheck; }, '', { checked: () => editor.view.dom.spellcheck }),
      item('Autokorekta', () => toggleAutoCorrect(autoSt()), '', { checked: () => autoSt().enabled }),
      item('Imię autora…', press('author')), item('Asystent AI…', press('ai')), '-', item('Kreator dokumentu…', () => openWizard(root, editor)), item('Dyktowanie głosem', () => void dictate(), 'Ctrl+Shift+D', { checked: () => isDictating() }), item('Wstaw podpis odręczny…', () => signatureDialog(root, editor)), item('Moje wzory…', () => openTemplates(root, editor)), item('Zapisz jako wzór…', () => void saveAsTemplate(root, editor)), item('Wypełnij pola…', () => fillFieldsDialog(root, editor, toast)), item('Następne pole do uzupełnienia', () => { if (!nextField(editor)) toast(root, 'Brak pól do uzupełnienia.'); }, 'F4'), item('Poprzednie pole do uzupełnienia', () => { if (!nextField(editor,true)) toast(root, 'Brak pól do uzupełnienia.'); }, 'Shift+F4'),
    ]],
    ['Pomoc', [
      item('Szukaj w menu…', () => { root.querySelector<HTMLInputElement>('.menusearch')?.focus(); }, 'Alt+/'),
      item('Skróty klawiszowe', () => sheet(root, 'Skróty klawiszowe', shortcutsTable([['Ctrl+S', 'Zapisz'], ['Ctrl+O', 'Otwórz'], ['Ctrl+P', 'Drukuj'], ['Alt+/', 'Szukaj w menu'], ['Tab / Shift+Tab', 'Tabulator; w liście – poziom; w tabeli – następna komórka'], ['Ctrl+] / Ctrl+[', 'Wcięcie większe / mniejsze'], ['Shift+Enter', 'Nowy wiersz w tym samym akapicie'], ['Ctrl+Enter', 'Podział strony'], ['Ctrl+Shift+Spacja', 'Spacja nierozdzielająca'], ['Ctrl+B / I / U', 'Pogrubienie / pochylenie / podkreślenie'], ['Ctrl+L / E / R / J', 'Do lewej / środek / do prawej / wyjustuj'], ['Ctrl+Shift+. / ,', 'Większa / mniejsza czcionka'], ['Ctrl+Shift+7 / 8 / 9', 'Lista numerowana / punktowana / zadań'], ['Ctrl+K', 'Łącze'], ['Ctrl+Alt+1–3', 'Nagłówki'], ['Alt+Shift+↑ / ↓', 'Przenieś akapit w górę / w dół'], ['Ctrl+F10', 'Znaki niedrukowane'], ['Ctrl+F / Ctrl+H', 'Znajdź / zamień'], ['Ctrl+Alt+M', 'Komentarz'], ['Ctrl+Shift+E', 'Śledź zmiany'], ['Ctrl+Shift+C', 'Liczba słów'], ['F4 / Shift+F4', 'Następne / poprzednie pole do uzupełnienia']]))),
      item('Sprawdź nową wersję', openSite),
    ]],
  ], { // podstawy widoczne od razu, reszta pod „Więcej opcji”
    Wstaw: ['Podział strony', 'Obraz…', 'Tabela…', 'Wykres…', 'Kształt…', 'Pole tekstowe', 'Łącze…', 'Linia pozioma', 'Komentarz', 'Przypis dolny…', 'Podpis…', 'Spis treści', 'Emoji…', 'Znak specjalny…', 'Dzisiejsza data', 'Nagłówek i stopka…'],
    Format: ['Pogrubienie', 'Pochylenie', 'Podkreślenie', 'Przekreślenie', 'Indeks górny', 'Indeks dolny', 'Wyrównaj do lewej', 'Wyśrodkuj', 'Wyrównaj do prawej', 'Wyjustuj', 'Akapit…', 'Lista punktowana', 'Lista numerowana', 'Lista zadań', 'Wyczyść formatowanie'],
    Tabela: ['Wstaw tabelę…', 'Wiersz powyżej', 'Wiersz poniżej', 'Kolumna z lewej', 'Kolumna z prawej', 'Usuń wiersz', 'Usuń kolumnę', 'Usuń tabelę', 'Scal komórki', 'Rozdziel komórkę', 'Wiersz nagłówka', 'Obramowanie krawędzi…', 'Układ tabeli…'],
  });

  // kolejność jak w Dokumentach Google: łącze, komentarz, obraz i tabela przed wyrównaniem
  for (const id of ['link', 'cmt', 'image', 'table']) $('al-left').before($(id));
  $('al-left').before(Object.assign(document.createElement('span'), { className: 'sep' }));
  compactToolbar(root, ['undo', 'redo', 'printbtn', 'paint', 'style', 'mystyle', 'font', 'fsdown', 'size', 'fsup', 'bold', 'italic', 'underline', 'color', 'hilite', 'link', 'cmt', 'image', 'table', 'al-left', 'al-center', 'al-right', 'al-justify', 'lh', 'task', 'ul', 'ol', 'outdent', 'indent', 'clear'], ['pagesetup', 'find', 'new', 'open']);

  // ---------- menu pliku
  const fileInput = $<HTMLInputElement>('fileinput');
  $('open').addEventListener('click', () => fileInput.click());
  fileInput.addEventListener('change', () => { const f = fileInput.files?.[0]; if (f) void openFile(f); fileInput.value = ''; });
  $('new').addEventListener('click', () => {
    if ((dirty || state() !== baseline) && !confirm('Są niezapisane zmiany. Utworzyć nowy dokument?')) return;
    fileOpens.invalidate();
    resetMerge();
    editor.commands.setContent('<p></p>'); forgetHistory(); title.value = T('Dokument bez nazwy'); dirty = false; page = defaultPage(); applyPage();
    saves.reset(); drafts.cancel(); lastFmt = 'docx'; baseline = state();
    try { localStorage.removeItem(DRAFT_KEY); } catch { /* */ }
  });
  const menu = $('savemenu');
  const closeMenu = mountSaveMenu($('save'), menu);
  menu.querySelectorAll<HTMLButtonElement>('button').forEach((b) =>
    b.addEventListener('click', () => { closeMenu(); void save(b.dataset.fmt as Fmt | 'print'); }),
  );

  root.addEventListener('dragover', (e) => e.preventDefault());
  root.addEventListener('drop', (e) => {
    const f = (e as DragEvent).dataTransfer?.files?.[0];
    if (f && !f.type.startsWith('image/')) { e.preventDefault(); void openFile(f); }
  });
  const onKey = (e: KeyboardEvent) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
    if (e.key === 's') { e.preventDefault(); void save(lastFmt, download, true); }
    else if (e.key === 'o') { e.preventDefault(); fileInput.click(); }
    else if (e.key === 'p') { e.preventDefault(); void save('print'); }
  };
  document.addEventListener('keydown', onKey);
  mountShare(root, docJob, (fmt, deliver) => save(fmt as Fmt, deliver));
  const beforeUnload = (e: BeforeUnloadEvent) => { if (dirty || state() !== baseline) e.preventDefault(); };
  window.addEventListener('beforeunload', beforeUnload);
  window.addEventListener('paker:leave', () => {
    document.removeEventListener('keydown', onKey);
    window.removeEventListener('beforeunload', beforeUnload);
    drafts.cancel();
    unmountPrint();
    resizePages.disconnect();
    editor.view.dom.removeEventListener('load', scheduleMarks, true);
    document.fonts?.removeEventListener('loadingdone', scheduleMarks);
    cancelAnimationFrame(marksRaf);
    gapStyle.remove();
    pageStyle.remove();
    editor.destroy();
  }, { once: true });

  // ---------- przypisy i spis treści w widoku
  function staticToc(html: string) {
    const items: string[] = [];
    editor.state.doc.descendants((n) => { if (n.type.name === 'heading' && fullText(n).trim()) items.push(`<p style="margin-left:${(n.attrs.level - 1) * 1.2}em">${esc(fullText(n).trim())}</p>`); });
    const caps: string[] = [];
    editor.state.doc.descendants((n) => { if (n.type.name === 'paragraph' && /^(Rysunek|Tabela|Ilustracja)\s+\d+\b/.test(fullText(n).trim())) caps.push(`<p>${esc(fullText(n).trim())}</p>`); });
    html = html.replace(/<div data-lof="[^"]*" class="toc"><\/div>/g, `<p><strong>Spis ilustracji</strong></p>${caps.join('')}`);
    return html.replace(/<div data-toc="[^"]*" class="toc"><\/div>/g, `<p><strong>Spis treści</strong></p>${items.join('')}`);
  }
  async function editNoteSettings(kind:NoteKind) {
    if(!editor.isEditable)return;
    const current=pasteTarget(), original=page, key=kind==='foot'?'footnoteSettings':'endnoteSettings';
    const old=page[key];
    const formats:Record<string,string>={decimal:'1, 2, 3',upperRoman:'I, II, III',lowerRoman:'i, ii, iii',upperLetter:'A, B, C',lowerLetter:'a, b, c'};
    const restarts:Record<string,string>={continuous:'Ciągła',section:'Od sekcji (DOCX)',chapter:'Od rozdziału (ODT)',...(kind==='foot'?{page:'Od strony'}:{})};
    const locations:Record<string,string>=kind==='foot'?{pageBottom:'Na dole strony',beneathText:'Pod tekstem strony',sectEnd:'Na końcu sekcji',docEnd:'Na końcu dokumentu (ODT)'}:{sectEnd:'Na końcu sekcji (DOCX)',docEnd:'Na końcu dokumentu'};
    const choices=(label:string,values:Record<string,string>,oldValue?:string)=>({label,value:values[oldValue??'']??'Domyślnie',options:['Domyślnie',...Object.values(values)]});
    const keyOf=(values:Record<string,string>,label:string)=>Object.keys(values).find(k=>values[k]===label);
    const r=await dialog(root,(kind==='foot'?'Przypisy dolne':'Przypisy końcowe')+' — podgląd numeracji ciągłej',[
      choices('Format numeracji',formats,old?.format),
      {label:'Numer początkowy (puste = domyślny)',value:old?.start===undefined?'':String(old.start)},
      choices('Restart numeracji w pliku',restarts,old?.restart),
      choices('Położenie w pliku',locations,old?.position),
      {label:'Prefiks numeru (ODT)',value:old?.prefix??''},
      {label:'Sufiks numeru (ODT)',value:old?.suffix??''},
    ]);
    if(!r||!current()||page!==original)return;
    const start=r[1].trim()===''?undefined:safeNoteStart(r[1].trim());
    if(r[1].trim()!==''&&start===undefined){toast(root,'Numer początkowy musi być liczbą całkowitą od 0 do 999999.');return;}
    const settings=normalizeNoteSettings({format:keyOf(formats,r[0]),start,restart:keyOf(restarts,r[2]),position:keyOf(locations,r[3]),prefix:r[4]||undefined,suffix:r[5]||undefined},kind);
    if(JSON.stringify(old)===JSON.stringify(settings))return;
    page=normalizePage({...page,[key]:settings});applyPage();dirty=true;persistDraft();
  }
  const renderFootnotes = () => {
    const list:{text:string;label:string}[]=[], ends:{text:string;label:string}[]=[];
    editor.state.doc.descendants((n,pos) => {
      if(n.type.name!=='footnote')return;
      const end=n.attrs.kind==='end',target=end?ends:list;
      const label=noteLabel(end?page.endnoteSettings:page.footnoteSettings,target.length);
      target.push({text:String(n.attrs.text),label});
      // Decoration only: never mutate document content/undo history when updating labels.
      const dom=editor.view.nodeDOM(pos);
      if(dom instanceof HTMLElement&&dom.dataset.noteLabel!==label)dom.dataset.noteLabel=label;
    });
    const row=(n:{text:string;label:string})=>`<div class="fni"><sup>${esc(n.label)}</sup> ${esc(n.text)}</div>`;
    $('fnlist').innerHTML = (list.length ? '<hr>' + list.map(row).join('') : '')
      + (ends.length ? '<hr><div class="fni"><b>Przypisy końcowe</b></div>' + ends.map(row).join('') : '');
  };
  refreshNotes=renderFootnotes;
  editor.on('update', renderFootnotes); renderFootnotes();
  $('sheet').addEventListener('click', (e) => {
    const el = (e.target as HTMLElement).closest('.fn'); if (!el) return;
    const pos = editor.view.posAtDOM(el, 0);
    const node = editor.state.doc.nodeAt(pos);
    if (!node || node.type.name !== 'footnote') return;
    const current = pasteTarget();
    void dialog(root, 'Przypis dolny (puste = usuń)', [{ label: 'Treść przypisu', value: String(node.attrs.text) }]).then((r) => {
      if (r == null || !current()) return;
      const t = r[0].trim();
      const tr = editor.state.tr;
      if (!t) tr.delete(pos, pos + node.nodeSize); else tr.setNodeMarkup(pos, undefined, { ...node.attrs, text: t });
      editor.view.dispatch(tr);
    });
  });

  // ---------- liczba słów
  const wordCount = (text: string) => (text.match(/[\p{L}\p{N}]+(?:['’\-][\p{L}\p{N}]+)*/gu) ?? []).length;
  const showCounts = () => {
    const text = editor.getText({ blockSeparator: '\n' });
    const words = wordCount(text);
    let paras = 0; editor.state.doc.descendants((n) => { if (n.isTextblock && n.textContent.trim()) paras++; return true; });
    const noSp = text.replace(/\s/g, '').length;
    const wrap = document.createElement('div'); wrap.className = 'modal-bg';
    wrap.innerHTML = `<div class="modal"><h3>Liczba słów</h3><table class="counts"><tr><td>Słowa</td><td>${words}</td></tr><tr><td>Znaki ze spacjami</td><td>${text.replace(/\n/g, '').length}</td></tr><tr><td>Znaki bez spacji</td><td>${noSp}</td></tr><tr><td>Akapity</td><td>${paras}</td></tr><tr><td>Strony (szac.)</td><td>${pgCount}</td></tr></table><div class="row"><button class="btn primary" data-x="ok">OK</button></div></div>`;
    root.appendChild(wrap);
    const close = () => { wrap.remove(); editor.view.focus(); };
    wrap.querySelector('[data-x=ok]')!.addEventListener('click', close);
    wrap.addEventListener('mousedown', (e) => { if (e.target === wrap) close(); });
  };
  $('stats').addEventListener('click', showCounts);

  // ---------- układ strony
  $('pagesetup').addEventListener('click', () => {
    const wrap = document.createElement('div'); wrap.className = 'modal-bg';
    const pn = paperName(page);
    const num = (id: string, label: string, v: number) => `<label>${label}<input id="${id}" type="number" step="any" min="0" max="10" value="${v}"></label>`;
    const positions:Record<string,string>={none:'Brak','footer-left':'W stopce, po lewej','footer-center':'W stopce, środek','footer-right':'W stopce, po prawej','header-left':'W nagłówku, po lewej','header-center':'W nagłówku, środek','header-right':'W nagłówku, po prawej'};
    const numberSelect=(id:string,label:string)=>'<label>'+label+'<select id="'+id+'">'+PAGE_NUMS.map(value=>'<option value="'+value+'">'+positions[value]+'</option>').join('')+'</select></label>';
    const edge=(id:string,label:string,value:number|undefined)=>'<label>'+label+'<input id="'+id+'" type="number" min="0" max="15" step="any" value="'+(value??'')+'" placeholder="Automatycznie"></label>';
    wrap.innerHTML = `<form class="modal wide" style="max-height:90vh;overflow:auto"><h3>Układ strony</h3>
      <div class="grid2"><label>Rozmiar papieru<select id="pg-paper">${Object.entries(PAPERS).map(([k, v]) => `<option value="${k}" ${k === pn ? 'selected' : ''}>${v.label}</option>`).join('')}<option value="custom" ${pn==='custom'?'selected':''}>Własny</option></select></label>
      <label>Orientacja<select id="pg-orient"><option value="p" ${page.landscape ? '' : 'selected'}>Pionowa</option><option value="l" ${page.landscape ? 'selected' : ''}>Pozioma</option></select></label></div>
      <div class="grid2" id="pg-custom" ${pn==='custom'?'':'hidden'}><label>Szerokość (cm)<input id="pg-w" type="number" step="any" min="1" max="200" value="${page.w}"></label><label>Wysokość (cm)<input id="pg-h" type="number" step="any" min="1" max="200" value="${page.h}"></label></div>
      <div class="lbl2">Marginesy (cm)</div>
      <div class="grid4">${num('pg-mt', 'Góra', page.mt)}${num('pg-mb', 'Dół', page.mb)}${num('pg-ml', 'Lewy', page.ml)}${num('pg-mr', 'Prawy', page.mr)}</div>
      <label>Nagłówek (tekst)<textarea id="pg-hd" rows="2">${esc(page.header)}</textarea></label>
      <label>Stopka (tekst)<textarea id="pg-ft" rows="2">${esc(page.footer)}</textarea></label>
      <label class="chk"><input id="pg-de" type="checkbox" ${page.diffEven ? 'checked' : ''}> Inny nagłówek i stopka na stronach parzystych</label>
      <div class="grid2" id="pg-evenrow" ${page.diffEven ? '' : 'hidden'}><label>Nagłówek stron parzystych<textarea id="pg-hde" rows="2">${esc(page.headerEven)}</textarea></label><label>Stopka stron parzystych<textarea id="pg-fte" rows="2">${esc(page.footerEven)}</textarea></label>${numberSelect('pg-nume','Numer strony parzystej')}</div>
      <label class="chk"><input id="pg-df" type="checkbox" ${page.diffFirst ? 'checked' : ''}> Inny nagłówek i stopka na pierwszej stronie</label>
      <div class="grid2" id="pg-firstrow" ${page.diffFirst ? '' : 'hidden'}><label>Nagłówek 1. strony<textarea id="pg-hd1" rows="2">${esc(page.headerFirst)}</textarea></label><label>Stopka 1. strony<textarea id="pg-ft1" rows="2">${esc(page.footerFirst)}</textarea></label>${numberSelect('pg-num1','Numer pierwszej strony')}</div>
      <div class="grid2"><label>Kolumny tekstu<select id="pg-cols"><option value="1">Jedna</option><option value="2">Dwie</option><option value="3">Trzy</option></select></label>${num('pg-gap', 'Odstęp kolumn (cm)', page.colGap)}</div>
      <label class="chk"><input id="pg-line" type="checkbox" ${page.colLine ? 'checked' : ''}> Linia między kolumnami</label>
      <label>Znak wodny<input id="pg-wm" type="text" maxlength="60" list="pg-wmlist" value="${esc(page.watermark)}" placeholder="brak"><datalist id="pg-wmlist"><option value="POUFNE"><option value="PROJEKT"><option value="KOPIA"><option value="WZÓR"></datalist></label>
      <div class="grid2">${edge('pg-hdd','Nagłówek od krawędzi (cm)',page.headerDist)}${edge('pg-ftd','Stopka od krawędzi (cm)',page.footerDist)}</div>
      ${numberSelect('pg-num','Numer strony')}
      <div class="grid2"><label>Numer początkowy<input id="pg-start" type="number" min="1" max="999999" step="1" value="${safePageStart(page.numStart)}" required></label><label>Format numeru<select id="pg-format"><option value="decimal">1, 2, 3</option><option value="upperRoman">I, II, III</option><option value="lowerRoman">i, ii, iii</option><option value="upperLetter">A, B, C</option><option value="lowerLetter">a, b, c</option></select></label></div>
      <label class="chk"><input id="pg-total" type="checkbox" ${page.numTotal?'checked':''}> Pokazuj również liczbę stron (numer / liczba)</label>
      <div class="row"><button type="button" class="btn" data-x="reset">Domyślne</button><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div></form>`;
    root.appendChild(wrap);
    const g = <T extends HTMLElement>(id: string) => wrap.querySelector<T>('#' + id)!;
    g<HTMLSelectElement>('pg-num').value = page.num;
    g<HTMLSelectElement>('pg-num1').value=page.numFirst??'none';
    g<HTMLSelectElement>('pg-nume').value=page.numEven??page.num;
    g<HTMLSelectElement>('pg-format').value=safePageFormat(page.numFormat);
    const sizeChanged=()=>{const custom=g<HTMLSelectElement>('pg-paper').value==='custom';g('pg-custom').hidden=!custom;g<HTMLInputElement>('pg-w').disabled=!custom;g<HTMLInputElement>('pg-h').disabled=!custom;};
    g('pg-paper').addEventListener('change',sizeChanged);sizeChanged();
    g<HTMLSelectElement>('pg-cols').value = String(page.cols);
    g<HTMLInputElement>('pg-de').addEventListener('change', () => { g('pg-evenrow').hidden = !g<HTMLInputElement>('pg-de').checked; });
    g<HTMLInputElement>('pg-df').addEventListener('change', () => { g('pg-firstrow').hidden = !g<HTMLInputElement>('pg-df').checked; });
    const close = () => { wrap.remove(); editor.view.focus(); };
    wrap.querySelector('[data-x=cancel]')!.addEventListener('click', close);
    wrap.addEventListener('mousedown', (e) => { if (e.target === wrap) close(); });
    wrap.querySelector('[data-x=reset]')!.addEventListener('click', () => { page = normalizePage({...defaultPage(),footnoteSettings:page.footnoteSettings,endnoteSettings:page.endnoteSettings}); applyPage(); dirty = true; persistDraft(); close(); });
    wrap.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault();
      const paper = g<HTMLSelectElement>('pg-paper').value;
      const dims = paper === 'custom' ? customPaper(g<HTMLInputElement>('pg-w').value,g<HTMLInputElement>('pg-h').value) : PAPERS[paper];
      if(!dims){toast(root,'Podaj wymiary papieru od 1 do 200 cm.');return;}
      const dist=(id:string)=>g<HTMLInputElement>(id).value===''?undefined:g<HTMLInputElement>(id).valueAsNumber;
      const v = (id: string) => Math.min(10, Math.max(0, parseFloat(g<HTMLInputElement>(id).value.replace(',', '.')) || 0));
      page = normalizePage({
        ...page, w: dims.w, h: dims.h, landscape: g<HTMLSelectElement>('pg-orient').value === 'l',
        mt: v('pg-mt'), mb: v('pg-mb'), ml: v('pg-ml'), mr: v('pg-mr'),
        header: trimHf(g<HTMLTextAreaElement>('pg-hd').value), footer: trimHf(g<HTMLTextAreaElement>('pg-ft').value),
        num: safePageNum(g<HTMLSelectElement>('pg-num').value),
        numStart:safePageStart(g<HTMLInputElement>('pg-start').value),numFormat:safePageFormat(g<HTMLSelectElement>('pg-format').value),
        numFirst:safePageNum(g<HTMLSelectElement>('pg-num1').value),numEven:safePageNum(g<HTMLSelectElement>('pg-nume').value),numTotal:g<HTMLInputElement>('pg-total').checked,
        headerDist:dist('pg-hdd'),footerDist:dist('pg-ftd'),
        cols: Number(g<HTMLSelectElement>('pg-cols').value), colGap: v('pg-gap'), colLine: g<HTMLInputElement>('pg-line').checked, watermark: g<HTMLInputElement>('pg-wm').value,
        diffEven: g<HTMLInputElement>('pg-de').checked, headerEven: trimHf(g<HTMLTextAreaElement>('pg-hde').value), footerEven: trimHf(g<HTMLTextAreaElement>('pg-fte').value),
        diffFirst: g<HTMLInputElement>('pg-df').checked, headerFirst: g<HTMLTextAreaElement>('pg-hd1').value.trim(), footerFirst: g<HTMLTextAreaElement>('pg-ft1').value.trim(),
      });
      applyPage(); dirty = true; persistDraft(); close();
    });
  });

  // Some older WebKit builds accept zoom but report unscaled coordinates.
  const nativeZoom = (() => {
    if (!CSS.supports('zoom', '1')) return false;
    const probe = document.createElement('div');
    probe.style.cssText = 'position:absolute;visibility:hidden;width:10px;zoom:2';
    document.body.appendChild(probe);
    const scaled = Math.abs(probe.getBoundingClientRect().width - 20) < 0.1;
    probe.remove();
    return scaled;
  })();
  // ---------- zoom
  $<HTMLInputElement>('zoom').addEventListener('input', (e) => {
    const v = (e.target as HTMLInputElement).value;
    const sheet = $('sheet'), scale = Number(v) / 100;
    if (nativeZoom) sheet.style.zoom = String(scale);
    else {
      sheet.style.setProperty('--paper-scale', String(scale));
      sheet.classList.toggle('scaled-paper', scale !== 1);
    }
    sheet.dispatchEvent(new Event('paperzoom'));
    scheduleMarks();
    $('zoomv').textContent = `${v}%`;
  });

  // ---------- stan paska narzędzi
  const active = (id: string, on: boolean) => $(id).classList.toggle('active', on);
  const refresh = () => {
    active('bold', editor.isActive('bold')); active('italic', editor.isActive('italic'));
    active('underline', editor.isActive('underline')); active('strike', editor.isActive('strike')); active('sup', editor.isActive('superscript')); active('sub', editor.isActive('subscript'));
    active('ul', editor.isActive('bulletList')); active('ol', editor.isActive('orderedList')); active('task', editor.isActive('taskList'));
    active('quote', editor.isActive('blockquote')); active('link', editor.isActive('link'));
    for (const a of ['left', 'center', 'right', 'justify']) active(`al-${a}`, editor.isActive({ textAlign: a }));
    const lvl = [1, 2, 3, 4, 5, 6].find((l) => editor.isActive('heading', { level: l }));
    $<HTMLSelectElement>('style').value = lvl ? String(lvl) : (editor.getAttributes('paragraph').pstyle ?? 'p');
    const ts = editor.getAttributes('textStyle');
    $<HTMLSelectElement>('font').value = FONTS.includes((ts.fontFamily ?? '').replace(/["']/g, '')) ? (ts.fontFamily as string).replace(/["']/g, '') : '';
    const pt = String(sizeToPt(ts.fontSize) ?? DEFAULT_SIZE);
    const sizeSel = $<HTMLSelectElement>('size');
    if (![...sizeSel.options].some((o) => o.value === pt)) sizeSel.add(new Option(pt, pt));
    sizeSel.value = pt;
    $('tablegroup').hidden = !editor.isActive('table');
    $('imggroup').hidden = !editor.isActive('image');
    const text = editor.getText({ blockSeparator: '\n' });
    const words = wordCount(text);
    $('stats').textContent = `Słowa: ${words} · Znaki: ${text.replace(/\n/g, '').length} · str. ≈ ${pgCount}`;
  };
  editor.on('transaction', ({transaction}) => { refresh(); if (transaction.docChanged) scheduleMarks(); });
  editor.on('update', () => {
    dirty = true;
    drafts.schedule();
  });
  editor.on('selectionUpdate', () => { if (dirty) drafts.schedule(); });
  title.addEventListener('input', () => { dirty = true; drafts.schedule(); });
  refresh();
  // Na telefonie klawiaturę otwiera dopiero dotknięcie dokumentu.
  if (!isPhone()) editor.commands.focus(restoredSelection ? undefined : 'start');

  const ai = mountAiPanel(root, {
    app: 'dokumenty',
    system: 'Jesteś asystentem w edytorze tekstu. Odpowiadaj po polsku (chyba że prosi o inny język), zwięźle. Gdy użytkownik prosi o napisanie lub poprawienie tekstu, podaj od razu sam gotowy tekst, bez wstępów i komentarzy, ewentualnie w prostym Markdownie (nagłówki #, listy -, **pogrubienie**).',
    placeholder: 'Np. „Streść w 3 punktach”, „Napisz uprzejmy e-mail…” (Ctrl+Enter wysyła)',
    context: () => {
      const { from, to } = editor.state.selection;
      return { selection: from !== to ? editor.state.doc.textBetween(from, to, '\n') : '', document: editor.getText({ blockSeparator: '\n' }) };
    },
    quick: [
      { label: 'Streść', prompt: 'Streść ten tekst w kilku zwięzłych punktach.' },
      { label: 'Popraw język', prompt: 'Popraw błędy językowe i styl, zachowując sens. Zwróć sam poprawiony tekst.' },
      { label: 'Skróć', prompt: 'Skróć ten tekst o połowę, zachowując najważniejsze informacje. Zwróć sam tekst.' },
      { label: 'Rozwiń', prompt: 'Rozwiń ten tekst, dodając szczegóły i przykłady. Zwróć sam tekst.' },
      { label: 'Uprzejmiej', prompt: 'Przepisz ten tekst w bardziej uprzejmym, kulturalnym tonie, zachowując sens. Zwróć sam tekst.' },
      { label: 'Stanowczo', prompt: 'Przepisz ten tekst w bardziej stanowczym, konkretnym tonie, nadal grzecznie. Zwróć sam tekst.' },
      { label: 'Prościej', prompt: 'Przepisz ten tekst prostszym językiem, krótkimi zdaniami, bez żargonu. Zwróć sam tekst.' },
      { label: 'Na angielski', prompt: 'Przetłumacz ten tekst na angielski. Zwróć sam tłumaczenie.' },
    ],
    actions: [
      { label: 'Wstaw / zamień zaznaczenie', run: (a) => { editor.chain().focus().insertContent(mdToHtml(a)).run(); } },
      { label: 'Dodaj na końcu', run: (a) => { editor.chain().focus('end').insertContent(mdToHtml(a)).run(); } },
    ],
  });
  root.querySelector('#ai')!.addEventListener('click', () => ai.toggle());
  root.querySelector('#wizard')!.addEventListener('click', () => openWizard(root, editor));
  const dictate = () => toggleDictation(root, editor, (on) => { root.querySelector('#voice')?.classList.toggle('rec', on); }, {
    save: () => (root.querySelector('#save') as HTMLElement | null)?.click(), print: () => void save('print'), wizard: () => openWizard(root, editor),
    find: () => find.open(false), signature: () => signatureDialog(root, editor),
  });
  root.querySelector('#voice')!.addEventListener('click', () => void dictate());

  const fadapter = writerFindAdapter(editor);
  const find = mountFindBar(root, fadapter);
  root.querySelector('#find')?.addEventListener('click', () => find.open(false));
  const onFindKey = (e: KeyboardEvent) => {
    if (!(e.ctrlKey || e.metaKey) || !root.isConnected) return;
    const k = e.key.toLowerCase();
    if (k === 'd' && e.shiftKey) { e.preventDefault(); void dictate(); }
    else if (k === 'f' || k === 'h') { e.preventDefault(); find.open(k === 'h'); }
    else if (k === 'g') { e.preventDefault(); const r = fadapter.step(e.shiftKey ? -1 : 1); if (!r.total) find.open(false); }
    else if (k === 'c' && e.shiftKey) { e.preventDefault(); showCounts(); }
  };
  window.addEventListener('keydown', onFindKey);

  const mpress = (id: string) => () => $(id).click();
  const mInTable = () => editor.isActive('table');
  mountMobile(root, {
    save: () => void save(lastFmt, download, true),
    // Kolejność i działy jak w Dokumentach Google.
    bar: [
      { id: 'voice', label: '🎤', title: 'Pisanie głosowe' },
      { id: 'bold', label: '<b>B</b>', title: 'Pogrubienie' }, { id: 'italic', label: '<i>I</i>', title: 'Pochylenie' }, { id: 'underline', label: '<u>U</u>', title: 'Podkreślenie' },
      { color: 'color', label: 'A', title: 'Kolor tekstu' }, { color: 'hilite', label: '🖍', title: 'Zakreślenie' },
      { run: () => mpress(editor.isActive({ textAlign: 'center' }) ? 'al-right' : editor.isActive({ textAlign: 'right' }) ? 'al-left' : 'al-center')(), label: '≡', title: 'Wyrównanie (kolejne dotknięcia: środek, prawo, lewo)' },
      { id: 'ul', label: '•≡', title: 'Lista punktowana' }, { id: 'ol', label: '1.', title: 'Lista numerowana' },
      { step: 'size', dir: -1, label: 'A−', title: 'Mniejsza czcionka' }, { step: 'size', dir: 1, label: 'A+', title: 'Większa czcionka' },
      { select: 'style', title: 'Styl akapitu' },
      { id: 't-row', label: '+w', title: 'Dodaj wiersz', when: mInTable }, { id: 't-col', label: '+k', title: 'Dodaj kolumnę', when: mInTable },
      { id: 't-delrow', label: '−w', title: 'Usuń wiersz', when: mInTable }, { id: 't-delcol', label: '−k', title: 'Usuń kolumnę', when: mInTable },
    ],
    insert: [['Wstaw', null], ['🖼 Obraz', mpress('image')], ['▦ Tabela', mpress('table')], ['📊 Wykres', mpress('chart')], ['⬟ Kształt', mpress('shape')], ['🅰 Pole tekstowe', mpress('tbox')], ['🔗 Link', mpress('link')], ['— Linia pozioma', mpress('hr')], ['Podział strony', () => { insertPageBreak(editor); }, () => !editor.isActive('table'), '⤓'], ['💬 Komentarz', mpress('cmt')], ['📑 Spis treści', mpress('toc')], ['🔖 Zakładka', mpress('bm')], ['¹ Przypis', mpress('fn')], ['π Równanie', mpress('eq')], ['😀 Emoji', () => pickCharacter(true)], ['Formularz', null], ['🔽 Lista wyboru', () => void insertControl(editor, root, 'dropdown')], ['☑ Pole wyboru', () => void insertControl(editor, root, 'checkbox')], ['📅 Data', () => void insertControl(editor, root, 'date')], ['✎ Pole do wpisania', () => void insertControl(editor, root, 'text')]],
    more: [
      ['Plik', null], ['📄 Nowy dokument', mpress('new')], ['📂 Otwórz…', mpress('open')], ['✏️ Zmień nazwę', () => $<HTMLInputElement>('title').select()], ['📐 Ustawienia strony', mpress('pagesetup')],
      ['Edycja', null], ['Zaznacz wszystko', () => editor.chain().focus().selectAll().run()], ['🔍 Znajdź i zamień', mpress('find')],
      ['Formatuj', null], ['¶ Akapit: odstępy i wcięcia', mpress('para')], ['▣ Obramowanie akapitu', () => void editParagraphFrame(editor, root)], ['⬟ Ustawienia kształtu', () => shapeMenu(editor, 16, 80), () => !!currentShape(editor)], ['⇥ Zwiększ wcięcie', mpress('indent')], ['⇤ Zmniejsz wcięcie', mpress('outdent')], ['S̶ Przekreślenie', mpress('strike')], ['☑ Lista zadań', mpress('task')], ['AA Wielkie litery', caseTo('upper')], ['aa Małe litery', caseTo('lower')], ['Aa Jak w zdaniu', caseTo('sentence')], ['Tx Wyczyść formatowanie', mpress('clear')],
      ['Narzędzia', null], ['🔢 Liczba słów', mpress('stats')], ['📝 Kreator dokumentu', mpress('wizard')], ['✨ Asystent AI', mpress('ai')],
    ],
  });
  window.addEventListener('paker:leave', () => window.removeEventListener('keydown', onFindKey), { once: true });
  return documentGuard(root, {
    discardFile: () => { dirty = false; baseline = state(); },
    saveFile: () => save(lastFmt === 'odt' ? 'odt' : 'docx', download, true),
    dirty: () => dirty || state() !== baseline,
    draftKey: DRAFT_KEY,
    saveDraft: () => { localStorage.setItem(DRAFT_KEY, draftState()); drafts.cancel(); },
    discard: () => { localStorage.removeItem(DRAFT_KEY); drafts.cancel(); },
  });
}

