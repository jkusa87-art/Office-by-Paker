import { literalEditText } from './model';
import { copyWorkbookSheets } from './copyWorkbook';
import { T } from '../i18n';
import { selectionStats, dataRowSet, duplicateCellKeys, searchCellCoordinates } from './selectionStats';
import { planFill, planDragFill, planRemoveDuplicateRows, planCellWrites, planSparseWrites, planSingleCellWrite, copyShiftedCell } from './fill';
import { validNamedRange, validRangeName } from './namedRanges';
import { columns as columnAxis, rows as rowAxis, sparseAxis } from './axisGeometry';
import { pxToCell } from './xlsx-chart';
import {cellBorder, mountBorders} from './borders';
import { prepareScan } from '../ai/scan';
import { documentSaves } from '../ui';
import { pagePrint, printTable } from './printTable';
import { documentGuard, draftQueue } from '../navigation';
// Interfejs edytora Tabele: siatka z wirtualnym przewijaniem, edycja, formuły, formatowanie, zakładki.
import { mountMobile, isPhone } from '../mobile';
import { mountSaveMenu, compactToolbar, allToolsItem, mountMenuBar, item, sheet as sheetBox, shortcutsTable, openSite } from '../menubar';
import { addRecent } from '../recent';
import { readMaybeEncrypted } from '../io/unlock';
import { fileImportGate } from '../io/importGate';
import { MAX_ROWS, MAX_COLS, Cell, Sheet, Style, Workbook, addr, colName, getCell, key, newSheet, newWorkbook, parseAddr, parseInput, typedPercent, setCell, usedRange, validTabColor, rowHiddenMap, filterValue } from './model';
import { Evaluator, adjustFormula, shiftFormula, invalidateSheet, renameReferences, isErr, normalizeFormula } from './formula';
import { formatValue, parseFmt } from './format';
import { adjacentVisibleSheetIndex, nearestVisibleSheetIndex } from './sheetTabs';
import { NUMBER_FORMATS as FORMATS, isEditableNumberFormat } from './numberFormats';
import { esc } from '../io/util';
import { showCtxMenu, closeCtxMenu as closeCtx } from '../ctxpopup';
import { openTableWizard, tableValue, BUDGET_CATEGORIES, type TableSpec } from './wizard';
import { createVoice, toNum } from '../voicecmd';
import { buildPivotTable } from './pivot';
import { mountPivotConfigurator, writePivotTable } from './pivotConfig';
import { buildInvoice } from './invoice';
import { Sparkline, sparkSvg, sparkValues, ColorScale, scaleColor, sparseScaleBounds, CondOp, CondRule, OP_LABEL, Validation, condFor, inRect, shiftRect, validateInput, validationAt, replaceValidation, validationBoundKind, validationBounds, conditionalColor } from './rules';
import { dialog, download, toast } from '../ui';
import { printJob, type PrintJob } from '../printing';
import { mountShare } from '../share';
import { mountAiPanel } from '../ai/panel';
import { decorator, extraCss, growTable, iconHtml, settle, sheetTools, shiftExtras } from './sheettools';
import { syncTables, resolveStruct } from './tables';
import { applyFilters } from './autofilter';
import { renameSheetExtras } from './xlsx-extra';
import { ChartDef, ChartType, chartSvg, readChartData, type SeriesKind } from './chart';
import { mountFindBar, makeRegex, boundedReplace, type FindOpts } from '../findbar';
import { extractFormula, extractTable, askVision, loadAiSettings } from '../ai/core';

import { clipboardCells, encodeClipboardField, parseClipboardTsv } from './clipboard';
type Fmt = 'xlsx' | 'ods' | 'csv' | 'tsv' | 'pdf';
const DRAFT_KEY = 'obp.sheets.draft.v1';
const ROW_H = 24, HEAD_H = 24, ROWHEAD_W = 48, DEF_COL_W = 96;


interface Sel { ar: number; ac: number; fr: number; fc: number } // kotwica (aktywna komórka) + koniec zaznaczenia

export async function mountSheets(root: HTMLElement, initial: File | null) {
  root.innerHTML = `
  <div class="writer sheets">
    <div class="topbar">
      <a class="home" href="#/" title="Wróć do pakietu">Office <b>by Paker</b></a>
      <span class="appname" style="background:#2f855a">Tabele</span>
      <input id="title" class="doc-title" value="${T('Skoroszyt bez nazwy')}" spellcheck="false">
      <div class="spacer"></div>
      <button class="btn" id="find" title="Znajdź i zamień (Ctrl+F / Ctrl+H)">🔍 Znajdź</button>
      <button class="btn" id="ai" title="Asystent AI (własny klucz API)">✨ Asystent</button>
      <button class="btn" id="new">Nowy</button>
      <button class="btn" id="open">Otwórz…</button>
      <button class="btn" id="mergefiles" title="Połącz wiele plików CSV/XLSX/ODS w jeden arkusz">Scal pliki…</button>
      <div class="dd">
        <button class="btn primary" id="save" style="background:#2f855a;border-color:#2f855a">Zapisz jako ▾</button>
        <div class="dd-menu" id="savemenu">
          <button data-fmt="xlsx">Skoroszyt Excel (.xlsx)</button>
          <button data-fmt="ods">Arkusz OpenDocument (.ods)</button>
          <button data-fmt="csv">Tekst CSV (.csv) – bieżący arkusz</button>
          <button data-fmt="tsv">Tekst TSV (.tsv) – bieżący arkusz</button>
          <hr><button data-fmt="pdf">Drukuj… (także do PDF)</button>
        </div>
      </div>
      <input type="file" id="mergeinput" hidden multiple accept=".xlsx,.xlsm,.ods,.csv,.tsv,.txt">
      <input type="file" id="fileinput" hidden accept=".xlsx,.xlsm,.xltx,.ods,.csv,.tsv,.txt">
      <input type="file" id="copybookinput" hidden accept=".xlsx,.ods">
      <input type="file" id="copyselectedbookinput" hidden accept=".xlsx,.ods">
    </div>
    <div class="toolbar">
      <button class="tb" id="undo" title="Cofnij (Ctrl+Z)">↶</button><button class="tb" id="redo" title="Ponów (Ctrl+Y)">↷</button><span class="sep"></span>
      <select id="cfont" title="Czcionka">${['Calibri', 'Arial', 'Cambria', 'Courier New', 'Georgia', 'Tahoma', 'Times New Roman', 'Verdana'].map((f) => `<option>${f}</option>`).join('')}</select><select id="csize" title="Rozmiar czcionki">${[8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72].map((n) => `<option${n === 11 ? ' selected' : ''}>${n}</option>`).join('')}</select><span class="sep"></span>
      <button class="tb" id="bold" title="Pogrubienie (Ctrl+B)"><b>B</b></button><button class="tb" id="italic" title="Pochylenie (Ctrl+I)"><i>I</i></button><button class="tb" id="underline" title="Podkreślenie (Ctrl+U)"><u>U</u></button>
      <label class="tb colorbtn" title="Kolor tekstu">A<input type="color" id="color" value="#000000"></label>
      <label class="tb colorbtn hl" title="Kolor wypełnienia">▇<input type="color" id="fill" value="#ffff00"></label><span class="sep"></span>
      <button class="tb" id="al-left" title="Do lewej">≡</button><button class="tb" id="al-center" title="Wyśrodkuj">☰</button><button class="tb" id="al-right" title="Do prawej">≣</button>
      <button class="tb" id="merge" title="Scal / rozdziel komórki">⊞</button><span class="sep"></span>
      <select id="numfmt" title="Format liczb">${FORMATS.map(([v, l]) => `<option value="${esc(v)}">${esc(l)}</option>`).join('')}</select><span class="sep"></span>
      <button class="tb txt" id="sum" title="Autosuma">Σ Suma</button>
      <button class="tb txt" id="sortasc" title="Sortuj rosnąco wg pierwszej kolumny zaznaczenia">A→Z</button><button class="tb txt" id="sortdesc" title="Sortuj malejąco">Z→A</button><span class="sep"></span>
      <select id="mkchart" title="Wstaw wykres z zaznaczonych danych"><option value="">📊 Wykres…</option><option value="column">Kolumnowy</option><option value="line">Liniowy</option><option value="pie">Kołowy</option><option value="bar">Słupkowy (poziomy)</option><option value="area">Warstwowy</option><option value="scatter">Punktowy (XY)</option><option value="combo">Złożony (kolumny i linia)</option></select>
      <button class="tb txt" id="afilter" title="Filtr: przyciski w nagłówku (Ctrl+Shift+L)">▽ Filtr</button><button class="tb txt" id="xtable" title="Tabela Excela: styl, filtr, wiersz sumy (Ctrl+T)">▦ Tabela</button><button class="tb txt" id="freeze" title="Zamroź / odmroź wiersze nad i kolumny przed aktywną komórką">❄ Zamroź</button><span class="sep"></span>
      <button class="tb txt" id="pivotbtn" title="Tabela przestawna z zaznaczonych danych (pierwszy wiersz = nagłówki)">Przestawna</button><button class="tb txt" id="cfbtn" title="Formatowanie warunkowe: koloruj komórki według reguł">Warunkowe</button><button class="tb txt" id="dvbtn" title="Poprawność danych: lista rozwijana, zakres liczb">Poprawność</button><button class="tb txt" id="voice" title="Wpisywanie danych i polecenia głosowe">🎙 Głos</button><button class="tb txt" id="tblwiz" title="Kreator tabeli: powiedz lub opisz, jaką tabelę stworzyć">📋 Kreator</button><button class="tb txt" id="painter" title="Kopiuj formatowanie: kliknij, a potem zaznacz komórki do sformatowania (dwukrotne kliknięcie – wielokrotnie)">🖌 Pędzel</button><button class="tb txt" id="fmtcells" title="Formatuj komórki: czcionka, obramowania, zawijanie">Formatuj…</button><button class="tb txt" id="addrow" title="Wstaw wiersz nad zaznaczeniem">+wiersz</button><button class="tb txt" id="addcol" title="Wstaw kolumnę przed zaznaczeniem">+kolumna</button>
      <button class="tb txt" id="delrow" title="Usuń zaznaczone wiersze">−wiersz</button><button class="tb txt" id="delcol" title="Usuń zaznaczone kolumny">−kolumna</button>
    </div>
    <div class="fxbar"><input id="cellname" readonly value="A1"><span class="fx">fx</span><input id="fx" spellcheck="false" autocomplete="off"></div>
    <div class="grid-wrap" id="gridwrap" tabindex="0"><div class="grid-spacer" id="spacer"><table class="grid" id="grid"></table><div id="images" class="sheet-imgs"></div><div id="charts" class="charts"></div><input id="editor" class="cell-editor" hidden spellcheck="false" autocomplete="off"></div></div>
    <div class="tabs" id="tabs"></div>
    <div class="statusbar"><span id="stats"></span><span class="spacer"></span><span id="saved"></span><label>Powiększenie <input type="range" id="zoom" min="50" max="200" step="10" value="100"> <span id="zoomv">100%</span></label></div>
  </div>`;

  const $ = <T extends HTMLElement>(id: string) => root.querySelector<T>('#' + id)!;
  const wrap = $('gridwrap'), gridEl = $<HTMLTableElement>('grid'), editor = $<HTMLInputElement>('editor'), fx = $<HTMLInputElement>('fx');
  const title = $<HTMLInputElement>('title');

  let wb: Workbook = newWorkbook();
  let si = 0;
  // Explicit tab selection for group commands only; cell editing remains on the active sheet.
  const selectedTabs = new Set<Sheet>();
  let sel: Sel = { ar: 0, ac: 0, fr: 0, fc: 0 };
  let ev = new Evaluator(wb);
  let editing: { r: number; c: number; orig: string } | null = null;
  let dirty = false;
  let baseline = '';
  const state = () => JSON.stringify({ title: title.value, wb, fmt: lastFmt });
  const saves = documentSaves();
  let lastFmt: Fmt = 'xlsx';
  /** Krok historii: cały skoroszyt albo (przy zwykłym wpisywaniu) tylko poprzednia zawartość jednej komórki. */
  type Step = string | { si: number; k: string; cell: Cell | undefined };
  let undoStack: Step[] = [], redoStack: Step[] = [];
  let used: { sh: Sheet; rows: number; cols: number } | undefined;
  const usedOf = (sh: Sheet) => { if (used?.sh !== sh) used = { sh, ...usedRange(sh) }; return used; };
  let clip: { text: string; cells: (Cell | undefined)[][]; r: number; c: number; sheet: string; token: string; cut: boolean } | null = null;
  const parseUser = (text: string, prev?: Cell): Cell | undefined => {
    const c = parseInput(text, prev);
    if (c?.f !== undefined) c.f = normalizeFormula(c.f);
    return prev?.note ? { ...c, note: prev.note } : c;
  };
  const sheet = (): Sheet => wb.sheets[si];
  const zoomOf = () => Number(wrap.style.zoom) || 1;
  const range = () => ({ r1: Math.min(sel.ar, sel.fr), r2: Math.max(sel.ar, sel.fr), c1: Math.min(sel.ac, sel.fc), c2: Math.max(sel.ac, sel.fc) });
  let resizePreview:{owner:Sheet;axis:'row'|'col';index:number;size:number}|null=null;
  const dims = () => { const u = usedOf(sheet()); return { rows: Math.min(Math.max(u.rows + 40, 100, sel.fr + 20), MAX_ROWS), cols: Math.min(Math.max(u.cols + 4, 26, sel.fc + 3), MAX_COLS) }; };
  // Immutable sparse positions, rebuilt only after actual model changes or a resize
  // preview. Scrolling and rendering no longer allocate a million-row prefix.
  let geometryOwner:Sheet|undefined;
  let rowGeometry:ReturnType<typeof sparseAxis>|undefined,colGeometry:ReturnType<typeof sparseAxis>|undefined;
  const clearGeometry=()=>{used=undefined;geometryOwner=undefined;rowGeometry=undefined;colGeometry=undefined;};
  const geometry=()=>{
    const sh=sheet();
    if(geometryOwner!==sh || !rowGeometry || !colGeometry){
      const preview=resizePreview?.owner===sh?resizePreview:undefined;
      rowGeometry=sparseAxis(ROW_H,MAX_ROWS,sh.rowH,rowHiddenMap(sh),preview?.axis==='row'?preview:undefined);
      colGeometry=sparseAxis(DEF_COL_W,MAX_COLS,sh.colW,sh.hiddenCols,preview?.axis==='col'?preview:undefined);
      geometryOwner=sh;
    }
    return {rows:rowGeometry,cols:colGeometry};
  };
  const colW=(c:number)=>geometry().cols.size(c);
  const colX=(c:number)=>ROWHEAD_W+geometry().cols.offset(c);
  const rowHt=(r:number)=>geometry().rows.size(r);
  const rowY=(r:number)=>geometry().rows.offset(r);
  const rowAt=(y:number)=>geometry().rows.locate(y).index;

  // ---------- zmiany z historią
  // Duże, niezmienne części pliku (motyw, pamięć tabel przestawnych) nie trafiają do każdego kroku historii.
  const FIXED = ['raws', 'theme', 'accents', 'parts', 'caches', 'slicers', 'lost'] as const;
  const snapshot = () => JSON.stringify({ ...wb, raws: undefined, theme: undefined, accents: undefined, parts: undefined, caches: undefined, slicers: undefined, lost: undefined });
  function change(fn: () => void, force = false) {
    if (!force && sheet().protect) { toast(root, 'Arkusz jest chroniony. Wybierz Dane → Chroń / odblokuj arkusz.'); render(); return; }
    undoStack.push(snapshot());
    if (undoStack.length > 100) undoStack.shift();
    redoStack = [];
    fn();
    if (wb.sheets.some((s) => s.tables?.length)) syncTables(wb);
    afterChange();
  }
  function afterChange() {
    clearGeometry();ev = new Evaluator(wb); settle(wb, ev); dirty = true; render(); persistSoon();
  }
  /** Szybka ścieżka: jedna komórka, bez kopiowania skoroszytu i liczenia wszystkiego od nowa. */
  function putCell(at: number, k: string, cell: Cell | undefined, draw = true) {
    const sh = wb.sheets[at], before = sh.cells[k], [r, c] = k.split(',').map(Number);
    if (cell) sh.cells[k] = cell; else delete sh.cells[k];
    if (used?.sh === sh) { if (cell) { used.rows = Math.max(used.rows, r + 1); used.cols = Math.max(used.cols, c + 1); } else if (r + 1 === used.rows || c + 1 === used.cols) used = undefined; }
    if (!ev.touch(at, k, before)) ev = new Evaluator(wb);
    settle(wb, ev); dirty = true; if (draw) render(); persistSoon();
    return before;
  }
  /** Wpis w nagłówku tabeli albo tuż pod nią zmienia samą tabelę – wtedy potrzebna jest pełna ścieżka. */
  const plainCell = (sh: Sheet, r: number, c: number) => !sh.tables?.some((t) => r === t.r1 || (r === t.r2 + 1 && c >= t.c1 && c <= t.c2));
  function step(from: Step[], to: Step[]) {
    const s = from.pop(); if (s === undefined) return;
    if (typeof s === 'string') { to.push(snapshot()); restore(s); }
    else to.push({ ...s, cell: putCell(s.si, s.k, s.cell) });
  }
  function restore(json: string) { const old = wb; wb = JSON.parse(json); for (const k of FIXED) if (old[k] !== undefined) (wb as unknown as Record<string, unknown>)[k] = old[k]; si = visibleIndex(Math.min(si, wb.sheets.length - 1)); clearGeometry(); ev = new Evaluator(wb); dirty = true; renderTabs(); render(); persistSoon(); }
  function undo() { step(undoStack, redoStack); }
  function redo() { step(redoStack, undoStack); }

  type SheetView = { sel: Sel; left: number; top: number };
  const views = new WeakMap<Sheet, SheetView>();
  const currentView = (): SheetView => ({sel:{...sel}, left:wrap.scrollLeft, top:wrap.scrollTop});
  const draftOwners = new WeakSet<Workbook>();
  let pendingScroll: Pick<SheetView, 'left' | 'top'> | undefined;
  let lastRange = '';
  function restoreView() {
    const view = views.get(sheet());
    sel = view ? {...view.sel} : {ar:0, ac:0, fr:0, fc:0};
    pendingScroll = view ?? {left:0, top:0};
  }
  const draftState = () => JSON.stringify({
    title: title.value, wb, fmt: lastFmt, si, sel,
    views: wb.sheets.map((s,i) => i === si ? currentView() : views.get(s)),
    pending: editing && editor.value !== editing.orig
      ? { r: editing.r, c: editing.c, text: editor.value } : undefined,
  });
  // Szkic dużego skoroszytu zapisuje się rzadziej, żeby nie przerywać wpisywania.
  let draftCost = 0;
  const drafts = draftQueue(() => {
    const t0 = performance.now();
    try { localStorage.setItem(DRAFT_KEY, draftState()); } finally { draftCost = performance.now() - t0; }
    draftOwners.add(wb);
    if ($('saved').textContent === 'Błąd zapisu szkicu') $('saved').textContent = 'Zapisano roboczo';
  }, () => (draftCost > 80 ? 6000 : 1500), () => {
    $('saved').textContent = 'Błąd zapisu szkicu';
    toast(root, 'Nie udało się zapisać szkicu. Zapisz plik ręcznie.');
  });
  const persistSoon = drafts.schedule;

  // ---------- rysowanie siatki (okno widoczne)
  const covered = (): Set<string> => {
    const s = new Set<string>();
    for (const m of sheet().merges) for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) s.add(key(r, c));
    return s;
  };
  let scrollFrame = 0;
  const drawnAt = { top: 0, left: 0 };
  function render() {
    gridEl.classList.toggle('no-grid-lines',sheet().showGridLines===false);
    const rangeKey = [si,sel.ar,sel.ac,sel.fr,sel.fc].join(',');
    if (lastRange && lastRange !== rangeKey && (dirty || draftOwners.has(wb))) persistSoon();
    lastRange = rangeKey;
    scaleCache.clear();
    const { rows, cols } = dims();
    const spacer = $('spacer');
    const totalW=colX(cols);
    spacer.style.width = totalW + 'px';
    spacer.style.height = HEAD_H + rowY(rows) + 'px';
    // Apply after sizing the target sheet so the previous sheet cannot clamp the offset.
    if (pendingScroll) {
      wrap.scrollLeft = pendingScroll.left;
      wrap.scrollTop = pendingScroll.top;
      pendingScroll = undefined;
    }
    const top = wrap.scrollTop, h = wrap.clientHeight || 600;
    drawnAt.top = top; drawnAt.left = wrap.scrollLeft;
    const fz = sheet().freeze ?? { rows: 0, cols: 0 };
    const frozenRows = Math.min(fz.rows, rows), frozenCols = Math.min(fz.cols, cols);
    const first = Math.max(frozenRows, rowAt(top) - 3);
    const last = Math.min(rows - 1, rowAt(top + h) + 3);
    const rowList: number[] = [];
    for (let r = 0; r < frozenRows; r++) rowList.push(r);
    for (let r = first; r <= last; r++) if (rowHt(r) > 0) rowList.push(r);
    const { r1, r2, c1, c2 } = range();
    const cov = covered();
    const masters = new Map<string, { rs: number; cs: number }>();
    for (const m of sheet().merges) masters.set(key(m.r1, m.c1), { rs: m.r2 - m.r1 + 1, cs: m.c2 - m.c1 + 1 });
    const deco = decorator(sheet(), ev, si, wb.accents);
    // Rysujemy tylko widoczne kolumny; resztę szerokości zajmują puste kolumny po bokach.
    const seen = wrap.clientWidth || (cols > 200 ? 1600 : 0); // siatka bez zmierzonej szerokości: wszystko albo rozsądne okno
    let c0 = frozenCols, cEnd = cols - 1;
    if (seen) {
      const left = wrap.scrollLeft + colX(frozenCols) - ROWHEAD_W;
      c0 = Math.max(frozenCols, geometry().cols.locate(left).index - 2);
      cEnd = Math.min(cols - 1, geometry().cols.locate(wrap.scrollLeft + seen).index + 2);
      const lastRow = rowList[rowList.length - 1] ?? 0;
      const near = sheet().merges.filter((m) => m.r2 >= first && m.r1 <= lastRow || m.r1 < frozenRows);
      for (let grew = true; grew;) {
        grew = false;
        for (const m of near) if (m.c2 >= c0 && m.c1 <= cEnd || (m.c1 < frozenCols && m.c2 >= frozenCols)) {
          if (m.c1 < c0 && c0 > frozenCols) { c0 = Math.max(frozenCols, m.c1); grew = true; }
          if (m.c2 > cEnd && cEnd < cols - 1) { cEnd = Math.min(cols - 1, m.c2); grew = true; }
        }
      }
    }
    const padL = colX(c0) - colX(frozenCols), padR = colX(cols) - colX(cEnd + 1);
    const colList: number[] = [];
    for (let c = 0; c < frozenCols; c++) colList.push(c);
    for (let c = c0; c <= cEnd; c++) colList.push(c);
    const domCols = colList.length + (padL > 0 ? 1 : 0) + (padR > 0 ? 1 : 0) + 1;
    const side = (px: number, tag: string) => (px > 0 ? `<${tag} class="padc"></${tag}>` : '');
    let html = '<colgroup><col style="width:' + ROWHEAD_W + 'px">';
    const eachCol = (cell: (c: number) => string, pad: (px: number) => string) => {
      let out = '';
      colList.forEach((c, i) => { if (i === frozenCols) out += pad(padL); out += cell(c); });
      if (colList.length === frozenCols) out += pad(padL);
      return out + pad(padR);
    };
    html += eachCol((c) => `<col style="width:${colW(c)}px${sheet().hiddenCols?.[c] ? ';visibility:collapse' : ''}">`, (px) => (px > 0 ? `<col style="width:${px}px">` : ''));
    html += '</colgroup><thead><tr><th class="corner" data-all="1"></th>';
    html += eachCol((c) => `<th class="ch${c >= c1 && c <= c2 ? ' on' : ''}${c < (sheet().freeze?.cols ?? 0) ? ' fzc' : ''}" data-ch="${c}"${c < (sheet().freeze?.cols ?? 0) ? ` style="left:${colX(c)}px"` : ''}>${colName(c)}<i class="rz" data-rz="${c}"></i></th>`, (px) => side(px, 'th'));
    html += '</tr></thead><tbody>';
    html += `<tr style="height:${Math.max(0, rowY(first) - rowY(frozenRows))}px" class="pad"><td colspan="${domCols}"></td></tr>`;
    for (const r of rowList) {
      const fzr = r < frozenRows;
      const rht = rowHt(r);
      html += `<tr style="height:${rht}px"><th class="rh${r >= r1 && r <= r2 ? ' on' : ''}${fzr ? ' fzr' : ''}" data-rh="${r}"${fzr ? ` style="top:${HEAD_H + rowY(r)}px"` : ''}>${r + 1}<i class="rrz" data-rrz="${r}"></i></th>`;
      for (const [ci, c] of colList.entries()) {
        if (ci === frozenCols) html += side(padL, 'td');
        const k = key(r, c);
        if (cov.has(k)) continue;
        const cell = sheet().cells[k];
        const v = ev.value(si, r, c);
        const s = cell?.s;
        const cls = ['c'];
        if (r >= r1 && r <= r2 && c >= c1 && c <= c2) cls.push('sel');
        if (r === sel.ar && c === sel.ac) cls.push('act');
        if (r === r2 && c === c2) cls.push('fh');
        if (isErr(v)) cls.push('err');
        const align = s?.align ?? (typeof v === 'number' ? 'right' : typeof v === 'boolean' ? 'center' : 'left');
        const st = [`text-align:${align}`];
        if (r < frozenRows || c < frozenCols) {
          cls.push('frz'); if (r < frozenRows) st.push(`top:${HEAD_H + rowY(r)}px`); if (c < frozenCols) st.push(`left:${colX(c)}px`);
          if (r === frozenRows - 1) cls.push('frz-b'); if (c === frozenCols - 1) cls.push('frz-r');
          if (r < frozenRows && c < frozenCols) cls.push('frz-x');
        }
        const base = sheet().cf?.length ? condFor(sheet(), r, c, v) : undefined, dec = deco?.(r, c, v, base);
        const cr = dec ? dec.look : base;
        const sc = typeof v === 'number' ? sheet().scales?.find((g) => inRect(g, r, c)) : undefined;
        let scaledBg:string|undefined;
        if (sc) { scaledBg=scaleColor(sc.colors,v as number,...scaleRange(sc)); }
        if (s?.b || cr?.b) st.push('font-weight:700'); if (s?.i) st.push('font-style:italic');
        const fg=conditionalColor(cr?.color)??s?.color??(dec?.link?'#0563c1':undefined);
        if(fg)st.push(`color:${fg}`);
        const bg=conditionalColor(cr?.bg)??scaledBg??s?.bg;
        if(bg)st.push(`background:${bg}`);
        if (s?.font) st.push(`font-family:'${s.font.replace(/'/g, '')}',Calibri,Carlito,Arial,sans-serif`);
        if (s?.size) st.push(`font-size:${s.size}pt`);
        if (s?.bd) for (const [ch, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const) if (s.bd.includes(ch)) st.push(`border-${side}:${s.bw === 'thick' ? 3 : s.bw === 'medium' ? 2 : 1}px solid ${s.bc ?? '#111'}`);
        const sp = sheet().spark?.find((x) => x.r1 === r && x.c1 === c);
        if (sp) {
          const vals = sparkValues(sp.src, (rr,cc) => ev.value(si,rr,cc));
          const svg = sparkSvg(vals, sp.type, sp.color);
          if (svg) st.push(`background-image:url("data:image/svg+xml,${encodeURIComponent(svg)}");background-repeat:no-repeat;background-size:calc(100% - 6px) 70%;background-position:center`);
        }
        if (s?.va) st.push(`vertical-align:${s.va}`);
        if (s?.wrap) st.push('white-space:pre-wrap;word-break:break-word;line-height:1.15;padding:0 2px');
        if (sheet().rowH?.[r]) st.push(`height:${rht}px`);
        st.push(...extraCss(s, dec));
        if (dec?.filter) cls.push('af'); if (dec?.link) cls.push('lnk');
        const mg = masters.get(k);
        const span = mg ? `${mg.cs > 1 ? ` colspan="${mg.cs}"` : ''}${mg.rs > 1 ? ` rowspan="${mg.rs}"` : ''}` : '';
        const nt = sheet().cells[k]?.note; if (nt) cls.push('hasnote');
        html += `<td class="${cls.join(' ')}"${nt || dec?.link ? ` title="${esc(nt ?? (dec!.link!.tip ?? dec!.link!.url ?? dec!.link!.loc ?? '') + ' (Ctrl+klik otwiera)')}"` : ''} data-r="${r}" data-c="${c}" style="${esc(st.join(';'))}"${span}>${dec?.filter ? `<button type="button" class="af-b${dec.filter.on ? ' on' : ''}" tabindex="-1" title="Filtr" data-af="${c}">${dec.filter.on ? '▼' : '▾'}</button>` : ''}${r === sel.ar && c === sel.ac && !dec?.filter && !sheet().protect && validationAt(sheet(), r, c)?.kind === 'list' ? '<button type="button" class="af-b dl-b" tabindex="-1" title="Wybierz z listy" data-dl="1">▾</button>' : ''}${iconHtml(dec)}${dec?.look.hide ? '' : esc(formatValue(v, s?.fmt))}</td>`;
      }
      if (colList.length === frozenCols) html += side(padL, 'td');
      html += side(padR, 'td') + '</tr>';
    }
    html += `<tr style="height:${Math.max(0, rowY(rows) - rowY(last + 1))}px" class="pad"><td colspan="${domCols}"></td></tr></tbody>`;
    gridEl.innerHTML = html;
    placeEditor();
    updateBars();
    renderCharts();
    renderImages();
  }
  function placeEditor() {
    if (!editing) { editor.hidden = true; return; }
    const m = sheet().merges.find((x) => x.r1 === editing!.r && x.c1 === editing!.c);
    editor.hidden = false;
    editor.style.left = colX(editing.c) + 'px';
    editor.style.top = HEAD_H + rowY(editing.r) + 'px';
    editor.style.width = Math.max(colW(editing.c), 140) + (m ? 0 : 0) + 'px';
    editor.style.height = rowHt(editing.r) + 'px';
  }
  function scrollTo(r: number, c: number) {
    const y = HEAD_H + rowY(r), rh = rowHt(r);
    if (y - HEAD_H < wrap.scrollTop) wrap.scrollTop = y - HEAD_H;
    else if (y + rh > wrap.scrollTop + wrap.clientHeight - 20) wrap.scrollTop = y + rh - wrap.clientHeight + 24;
    const x = colX(c);
    if (x - ROWHEAD_W < wrap.scrollLeft) wrap.scrollLeft = x - ROWHEAD_W;
    else if (x + colW(c) > wrap.scrollLeft + wrap.clientWidth) wrap.scrollLeft = x + colW(c) - wrap.clientWidth + 20;
  }

  const scaleCache = new Map<ColorScale, [number, number, number?]>();
  const scaleRange = (g: ColorScale): [number, number, number?] => {
    let x = scaleCache.get(g); if (x) return x;
    x=sparseScaleBounds(sheet(),g,(r,c)=>ev.value(si,r,c),ev.spillOf(si).keys());
    scaleCache.set(g,x);return x;
  };
  const rawOf = (r: number, c: number): string => {
    const cell = getCell(sheet(), r, c);
    if (!cell) return '';
    if (cell.f !== undefined) return '=' + cell.f;
    if (typeof cell.v === 'number' && parseFmt(cell.s?.fmt).kind === 'date') {
      const code = parseFmt(cell.s?.fmt).date.replace(/"[^"]*"/g, '');
      const explicitDuration = /\[(?:hh?|mm?|ss?)\]/i.test(code);
      const elapsed = !/[dy]/i.test(code) && (/[hs]/i.test(code) || explicitDuration);
      const ms = Math.round(cell.v * 86400000);
      const hasSeconds = ms % 60000 !== 0 || /s/i.test(code);
      const clock = (elapsed && (cell.v >= 1 || cell.v < 0 || explicitDuration) ? '[hh]' : 'hh') + (hasSeconds ? ':mm:ss' : ':mm') + (ms % 1000 !== 0 ? '.000' : '');
      return formatValue(cell.v, elapsed ? clock : 'dd.mm.yyyy' + (cell.v % 1 || /h/i.test(code) ? ' ' + clock : ''));
    }
    if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
    if (typeof cell.v === 'number' && parseFmt(cell.s?.fmt).pct) {
      const percent = cell.v * 100;
      if (Number.isFinite(percent)) {
        const text = String(Number(percent.toPrecision(15)));
        if (!/e/i.test(text) && Number(text + 'e-2') === cell.v) return text.replace('.', ',') + '%';
      }
      // Use the underlying number if percent notation cannot round-trip exactly.
    }
    return cell.v === undefined ? '' : String(cell.v).replace(/(\d)\.(\d)/, (m, a, b) => (typeof cell.v === 'number' ? `${a},${b}` : m));
  };

  const editTextOf=(r:number,c:number):string=>{
    const cell=getCell(sheet(),r,c);
    return cell?.f===undefined&&typeof cell?.v==='string'?literalEditText(cell):rawOf(r,c);
  };

  function updateBars() {
    const { r1, r2, c1, c2 } = range();
    $<HTMLInputElement>('cellname').value = r1 === r2 && c1 === c2 ? addr(sel.ar, sel.ac) : `${addr(r1, c1)}:${addr(r2, c2)}`;
    if (!editing) fx.value = editTextOf(sel.ar, sel.ac);
    const st = getCell(sheet(), sel.ar, sel.ac)?.s;
    const on = (id: string, v: boolean) => $(id).classList.toggle('active', v);
    const fnt = st?.font ?? 'Calibri', fs = String(st?.size ?? 11), fe = $<HTMLSelectElement>('cfont'), se = $<HTMLSelectElement>('csize');
    if (![...fe.options].some((o) => o.value === fnt)) fe.add(new Option(fnt, fnt)); fe.value = fnt; if (![...se.options].some((o) => o.value === fs)) se.add(new Option(fs, fs)); se.value = fs;
    on('bold', !!st?.b); on('italic', !!st?.i); on('underline', !!st?.u);
    on('al-left', st?.align === 'left'); on('al-center', st?.align === 'center'); on('al-right', st?.align === 'right');
    const f = st?.fmt ?? '';
    const nf = $<HTMLSelectElement>('numfmt');
    if (![...nf.options].some((o) => o.value === f)) nf.add(new Option(f, f));
    nf.value = f;
    // statystyki zaznaczenia
    const {n,sum,mean,count:cnt} = selectionStats(sheet(),ev,si,{r1,r2,c1,c2});
    $('stats').textContent = n > 1 ? `Suma: ${Number.isFinite(sum) ? formatValue(sum) : 'poza zakresem'} · Średnia: ${formatValue(mean)} · Liczba: ${cnt}` : cnt > 1 ? `Liczba: ${cnt}` : '';
  }

  // ---------- wykresy (warstwa nad siatką)
  const imageLayer = $('images');
  const chartLayer = $('charts');
  let chartSig = '';
  const chartData = (d: ChartDef) => readChartData((r, c) => ev.value(si, r, c), d);
  function renderCharts() {
    const list = sheet().charts ?? [];
    const datas = list.map(chartData);
    const foreign = sheet().foreign ?? [];
    const sig = si + JSON.stringify(list) + JSON.stringify(datas) + foreign.map((f) => `${f.label}@${f.x},${f.y},${f.w},${f.h}`).join('|');
    if (sig === chartSig) return;
    chartSig = sig;
    chartLayer.innerHTML = list.map((d, i) => `<div class="chart-box" data-id="${esc(d.id)}" style="left:${d.x}px;top:${d.y}px;width:${d.w}px;height:${d.h}px">
      <div class="chart-head" title="Przeciągnij, aby przesunąć; dwukrotne kliknięcie zmienia tytuł"><span>${esc(d.title || 'Wykres')}</span><span class="spacer"></span>
        <button data-t="column" title="Kolumnowy" class="${d.type === 'column' ? 'on' : ''}">▥</button><button data-t="line" title="Liniowy" class="${d.type === 'line' ? 'on' : ''}">⌇</button><button data-t="pie" title="Kołowy" class="${d.type === 'pie' ? 'on' : ''}">◔</button><button data-t="bar" title="Słupkowy poziomy" class="${d.type === 'bar' ? 'on' : ''}">☰</button><button data-t="area" title="Warstwowy" class="${d.type === 'area' ? 'on' : ''}">◭</button><button data-t="scatter" title="Punktowy XY" class="${d.type === 'scatter' ? 'on' : ''}">⁘</button><button data-t="combo" title="Złożony: wybierz rodzaj i oś każdej serii" class="${d.type === 'combo' ? 'on' : ''}">⩘</button><button data-x="1" title="Usuń wykres">✕</button></div>
      <div class="chart-body">${chartSvg(d, datas[i], d.w, d.h - 26)}</div><i class="chart-rz"></i></div>`).join('')
      + foreign.map((f, i) => `<div class="foreign-box" style="left:${f.x}px;top:${f.y}px;width:${f.w}px;height:${f.h}px"><button data-fx="${i}" title="Usuń z pliku">✕</button><b>${esc(f.label)}</b><span>Nie można go tu wyświetlić. Zostanie zachowany przy zapisie do XLSX.</span></div>`).join('');
  }
  let imgSig = '';
  function renderImages() {
    const list = sheet().images ?? [];
    const sig=si+':'+list.length+':'+list.map(i=>`${i.r},${i.c},${i.dx},${i.dy},${i.w},${i.h},${i.src.length}`).join('|')+geometry().cols.signature+geometry().rows.signature;
    if (sig === imgSig) return; imgSig = sig;
    imageLayer.innerHTML = list.map((im) => `<img class="sheet-img" src="${esc(im.src)}" draggable="false" style="left:${colX(im.c) + im.dx}px;top:${HEAD_H + rowY(im.r) + im.dy}px;width:${im.w}px;height:${im.h}px">`).join('');
    try { placeImgSel(); } catch { /* przed inicjalizacją */ }
  }
  /** Rodzaj i oś każdej serii wykresu złożonego. */
  async function editCombo(d: ChartDef) {
    const owner = sheet(), data = readChartData((r, c) => ev.value(si, r, c), { ...d, type: 'combo' });
    if (data.series.length < 2) { toast(root, 'Wykres złożony potrzebuje co najmniej dwóch kolumn z liczbami.'); return; }
    const kinds: [SeriesKind, string][] = [['column', 'Kolumny'], ['line', 'Linia'], ['area', 'Warstwa']];
    const names = kinds.flatMap(([, n]) => [T(n), T(n) + ' – ' + T('oś po prawej')]);
    const res = await dialog(root, 'Wykres złożony', data.series.map((s) => ({ label: s.name, value: names[kinds.findIndex(([k]) => k === s.kind) * 2 + (s.sec ? 1 : 0)], options: names })));
    if (!res || sheet() !== owner || !owner.charts?.includes(d)) return;
    const look: NonNullable<ChartDef['look']> = {};
    data.series.forEach((s, i) => { const n = Math.max(0, names.indexOf(res[i])); look[s.col! - d.c1] = { kind: kinds[n >> 1][0], ...(n % 2 ? { sec: true } : {}) }; });
    change(() => { d.type = 'combo'; d.look = look; });
  }
  const chartOf = (el: HTMLElement) => sheet().charts?.find((c) => c.id === el.closest<HTMLElement>('.chart-box')?.dataset.id);
  chartLayer.addEventListener('mousedown', (e) => {
    const t = e.target as HTMLElement, box = t.closest<HTMLElement>('.chart-box'); const d = chartOf(t);
    if (!box || !d || t.closest('button')) return;
    const resize = t.classList.contains('chart-rz');
    if (!resize && !t.closest('.chart-head')) return;
    e.preventDefault();
    const sx = e.clientX, sy = e.clientY, ox = d.x, oy = d.y, ow = d.w, oh = d.h; let moved = false;
    const mv = (ev2: MouseEvent) => {
      moved = true; const dx = (ev2.clientX - sx) / zoomOf(), dy = (ev2.clientY - sy) / zoomOf();
      if (resize) { d.w = Math.max(200, ow + dx); d.h = Math.max(140, oh + dy); } else { d.x = Math.max(ROWHEAD_W, ox + dx); d.y = Math.max(HEAD_H, oy + dy); }
      chartSig = ''; renderCharts();
    };
    const up = () => {
      document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
      if (moved) { const nx = d.x, ny = d.y, nw = d.w, nh = d.h; d.x = ox; d.y = oy; d.w = ow; d.h = oh; change(() => { d.x = nx; d.y = ny; d.w = nw; d.h = nh; }); }
    };
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
  });
  chartLayer.addEventListener('click', (e) => {
    const fx = (e.target as HTMLElement).dataset.fx;
    if (fx !== undefined) { change(() => { sheet().foreign = (sheet().foreign ?? []).filter((_, i) => i !== Number(fx)); }); return; }
    const t = e.target as HTMLElement, d = chartOf(t); const b = t.closest<HTMLElement>('button');
    if (!d || !b) return;
    if (b.dataset.x) change(() => { sheet().charts = (sheet().charts ?? []).filter((c) => c !== d); });
    else if (b.dataset.t === 'combo') void editCombo(d);
    else if (b.dataset.t) change(() => { d.type = b.dataset.t as ChartType; });
  });
  chartLayer.addEventListener('dblclick', async (e) => {
    const t = e.target as HTMLElement, d = chartOf(t);
    if (!d || !t.closest('.chart-head') || t.closest('button')) return;
    const r = await dialog(root, 'Tytuł wykresu', [{ label: 'Tytuł', value: d.title }]);
    if (r) change(() => { d.title = r[0]; });
  });
  $<HTMLSelectElement>('mkchart').addEventListener('change', (e) => {
    const sel2 = e.target as HTMLSelectElement; const type = sel2.value as ChartType; sel2.value = '';
    if (!type) return;
    let { r1, r2, c1, c2 } = range();
    if (r1 === r2 && c1 === c2) { // pojedyncza komórka: weź obszar danych wokół niej
      const has = (r: number, c: number) => r >= 0 && c >= 0 && !!getCell(sheet(), r, c);
      if (!has(r1, c1)) { toast(root, 'Zaznacz zakres danych (np. nagłówki i liczby), potem wstaw wykres.'); return; }
      while (has(r1 - 1, c1)) r1--; while (has(r2 + 1, c1)) r2++;
      while (has(r1, c1 - 1)) c1--; while (has(r1, c2 + 1)) c2++;
      for (let r = r1; r <= r2; r++) while (has(r, c2 + 1)) c2++;
    }
    const d: ChartDef = { id: 'ch' + Date.now().toString(36), type, title: '', r1, c1, r2, c2, x: Math.max(colX(c2 + 1) + 20, wrap.scrollLeft + ROWHEAD_W + 20), y: Math.max(HEAD_H + 16, wrap.scrollTop + HEAD_H + 16), w: 440, h: 300 };
    if (!chartData(d).series.length) { toast(root, 'W zaznaczeniu nie ma liczb do narysowania.'); return; }
    change(() => { (sheet().charts ??= []).push(d); });
    wrap.focus();
  });

  // ---------- zaznaczanie
  function select(r: number, c: number, extend = false) {
    const { rows, cols } = { rows: MAX_ROWS, cols: MAX_COLS };
    r = Math.max(0, Math.min(r, rows - 1)); c = Math.max(0, Math.min(c, cols - 1));
    if (extend) { sel.fr = r; sel.fc = c; } else sel = { ar: r, ac: c, fr: r, fc: c };
    scrollTo(r, c);
    render();
  }

  // ---------- edycja
  function applyCellInput(r:number,c:number,cell:Cell|undefined,draw=true):boolean {
    if(leftWorkbook || !root.isConnected)return false;
    const plan=planSingleCellWrite(wb,si,r,c,cell,ev);
    if(!plan.ok){toast(root,plan.error);return false;}
    if(plan.writes.length===1&&plainCell(sheet(),r,c)){
      const w=plan.writes[0],next=!w.cell||(w.cell.v===undefined&&w.cell.f===undefined&&!w.cell.s&&!w.cell.note)?undefined:w.cell,k=key(w.r,w.c),at=si;
      undoStack.push({si:at,k,cell:putCell(at,k,next,draw)});
      if(undoStack.length>100)undoStack.shift();
      redoStack=[];
      return true;
    }
    change(()=>{plan.writes.forEach(w=>setCell(sheet(),w.r,w.c,w.cell));if(cell?.v!==undefined||cell?.f!==undefined)growTable(sheet(),r,c);});
    return true;
  }
  function startEdit(r: number, c: number, initialText?: string) {
    if (sheet().protect) { toast(root, 'Arkusz jest chroniony. Wybierz Dane → Chroń / odblokuj arkusz.'); return; }
    editing = { r, c, orig: editTextOf(r, c) };
    editor.value = initialText ?? editing.orig;
    if (initialText !== undefined) persistSoon();
    placeEditor();
    editor.hidden = false;
    editor.focus();
    if (initialText === undefined) editor.setSelectionRange(editor.value.length, editor.value.length);
    fx.value = editor.value;
  }
  function commitEdit(move?: 'down' | 'right' | 'none' | 'up' | 'left') {
    if (!editing) return;
    const { r, c } = editing;
    const text = editor.value, percents = !editing.orig || /%\s*$/.test(editing.orig);
    if (text !== editing.orig) persistSoon();
    editing = null; editor.hidden = true;
    if (text !== editTextOf(r,c)) {
      if(!applyCellInput(r,c,percents?typedPercent(parseUser(text,getCell(sheet(),r,c)),text):parseUser(text,getCell(sheet(),r,c)),!move||move==='none')) {
        render();wrap.focus();return;
      }
    } else render();
    wrap.focus();
    if (move === 'down') select(r + 1, c); else if (move === 'right') select(r, c + 1);
    else if (move === 'up') select(Math.max(0, r - 1), c); else if (move === 'left') select(r, Math.max(0, c - 1));
  }
  function cancelEdit() { if (editing && editing.orig !== editor.value) persistSoon(); editing = null; editor.hidden = true; wrap.focus(); render(); }

  editor.addEventListener('input', () => { persistSoon(); fx.value = editor.value; });
  editor.addEventListener('keydown', (e) => {
    if (e.isComposing || e.keyCode === 229) { e.stopPropagation(); return; }
    if (e.key === 'Enter') { e.preventDefault(); commitEdit(e.shiftKey ? 'up' : 'down'); }
    else if (e.key === 'Tab') { e.preventDefault(); commitEdit(e.shiftKey ? 'left' : 'right'); }
    else if (e.key === 'Escape') { e.preventDefault(); cancelEdit(); }
    e.stopPropagation();
  });
  editor.addEventListener('blur', () => { if (editing && document.activeElement !== fx) commitEdit('none'); });
  fx.addEventListener('focus', () => { if (!editing) editing = { r: sel.ar, c: sel.ac, orig: editTextOf(sel.ar, sel.ac) }; editor.value = fx.value; });
  fx.addEventListener('input', () => { persistSoon(); editor.value = fx.value; });
  fx.addEventListener('keydown', (e) => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Enter') { e.preventDefault(); editor.value = fx.value; commitEdit('down'); }
    else if (e.key === 'Escape') { e.preventDefault(); cancelEdit(); }
  });

  // ---------- obrazy: zaznaczanie, przesuwanie, zmiana rozmiaru, usuwanie
  type SImg = NonNullable<Sheet['images']>[number];
  let selImg: SImg | null = null;
  const imgBox = document.createElement('div'); imgBox.className = 'sheet-imgsel'; imgBox.hidden = true;
  imgBox.innerHTML = '<i class="sih" data-d="se"></i><i class="sih" data-d="sw"></i><i class="sih" data-d="ne"></i><i class="sih" data-d="nw"></i>';
  imageLayer.parentElement!.appendChild(imgBox);
  const colAt=(x:number)=>geometry().cols.locate(Math.max(0,x-ROWHEAD_W)).index;
  const imgRect = (im: SImg) => ({ x: colX(im.c) + im.dx, y: HEAD_H + rowY(im.r) + im.dy, w: im.w, h: im.h });
  function placeImgSel() {
    if (!selImg || !(sheet().images ?? []).includes(selImg)) { selImg = null; imgBox.hidden = true; return; }
    const b = imgRect(selImg);
    imgBox.hidden = false; Object.assign(imgBox.style, { left: b.x + 'px', top: b.y + 'px', width: b.w + 'px', height: b.h + 'px' });
  }
  const origin = () => imageLayer.getBoundingClientRect();
  const imgAt = (e: MouseEvent): SImg | null => {
    const o = origin(), x = (e.clientX - o.left) / zoomOf(), y = (e.clientY - o.top) / zoomOf();
    const list = sheet().images ?? [];
    for (let i = list.length - 1; i >= 0; i--) { const b = imgRect(list[i]); if (x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h) return list[i]; }
    return null;
  };
  function commitImg(im: SImg, x: number, y: number, w: number, h: number) {
    const c = colAt(Math.max(ROWHEAD_W, x)), r = rowAt(Math.max(0, y - HEAD_H));
    change(() => { im.c = c; im.r = r; im.dx = Math.round(x - colX(c)); im.dy = Math.round(y - HEAD_H - rowY(r)); im.w = Math.round(w); im.h = Math.round(h); });
    imgSig = ''; renderImages(); placeImgSel();
  }
  gridEl.addEventListener('mousedown', (e) => {
    if (e.button !== 0) return;
    const t = e.target as HTMLElement;
    const hit = imgAt(e);
    if (!hit) { if (selImg) { selImg = null; placeImgSel(); } return; }
    e.preventDefault(); e.stopPropagation(); wrap.focus();
    selImg = hit; placeImgSel();
    const el = imageLayer.children[(sheet().images ?? []).indexOf(hit)] as HTMLElement | undefined;
    const b0 = imgRect(hit), sx = e.clientX, sy = e.clientY, ratio = hit.h / hit.w;
    let nb = { ...b0 };
    const mv = (m: MouseEvent) => {
      const dx = (m.clientX - sx) / zoomOf(), dy = (m.clientY - sy) / zoomOf();
      nb = { ...b0, x: b0.x + dx, y: b0.y + dy };
      nb.x = Math.max(ROWHEAD_W, nb.x); nb.y = Math.max(HEAD_H, nb.y);
      if (el) { el.style.left = nb.x + 'px'; el.style.top = nb.y + 'px'; }
      Object.assign(imgBox.style, { left: nb.x + 'px', top: nb.y + 'px' });
    };
    const up = () => {
      document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
      if (nb.x !== b0.x || nb.y !== b0.y) commitImg(hit, nb.x, nb.y, nb.w, nb.h);
    };
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    void t; void ratio;
  }, true);
  imgBox.addEventListener('mousedown', (e) => {
    const h = (e.target as HTMLElement).closest<HTMLElement>('.sih'); const im = selImg;
    if (!h || !im) return;
    e.preventDefault(); e.stopPropagation();
    const b0 = imgRect(im), sx = e.clientX, ratio = im.h / im.w, d = h.dataset.d!;
    const el = imageLayer.children[(sheet().images ?? []).indexOf(im)] as HTMLElement | undefined;
    let nb = { ...b0 };
    const mv = (m: MouseEvent) => {
      const dx = (m.clientX - sx) / zoomOf() * (d.endsWith('e') ? 1 : -1);
      const w = Math.max(24, b0.w + dx), hh = w * ratio;
      nb = { x: d.endsWith('w') ? b0.x + b0.w - w : b0.x, y: d.startsWith('n') ? b0.y + b0.h - hh : b0.y, w, h: hh };
      if (el) Object.assign(el.style, { left: nb.x + 'px', top: nb.y + 'px', width: nb.w + 'px', height: nb.h + 'px' });
      Object.assign(imgBox.style, { left: nb.x + 'px', top: nb.y + 'px', width: nb.w + 'px', height: nb.h + 'px' });
    };
    const up = () => {
      document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
      if (nb.w !== b0.w) commitImg(im, nb.x, nb.y, nb.w, nb.h);
    };
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
  });
  wrap.addEventListener('keydown', (e) => {
    if (!selImg || editing) return;
    const im = selImg;
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault(); e.stopImmediatePropagation();
      change(() => { sheet().images = (sheet().images ?? []).filter((x) => x !== im); if (!sheet().images!.length) delete sheet().images; });
      selImg = null; imgSig = ''; renderImages(); placeImgSel();
    } else if (e.key === 'Escape') { e.stopImmediatePropagation(); selImg = null; placeImgSel(); }
    else if (e.key.startsWith('Arrow')) {
      e.preventDefault(); e.stopImmediatePropagation();
      const st = e.shiftKey ? 10 : 1, b = imgRect(im);
      const nx = b.x + (e.key === 'ArrowLeft' ? -st : e.key === 'ArrowRight' ? st : 0), ny = b.y + (e.key === 'ArrowUp' ? -st : e.key === 'ArrowDown' ? st : 0);
      commitImg(im, Math.max(ROWHEAD_W, nx), Math.max(HEAD_H, ny), b.w, b.h);
    }
  }, true);
  gridEl.addEventListener('contextmenu', (e) => {
    if ((e.target as HTMLElement).closest('[data-rh],[data-ch],[data-all]')) return;
    const im = imgAt(e); if (!im) return;
    e.preventDefault(); e.stopImmediatePropagation();
    selImg = im; placeImgSel(); wrap.focus();
    const b = imgRect(im);
    const scale = (f: number) => () => commitImg(im, b.x, b.y, b.w * f, b.h * f);
    showCtxMenu(e.clientX, e.clientY, [
      ['Rozmiar 50%', scale(0.5)], ['Rozmiar 100% (bieżący)', () => placeImgSel()], ['Rozmiar 150%', scale(1.5)], ['Rozmiar 200%', scale(2)],
      ['Rozmiar oryginalny', () => { const i = new Image(); i.onload = () => commitImg(im, b.x, b.y, i.naturalWidth || b.w, i.naturalHeight || b.h); i.src = im.src; }],
      '-',
      ['Usuń obraz', () => { change(() => { sheet().images = (sheet().images ?? []).filter((x) => x !== im); if (!sheet().images!.length) delete sheet().images; }); selImg = null; imgSig = ''; renderImages(); placeImgSel(); }],
    ]);
  }, true);

  function insertImage() {
    if (sheet().protect) { toast(root, 'Arkusz jest chroniony.'); return; }
    const owner = sheet(), {ar, ac} = sel, before = state();
    const current = () => !leftWorkbook && root.isConnected && sheet() === owner && !owner.protect &&
      sel.ar === ar && sel.ac === ac && state() === before;
    const failed = () => { if (current()) toast(root,'Nie udało się odczytać obrazu.'); };
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*';
    inp.onchange = () => {
      const f = inp.files?.[0]; if (!f || !current()) return;
      const rd = new FileReader();
      rd.onerror = failed;
      rd.onload = () => {
        if (!current() || typeof rd.result !== 'string') return;
        const src = rd.result, img = new Image();
        img.onerror = failed;
        img.onload = () => {
          if (!current()) return;
          const {naturalWidth, naturalHeight} = img;
          if (!Number.isFinite(naturalWidth) || !Number.isFinite(naturalHeight) || naturalWidth <= 0 || naturalHeight <= 0) { failed(); return; }
          const k = Math.min(1,400/naturalWidth,400/naturalHeight);
          const w = Math.max(1,Math.round(naturalWidth*k)), h = Math.max(1,Math.round(naturalHeight*k));
          const picture = {src,r:ar,c:ac,dx:0,dy:0,w,h};
          change(() => { (owner.images ??= []).push(picture); });
          imgSig = ''; renderImages(); selImg = picture; placeImgSel();
        };
        img.src = src;
      };
      try { rd.readAsDataURL(f); } catch { failed(); }
    };
    inp.click();
  }
  // ---------- zmiana wysokości wiersza, autodopasowanie kolumny, uchwyt wypełniania
  function startRowResize(e: MouseEvent, r: number) { startAxisResize(e,r,'row'); }
  function startAxisResize(e:MouseEvent,index:number,axis:'row'|'col'){
    e.preventDefault();e.stopPropagation();
    if(sheet().protect){toast(root,'Arkusz jest chroniony.');return;}
    const owner=sheet(),row=axis==='row',minimum=row?10:30;
    const start=row?e.clientY:e.clientX, original=row?(rowHt(index)||ROW_H):colW(index);
    const active=()=>root.isConnected&&!leftWorkbook&&sheet()===owner;
    const clearPreview=()=>{resizePreview=null;clearGeometry();};
    const cleanup=()=>{
      document.removeEventListener('mousemove',move);document.removeEventListener('mouseup',up);
      window.removeEventListener('blur',cancel);window.removeEventListener('paker:leave',leave);
      window.removeEventListener('keydown',escape,true);
    };
    const leave=()=>{cleanup();clearPreview();};
    const cancel=()=>{leave();if(active())render();};
    const escape=(event:KeyboardEvent)=>{if(event.key==='Escape'){event.preventDefault();event.stopPropagation();cancel();}};
    const move=(m:MouseEvent)=>{
      if(!active()||owner.protect||m.buttons===0){cancel();return;}
      const value=Math.max(minimum,Math.round(original+((row?m.clientY:m.clientX)-start)/zoomOf()));
      if(!Number.isFinite(value))return;
      resizePreview={owner,axis,index,size:value};clearGeometry();render();
    };
    const up=()=>{
      const value=resizePreview?.size;
      leave();
      if(!active())return;
      if(owner.protect||value===undefined||value===original){render();return;}
      change(()=>{if(row)(owner.rowH??={})[index]=value;else owner.colW[index]=value;});
    };
    document.addEventListener('mousemove',move);document.addEventListener('mouseup',up);
    window.addEventListener('blur',cancel);window.addEventListener('paker:leave',leave);
    window.addEventListener('keydown',escape,true);
  }
  function autofitCol(c: number) {
    const cv = document.createElement('canvas').getContext('2d'); if (!cv) return;
    let best = 40;
    const sh = sheet(), occupied = new Set([...Object.keys(sh.cells), ...ev.spillOf(si).keys()]);
    for (const k of occupied) {
      const [r,col] = k.split(',').map(Number);
      if (col !== c || r < 0 || r >= MAX_ROWS) continue;
      const st = getCell(sh,r,c)?.s; cv.font = `${st?.i ? 'italic ' : ''}${st?.b ? 'bold ' : ''}${Math.round((st?.size ?? 11) * 4 / 3)}px ${st?.font ?? 'Calibri'}, Arial, sans-serif`;
      const txt = formatValue(ev.value(si, r, c), st?.fmt);
      for (const ln of txt.split('\n')) {
        const measured = cv.measureText(ln).width;
        if (Number.isFinite(measured)) best = Math.max(best, measured + 14);
      }
      if (best >= 600) break;
    }
    const width = Math.min(600, Math.round(best));
    if (width !== sh.colW[c]) change(() => { sh.colW[c] = width; });
  }
  function startFillDrag(e: MouseEvent) {
    e.preventDefault(); e.stopPropagation(); wrap.focus();
    if (sheet().protect) { toast(root, 'Arkusz jest chroniony.'); return; }
    const src = range(), sourceSheet=sheet(), sourceIndex=si, original={...sel};
    let tr=src.r2, tc=src.c2;
    const active=()=>root.isConnected&&si===sourceIndex&&sheet()===sourceSheet;
    const mv = (m:MouseEvent) => {
      if(!active() || m.buttons===0){cancel();return;}
      const td=document.elementFromPoint(m.clientX,m.clientY)?.closest<HTMLElement>('td.c');
      if(!td||!gridEl.contains(td))return;
      const r=Number(td.dataset.r), c=Number(td.dataset.c);
      if (Math.abs(r - src.r2) >= Math.abs(c - src.c2) || (r > src.r2 && c <= src.c2)) { tr = Math.max(src.r2, r); tc = src.c2; } else { tc = Math.max(src.c2, c); tr = src.r2; }
      if(sel.fr!==tr||sel.fc!==tc){sel={ar:src.r1,ac:src.c1,fr:tr,fc:tc};render();}
    };
    const cleanup=()=>{
      document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);
      window.removeEventListener('blur',cancel);window.removeEventListener('paker:leave',cancel);
    };
    const cancel=()=>{
      cleanup();
      if(active()){sel=original;render();}
    };
    const up=()=>{
      cleanup();
      if(!active())return;
      if(tr===src.r2&&tc===src.c2){sel=original;render();return;}
      const plan=planDragFill(wb,si,src,tr,tc);
      if(!plan.ok){sel=original;render();toast(root,plan.error);return;}
      if(plan.writes.length)change(()=>plan.writes.forEach(({r,c,cell})=>setCell(sheet(),r,c,cell)));
    };
    document.addEventListener('mousemove',mv);document.addEventListener('mouseup',up);
    window.addEventListener('blur',cancel,{once:true});window.addEventListener('paker:leave',cancel,{once:true});
  }

  // ---------- czyszczenie danych i zdjęcie tabeli
  function removeDuplicates() {
    const rect=range(),{r1,r2,c1,c2}=rect;
    if(r1===r2){toast(root,'Zaznacz zakres z kilkoma wierszami (razem z kolumnami, po których porównujemy).');return;}
    if(!pasteSize(r2-r1+1,c2-c1+1,r1,c1))return;
    const plan=planRemoveDuplicateRows(wb,si,rect);
    if(!plan.ok){toast(root,plan.error);return;}
    if(!plan.removed){toast(root,'Nie znaleziono duplikatów.');return;}
    if(plan.writes.length)change(()=>plan.writes.forEach(w=>setCell(sheet(),w.r,w.c,w.cell)));
    toast(root,`Usunięto duplikatów: ${plan.removed}.`);
  }
  async function cleanText() {
    const initial=range(),origin=sheet(),original={...sel};
    if(origin.protect){toast(root,'Arkusz jest chroniony.');return;}
    if(!pasteSize(initial.r2-initial.r1+1,initial.c2-initial.c1+1,initial.r1,initial.c1))return;
    const options=await dialog(root,'Oczyść tekst w zaznaczeniu',[{label:'Wielkość liter',value:'bez zmian',options:['bez zmian','WIELKIE','małe','Każde Słowo Wielką']},{label:'Usuń zbędne spacje (początek, koniec, podwójne)',value:'tak',options:['tak','nie']}]);
    if(!options||!root.isConnected)return;
    if(sheet()!==origin||sel.ar!==original.ar||sel.ac!==original.ac||sel.fr!==original.fr||sel.fc!==original.fc){
      toast(root,'Zmieniono zaznaczenie — czyszczenie anulowane.');return;
    }
    const writes:{r:number;c:number;cell:Cell|undefined}[]=[];
    for(let r=initial.r1;r<=initial.r2;r++)for(let c=initial.c1;c<=initial.c2;c++){
      const cell=getCell(origin,r,c);
      if(!cell||cell.f!==undefined||typeof cell.v!=='string')continue;
      let t=cell.v;
      if(options[1]==='tak')t=t.replace(/\s+/g,' ').trim();
      if(options[0]==='WIELKIE')t=t.toLocaleUpperCase('pl');
      else if(options[0]==='małe')t=t.toLocaleLowerCase('pl');
      else if(options[0].startsWith('Każde'))t=t.toLocaleLowerCase('pl').replace(/(^|\s|-)(\p{L})/gu,(_m,a:string,b:string)=>a+b.toLocaleUpperCase('pl'));
      if(t!==cell.v)writes.push({r,c,cell:{...cell,v:t}});
    }
    if(!writes.length){toast(root,'Nie zmieniono tekstu.');return;}
    const plan=planSparseWrites(wb,si,writes);
    if(!plan.ok){toast(root,plan.error);return;}
    change(()=>plan.writes.forEach(w=>setCell(sheet(),w.r,w.c,w.cell)));
    toast(root,`Zmieniono komórek: ${plan.writes.length}.`);
  }
  function highlightDuplicates() {
    if (!selectionFits() || sheet().protect) { if (sheet().protect) toast(root,'Arkusz jest chroniony.'); return; }
    const keys=duplicateCellKeys(range(),(r,c)=>ev.value(si,r,c));
    if(!keys.length){toast(root,'Brak powtórzeń.');return;}
    change(()=>keys.forEach(k=>{
      const cell=sheet().cells[k]??{};sheet().cells[k]={...cell,s:{...cell.s,bg:'#fed7d7'}};
    }));
    toast(root,`Podświetlono powtórzone komórki: ${keys.length}.`);
  }
  function insertExtractedTable(rows: string[][], startRow: number, startCol: number) {
    const sh = sheet();
    if (sh.protect) { toast(root,'Arkusz jest chroniony.'); return; }
    const width = rows.reduce((max,row) => Math.max(max,row.length),0);
    if (startRow + rows.length > MAX_ROWS || startCol + width > MAX_COLS) {
      toast(root,'Tabela wykracza poza granice arkusza.'); return;
    }
    if (sh.merges.some(m => m.r1 < startRow + rows.length && m.r2 >= startRow &&
        m.c1 < startCol + width && m.c2 >= startCol)) {
      toast(root,'Wybierz zakres bez scalonych komórek.'); return;
    }
    const spill = ev.spillOf(si);
    let occupied = false;
    for (const [i,row] of rows.entries()) for (const [j,text] of row.entries()) {
      const r = startRow + i, c = startCol + j, prev = getCell(sh,r,c);
      if (spill.has(key(r,c))) { toast(root,'Tabela nachodzi na wynik formuły tablicowej.'); return; }
      const rule = validationAt(sh,r,c);
      const error = rule && validateInput(rule,text,false);
      if (error) { toast(root,addr(r,c) + ': ' + error); return; }
      if (prev?.v != null || prev?.f !== undefined) occupied = true;
    }
    if (occupied && !confirm('Wstawienie tabeli zastąpi istniejące dane. Kontynuować?')) return;
    change(() => rows.forEach((row,i) => row.forEach((text,j) => {
      const r = startRow + i, c = startCol + j, prev = getCell(sh,r,c);
      // A table contains data. Explicit formula insertion is a separate action.
      const literal = text.startsWith('=') || /^[+-]?(?:0\d+|\d{16,})$/.test(text);
      const cell = literal ? {v:text, s:prev?.s, note:prev?.note} : parseUser(text,prev);
      setCell(sh,r,c,cell);
    })));
    toast(root, 'Wstawiono tabelę. Liczba wierszy: ' + rows.length + '.');
  }

  let cancelScan: (() => void) | undefined;
  let leftWorkbook = false;
  window.addEventListener('paker:leave', () => { leftWorkbook = true; cancelScan?.(); }, { once:true });
  function photoToSheet() {
    const target = sheet(), {ar,ac} = sel;
    if (target.protect) { toast(root,'Arkusz jest chroniony.'); return; }
    const s = loadAiSettings();
    if (!s.consent || (!s.key && s.provider !== 'openai')) { toast(root, 'Najpierw skonfiguruj Asystenta AI (✨ Asystent → ⚙).'); return; }
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*';
    inp.onchange = async () => {
      const file = inp.files?.[0]; if (!file) return;
      if (leftWorkbook || target !== sheet() || target.protect) return;
      cancelScan?.();
      const controller = typeof AbortController === 'function' ? new AbortController() : undefined;
      let task: ReturnType<typeof prepareScan> | undefined;
      let cancelled = false;
      const cancel = () => { cancelled = true; task?.cancel(); controller?.abort(); };
      cancelScan = cancel;
      toast(root, 'Odczytuję tabelę ze zdjęcia…');
      try {
        task = prepareScan(file,1800,0.88);
        const image = await task.result;
        if (!image || cancelled || target !== sheet() || target.protect) return;
        const out = await askVision(s, 'Odczytujesz tabele ze zdjęć i skanów. Zwróć WYŁĄCZNIE tabelę w formacie Markdown (| a | b |), bez komentarzy. Zachowaj liczby dokładnie tak, jak są na zdjęciu; nieczytelne komórki zostaw puste.', 'Odczytaj tabelę z tego zdjęcia.', [image],controller?.signal);
        if (cancelled) return;
        if (target !== sheet()) { toast(root,'Zmieniono arkusz. Nie wstawiono tabeli.'); return; }
        const t = extractTable(out); if (!t) { toast(root, 'Nie udało się odczytać tabeli ze zdjęcia.'); return; }
        insertExtractedTable(t,ar,ac);
      } catch (e) { if (!cancelled) toast(root, (e as Error).message); }
      finally { if (cancelScan === cancel) cancelScan = undefined; }
    };
    inp.click();
  }

  // ---------- kreator tabeli: budowanie arkusza
  function buildFromSpec(sp: TableSpec) {
    const current = sheet();
    const empty = !Object.keys(current.cells).length && !current.merges.length &&
      !current.images?.length && !current.charts?.length && !current.spark?.length &&
      !current.tables?.length && !current.links?.length && !current.cfx?.length && !current.dvx?.length && !current.af && !current.page &&
      !current.dv?.length && !current.cf?.length && !current.scales?.length && !current.foreign?.length &&
      current.printAreas===undefined && !current.visibility && !current.freeze?.rows && !current.freeze?.cols &&
      !Object.keys(current.colW).length && !Object.keys(current.rowH??{}).length &&
      !Object.keys(rowHiddenMap(current)??{}).length && !current.filter && !Object.keys(current.hiddenCols??{}).length;
    change(() => {
      if (!empty) {
        const cutName=(name:string,limit:number)=>name.slice(0,limit).replace(/[\uD800-\uDBFF]$/,'').replace(/^'+|'+$/g,'');
        const base = cutName(sp.title.replace(/[\\/?*[\]:]/g, ' ').trim(),31) || 'Tabela';
        const names = new Set(wb.sheets.map(s => s.name.toLowerCase()));
        let nm = base, k = 2;
        while (names.has(nm.toLowerCase())) {
          const suffix = ' ' + k++;
          nm = cutName(base,31 - suffix.length) + suffix;
        }
        wb.sheets.push(newSheet(nm)); si = wb.sheets.length - 1;
      }
      if (sp.invoice) { const r = buildInvoice(sheet(), sp.invoice, sp.emptyRows, sp.header); sel = { ar: r, ac: 1, fr: r, fc: 1 }; return; }
      const sh = sheet(); const top = sp.title ? 2 : 0; const nC = sp.cols.length;
      const FM: Record<string, string | undefined> = { money: '#,##0.00 "zł"', date: 'dd.mm.yyyy', time: 'hh:mm', percent: '0.00%', num: undefined, text: undefined };
      const bd = sp.borders ? 'tblr' : undefined;
      if (sp.title) setCell(sh, 0, 0, { v: sp.title, s: { b: true, size: 14 } });
      sp.cols.forEach((c, j) => {
        setCell(sh, top, j, { v: c.name, s: { b: true, color: '#ffffff', bg: sp.header, align: 'center', va: 'middle', wrap: true, bd } });
        sh.colW[j] = Math.max(80, Math.min(280, Math.round(c.name.length * 9 + 36)));
      });
      const nRows = sp.rows.length + sp.emptyRows;
      for (let i = 0; i < nRows; i++) for (let j = 0; j < nC; j++) {
        const v = sp.rows[i]?.[j]; const c = sp.cols[j];
        const s: Style = { ...(FM[c.kind] ? { fmt: FM[c.kind] } : {}), ...(bd ? { bd } : {}), ...(c.kind === 'text' ? {} : { align: 'right' as const }) };
        if (c.kind === 'date' || c.kind === 'time') s.align = 'center';
        const cell: Cell = { s: Object.keys(s).length ? s : undefined };
        if (v !== undefined && v !== '') cell.v = tableValue(v,c.kind);
        else if (sp.calc?.[j]) cell.f = sp.calc[j]!.replace(/#/g, String(top + 2 + i)).replace(/@/g, String(top + 1));
        if (cell.v !== undefined || cell.f || cell.s) setCell(sh, top + 1 + i, j, cell);
      }
      if (nRows && sp.cols.some((c) => c.sum)) {
        const r = top + 1 + nRows;
        setCell(sh, r, 0, { v: T('Razem'), s: { b: true, bg: '#edf2f7', ...(bd ? { bd } : {}) } });
        sp.cols.forEach((c, j) => {
          if (j === 0 && !c.sum) return;
          const cl = colName(j);
          setCell(sh, r, j, c.sum && nRows ? { f: `SUM(${cl}${top + 2}:${cl}${top + 1 + nRows})`, s: { b: true, bg: '#edf2f7', fmt: FM[c.kind], align: 'right', ...(bd ? { bd } : {}) } } : { s: { b: true, bg: '#edf2f7', ...(bd ? { bd } : {}) } });
        });
      }
      if (sp.budget && nRows) {
        const { category, expense, income } = sp.budget, x = nC + 1, first = top + 2, last = top + 1 + nRows;
        const area = (c: number) => `$${colName(c)}$${first}:$${colName(c)}$${last}`;
        const money = (f: string, bold = false): Cell => ({ f, s: { fmt: FM.money, align: 'right', ...(bold ? { b: true, bg: '#edf2f7' } : {}), ...(bd ? { bd } : {}) } });
        const label = (v: string, bold = false): Cell => ({ v: T(v), s: { ...(bold ? { b: true, bg: '#edf2f7' } : {}), ...(bd ? { bd } : {}) } });
        ['Kategoria', 'Wydatek', 'Przychód'].forEach((n, k) => setCell(sh, top, x + k, { v: T(n), s: { b: true, color: '#ffffff', bg: sp.header, align: 'center', va: 'middle', bd } }));
        sh.colW[x] = 150; sh.colW[x + 1] = 120; sh.colW[x + 2] = 120;
        const rest = top + 1 + BUDGET_CATEGORIES.length, total = rest + 1;
        BUDGET_CATEGORIES.forEach((n, k) => {
          const r = top + 1 + k, key = `$${colName(x)}${r + 1}`;
          setCell(sh, r, x, label(n));
          [expense, income].forEach((c, m) => setCell(sh, r, x + 1 + m, money(`SUMIF(${area(category)},${key},${area(c)})`)));
        });
        setCell(sh, rest, x, label('Inne')); setCell(sh, total, x, label('Razem', true)); setCell(sh, total + 1, x, label('Saldo', true));
        [expense, income].forEach((c, m) => {
          const cl = colName(x + 1 + m);
          setCell(sh, rest, x + 1 + m, money(`${cl}${total + 1}-SUM(${cl}${top + 2}:${cl}${rest})`));
          setCell(sh, total, x + 1 + m, money(`SUM(${area(c)})`, true));
        });
        setCell(sh, total + 1, x + 1, { s: { b: true, bg: '#edf2f7', ...(bd ? { bd } : {}) } });
        setCell(sh, total + 1, x + 2, money(`${colName(x + 2)}${total + 1}-${colName(x + 1)}${total + 1}`, true));
        // Lista rozwijana w kolumnie kategorii; nazwy na liście można zmieniać.
        (sh.dv ??= []).push({ r1: top + 1, c1: category, r2: top + nRows, c2: category, kind: 'list', items: [], src: `$${colName(x)}$${top + 2}:$${colName(x)}$${rest + 1}` });
        sh.colW[category] = 150;
      }
      sh.freeze = { rows: top + 1, cols: 0 };
      sel = { ar: top + 1, ac: 0, fr: top + 1, fc: 0 };
    });
    renderTabs(); toast(root, sp.invoice ? 'Faktura gotowa. Wpisz pozycje, a sumy policzą się same.' : 'Tabela gotowa. Wpisz dane lub popraw nagłówki ręcznie.');
  }

  // ---------- polecenia głosowe i wpisywanie danych głosem
  const BG: Record<string, string> = { czerwony: '#fed7d7', zielony: '#c6f6d5', zolty: '#fefcbf', niebieski: '#bee3f8', szary: '#e2e8f0', pomaranczowy: '#feebc8', fioletowy: '#e9d8fd' };
  const colFromName = (t: string) => { let c = 0; for (const ch of t.toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64; return c - 1; };
  function sheetCommand(n: string): boolean {
    let m: RegExpExecArray | null; const click = (id: string) => { $(id).click(); return true; };
    const invalid = () => { toast(root, 'Sprawdź adres i rozmiar zakresu.'); return true; };
    const position = (col: string, row: string) => {
      const r = (toNum(row) ?? 0) - 1, c = colFromName(col);
      return r >= 0 && r < MAX_ROWS && c >= 0 && c < MAX_COLS ? {r,c} : null;
    };
    if ((m = /^(?:idz|przejdz|skocz|wroc) do (?:komorki )?([a-z]{1,3})(?: ?(\d+)| ([a-z]+))$/.exec(n))) {
      const p = position(m[1], m[2] || m[3]);
      if (!p) return invalid();
      select(p.r, p.c); return true;
    }
    if ((m = /^zaznacz (?:od )?([a-z]{1,3}) ?(\d+|[a-z]+) do ([a-z]{1,3}) ?(\d+|[a-z]+)$/.exec(n))) {
      const a = position(m[1],m[2]), b = position(m[3],m[4]);
      if (!a || !b || (Math.abs(a.r-b.r)+1)*(Math.abs(a.c-b.c)+1) > 100000) return invalid();
      sel = { ar:a.r, ac:a.c, fr:b.r, fc:b.c }; scrollTo(a.r,a.c); render(); return true;
    }
    if (n === 'poczatek arkusza') { select(0,0); return true; }
    if (n === 'koniec danych') { const u = usedRange(sheet()); select(u.rows-1,u.cols-1); return true; }
    if (n === 'ukryj kolumny') { hideCols(); return true; }
    if (n === 'pokaz wszystkie kolumny') { showCols(); return true; }
    if (n === 'ukryj wiersze') { hideRows(); return true; }
    if (n === 'pokaz wszystkie wiersze') { clearFilter(); return true; }
    if (/^(nastepna kolumna|w prawo|tab|dalej)$/.test(n)) { select(sel.ar, sel.ac + 1); return true; }
    if (/^(poprzednia kolumna|w lewo)$/.test(n)) { select(sel.ar, Math.max(0, sel.ac - 1)); return true; }
    if (/^(nastepny wiersz|w dol|enter|nizej)$/.test(n)) { select(sel.ar + 1, sel.ac); return true; }
    if (/^(w gore|wyzej|poprzedni wiersz)$/.test(n)) { select(Math.max(0, sel.ar - 1), sel.ac); return true; }
    if (/^(cofnij|anuluj)$/.test(n)) return click('undo');
    if (/^(ponow|przywroc)$/.test(n)) return click('redo');
    if (/^(pogrub|pogrubienie)$/.test(n)) return click('bold');
    if (/^(pochyl|kursywa|pochylenie)$/.test(n)) return click('italic');
    if (/^(podkresl|podkreslenie)$/.test(n)) return click('underline');
    if (/^(suma|autosuma|zsumuj)$/.test(n)) return click('sum');
    if (/^(sortuj rosnaco|sortuj od a do z)$/.test(n)) return click('sortasc');
    if (/^(sortuj malejaco|sortuj od z do a)$/.test(n)) return click('sortdesc');
    if (/^(wstaw wiersz|dodaj wiersz)$/.test(n)) return click('addrow');
    if (/^(usun wiersz)$/.test(n)) return click('delrow');
    if (/^(wstaw kolumne|dodaj kolumne)$/.test(n)) return click('addcol');
    if (/^(usun kolumne)$/.test(n)) return click('delcol');
    if (/^(scal|scal komorki|rozdziel komorki)$/.test(n)) {
      const {r1,r2,c1,c2} = range();
      const merged = sheet().merges.some(x => x.r1 <= r2 && x.r2 >= r1 && x.c1 <= c2 && x.c2 >= c1);
      if (merged !== (n === 'rozdziel komorki')) return true;
      if (!merged) {
        for (let r=r1;r<=r2;r++) for (let c=c1;c<=c2;c++) {
          const cell = getCell(sheet(), r, c);
          if ((r !== r1 || c !== c1) && (cell?.v != null || cell?.f)) {
            toast(root, 'Scalenie usunęłoby dane. Sprawdź zaznaczenie.'); return true;
          }
        }
      }
      return click('merge');
    }
    if (/^(do lewej|wyrownaj do lewej)$/.test(n)) return click('al-left');
    if (/^(wysrodkuj|do srodka)$/.test(n)) return click('al-center');
    if (/^(do prawej|wyrownaj do prawej)$/.test(n)) return click('al-right');
    if (/^(zamroz|odmroz)$/.test(n)) {
      const f = sheet().freeze;
      return Boolean(f?.rows || f?.cols) === (n === 'odmroz') ? click('freeze') : true;
    }
    if (/^zamroz (?:pierwszy wiersz|wiersz|pierwsza kolumne)$/.test(n)) {
      const column = n.endsWith('kolumne');
      change(() => { sheet().freeze = {rows: column ? 0 : 1, cols: column ? 1 : 0}; });
      return true;
    }
    if (/^(obramowanie|ramka|dodaj obramowanie|wszystkie krawedzie)$/.test(n)) { styleSel((st) => { st.bd = 'tblr'; }); return true; }
    if (/^(bez obramowania|usun obramowanie)$/.test(n)) { styleSel((st) => { delete st.bd; }); return true; }
    if ((m = /^kolor tla (\w+)$/.exec(n)) && BG[m[1]]) { styleSel((st) => { st.bg = BG[m![1]]; }); return true; }
    if (/^(bez tla|usun tlo)$/.test(n)) { styleSel((st) => { delete st.bg; }); return true; }
    if (/^(waluta|format waluty|zlotowki)$/.test(n)) { styleSel((st) => { st.fmt = '#,##0.00 "zł"'; }); return true; }
    if (/^(procent|format procentowy)$/.test(n)) { styleSel((st) => { st.fmt = '0%'; }); return true; }
    if (/^(data|format daty)$/.test(n)) { styleSel((st) => { st.fmt = 'dd.mm.yyyy'; }); return true; }
    if ((m = /^wykres (kolumnowy|liniowy|kolowy|slupkowy|warstwowy)$/.exec(n))) { chartType({ kolumnowy: 'column', liniowy: 'line', kolowy: 'pie', slupkowy: 'bar', warstwowy: 'area' }[m[1]]!)(); return true; }
    if (/^(wyczysc|usun zawartosc|wyczysc komorki)$/.test(n)) { clearContents(); return true; }
    if (/^(kreator|kreator tabeli|stworz tabele|nowa tabela)$/.test(n)) return click('tblwiz');
    if (/^(zapisz|zapisz plik)$/.test(n)) return click('save');
    if ((m = /^(?:szerokosc kolumny|kolumna) (\d{2,3})$/.exec(n))) { const w = Number(m[1]); change(() => { for (let c = range().c1; c <= range().c2; c++) sheet().colW[c] = w; }); return true; }
    return false;
  }
  const sheetVoice = createVoice({
    root, onState: (on) => root.querySelector('#voice')?.classList.toggle('rec', on),
    hint: 'Mów dane do aktywnej komórki (każda wypowiedź = jedna komórka, potem w dół). Polecenia: „idź do B7”, „następna kolumna”, „pogrub”, „suma”, „obramowanie”, „kolor tła żółty”, „wykres kolumnowy”, „kreator tabeli”, „cofnij”, „koniec”.',
    command: (n) => sheetCommand(n),
    text: (said, literal) => {
      if (sheet().protect) { toast(root, 'Arkusz jest chroniony.'); return; }
      const {ar,ac}=sel,prev=getCell(sheet(),ar,ac);
      const t = said.trim().replace(/[.!?]$/, ''); const num = /^-?\d+([ ,.]\d+)*$/.test(t) ? t.replace(/\s/g, '') : t;
      const cell=literal?{s:prev?.s,note:prev?.note,v:said}:typedPercent(parseUser(num,prev),num);
      if(applyCellInput(ar,ac,cell))select(ar+1,ac);
    },
  });
  $('voice').addEventListener('click', () => void sheetVoice.toggle());

  // ---------- mysz
  let dragging = false;
  gridEl.addEventListener('mousedown', (e) => {
    if (e.button !== 0 || (e.ctrlKey && /Mac/.test(navigator.platform))) return;
    const t = e.target as HTMLElement;
    const rz = t.closest<HTMLElement>('[data-rz]');
    if (rz) { startResize(e, Number(rz.dataset.rz)); return; }
    const rrz = t.closest<HTMLElement>('[data-rrz]');
    if (rrz) { startRowResize(e, Number(rrz.dataset.rrz)); return; }
    if (t.closest('[data-dl]')) { e.preventDefault(); e.stopPropagation(); if (editing) commitEdit('none'); openList(); return; }
    const fhTd = t.closest<HTMLElement>('td.c.fh');
    if (fhTd && !editing) { const b = fhTd.getBoundingClientRect(); if (e.clientX >= b.right - 9 && e.clientY >= b.bottom - 9) { startFillDrag(e); return; } }
    const afb = t.closest<HTMLElement>('[data-af]');
    if (afb) { e.preventDefault(); e.stopPropagation(); if (editing) commitEdit('none'); const cellEl = afb.closest<HTMLElement>('td.c')!; if (sheet().protect) { toast(root, 'Arkusz jest chroniony.'); return; } tools.openFilter(Number(cellEl.dataset.r), Number(afb.dataset.af), cellEl.getBoundingClientRect()); return; }
    const td = t.closest<HTMLElement>('td.c');
    if (td) {
      const r = Number(td.dataset.r), c = Number(td.dataset.c);
      if ((e.ctrlKey || e.metaKey) && !editing) { const ln = tools.cellLink(r, c); if (ln) { e.preventDefault(); tools.openLink(ln); return; } }
      if (editing && /[=+\-*/^(,;&<>]$/.test(editor.value) && editor.value.startsWith('=')) {
        e.preventDefault();
        editor.value += addr(r, c); fx.value = editor.value; editor.focus();
        return;
      }
      if (editing) commitEdit('none');
      e.preventDefault();
      wrap.focus();
      // na telefonie drugie dotknięcie zaznaczonej komórki otwiera edycję (jak w aplikacjach Google i Microsoft)
      if (isPhone() && !e.shiftKey && painter === undefined && sel.ar === r && sel.ac === c && sel.fr === r && sel.fc === c) { startEdit(r, c); return; }
      if (e.shiftKey) { sel.fr = r; sel.fc = c; render(); } else { sel = { ar: r, ac: c, fr: r, fc: c }; render(); }
      // render() odbudowuje komórki, więc zdarzenie dblclick nie trafia w <td> – podwójne kliknięcie łapiemy tu
      if (e.detail === 2 && !e.shiftKey) { startEdit(r, c); return; }
      dragging = true;
      return;
    }
    const ch = t.closest<HTMLElement>('[data-ch]');
    if (ch) { const c = Number(ch.dataset.ch); sel = e.shiftKey ? { ...sel, fc: c, fr: dims().rows - 1 } : { ar: 0, ac: c, fr: dims().rows - 1, fc: c }; render(); return; }
    const rh = t.closest<HTMLElement>('[data-rh]');
    if (rh) { const r = Number(rh.dataset.rh); sel = e.shiftKey ? { ...sel, fr: r, fc: dims().cols - 1 } : { ar: r, ac: 0, fr: r, fc: dims().cols - 1 }; render(); return; }
    if (t.closest('[data-all]')) { sel = { ar: 0, ac: 0, fr: dims().rows - 1, fc: dims().cols - 1 }; render(); }
  });
  // zaznaczanie przeciąganiem: pozycję komórki ustalamy z punktu pod kursorem (render odbudowuje <td>)
  document.addEventListener('mousemove', (e) => {
    if (!dragging) return;
    if (e.buttons === 0) { dragging = false; return; }
    const td = document.elementFromPoint(e.clientX, e.clientY)?.closest<HTMLElement>('td.c');
    if (td) { const r = Number(td.dataset.r), c = Number(td.dataset.c); if (r !== sel.fr || c !== sel.fc) { sel.fr = r; sel.fc = c; render(); } }
  });
  let painter: Style | null | undefined; let painterSticky = false;
  $('tblwiz').addEventListener('click', () => {
    commitEdit();
    const owner=sheet(),book=wb,before=state();
    if(owner.protect){toast(root,'Arkusz jest chroniony.');return;}
    openTableWizard(root,spec=>{
      if(leftWorkbook||!root.isConnected||wb!==book||sheet()!==owner||owner.protect||state()!==before||editing){
        if(!leftWorkbook&&root.isConnected)toast(root,'Skoroszyt został zmieniony. Nie wstawiono tabeli.');
        return;
      }
      buildFromSpec(spec);
    });
  });
  const painterBtn = $('painter');
  const painterOff = () => { painter = undefined; painterSticky = false; painterBtn.classList.remove('on'); };
  painterBtn.addEventListener('click', () => { if (painter !== undefined) { painterOff(); return; } painter = { ...(getCell(sheet(), sel.ar, sel.ac)?.s ?? {}) }; painterBtn.classList.add('on'); toast(root, 'Zaznacz komórki, które mają dostać to formatowanie.'); wrap.focus(); });
  painterBtn.addEventListener('dblclick', () => {
    painter = { ...(getCell(sheet(), sel.ar, sel.ac)?.s ?? {}) };
    painterSticky = true; painterBtn.classList.add('on');
  });
  const paintSelection = () => {
    if (painter === undefined || !dragging || leftWorkbook || !root.isConnected) return;
    const ps = painter, owner = sheet(), original = {...sel};
    setTimeout(() => {
      if (leftWorkbook || !root.isConnected || sheet() !== owner || painter !== ps ||
          sel.ar !== original.ar || sel.ac !== original.ac || sel.fr !== original.fr || sel.fc !== original.fc) return;
      if (!painterSticky) painterOff();
      if (!selectionFits()) return;
      change(() => forEachSel((r, c) => { const cell = getCell(sheet(), r, c) ?? {}; setCell(sheet(), r, c, { ...cell, s: Object.keys(ps ?? {}).length ? { ...ps } : undefined }); }));
    }, 0);
  };
  document.addEventListener('mouseup', paintSelection);
  window.addEventListener('paker:leave',()=>document.removeEventListener('mouseup',paintSelection),{once:true});
  const stopDrag = () => { dragging = false; };
  document.addEventListener('mouseup', stopDrag);
  gridEl.addEventListener('dblclick', (e) => {
    const rzd = (e.target as HTMLElement).closest<HTMLElement>('[data-rz]');
    if (rzd) { autofitCol(Number(rzd.dataset.rz)); return; }
    const rrd = (e.target as HTMLElement).closest<HTMLElement>('[data-rrz]');
    if (rrd) { change(() => { delete sheet().rowH?.[Number(rrd.dataset.rrz)]; }); return; }
    const td = (e.target as HTMLElement).closest<HTMLElement>('td.c');
    if (td) startEdit(Number(td.dataset.r), Number(td.dataset.c));
  });
  function startResize(e: MouseEvent, c: number) { startAxisResize(e,c,'col'); }
  wrap.addEventListener('scroll', () => { if (dirty || draftOwners.has(wb)) persistSoon(); if (editing) { placeEditor(); return; } if (scrollFrame || (wrap.scrollTop === drawnAt.top && wrap.scrollLeft === drawnAt.left)) return; scrollFrame = requestAnimationFrame(() => { scrollFrame = 0; render(); }); });
  const resizeGrid = () => { if (wrap.isConnected) render(); };
  const ro = typeof ResizeObserver === 'function' ? new ResizeObserver(resizeGrid) : null;
  if (ro) ro.observe(wrap);
  else window.addEventListener('resize', resizeGrid);
  window.addEventListener('paker:leave', () => {
    ro?.disconnect();
    window.removeEventListener('resize', resizeGrid);
  }, {once:true});

  // ---------- klawiatura
  function selectionFits() {
    const {r1,r2,c1,c2} = range();
    return pasteSize(r2-r1+1,c2-c1+1,r1,c1);
  }
  function forEachSel(fn: (r: number, c: number) => void) {
    const { r1, r2, c1, c2 } = range();
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) fn(r, c);
  }
  function styleSel(patch: (s: Style) => void) {
    if (!selectionFits()) return;
    change(() => forEachSel((r, c) => {
      const cell = getCell(sheet(), r, c) ?? {};
      const s: Style = { ...cell.s };
      patch(s);
      for (const k of Object.keys(s) as (keyof Style)[]) if (s[k] === undefined || s[k] === false || s[k] === '') delete s[k];
      setCell(sheet(), r, c, { ...cell, s: Object.keys(s).length ? s : undefined });
    }));
  }
  const toggle = (k: 'b' | 'i' | 'u') => { const on = !getCell(sheet(), sel.ar, sel.ac)?.s?.[k]; styleSel((s) => { s[k] = on; }); };

  wrap.addEventListener('keydown', (e) => {
    if (editing || e.isComposing || e.keyCode === 229) return;
    const mod = e.ctrlKey || e.metaKey;
    if (e.altKey && !mod && e.key === 'ArrowDown' && validationAt(sheet(), sel.ar, sel.ac)?.kind === 'list') { e.preventDefault(); openList(); return; }
    const move = (dr: number, dc: number) => {
      e.preventDefault();
      if (mod) { // Ctrl+strzałka: skok do krawędzi danych
        const u = usedRange(sheet());
        const tr = dr > 0 ? Math.max(0, u.rows - 1) : dr < 0 ? 0 : sel.fr;
        const tc = dc > 0 ? Math.max(0, u.cols - 1) : dc < 0 ? 0 : sel.fc;
        select(tr, tc, e.shiftKey);
      } else if (e.shiftKey) select(sel.fr + dr, sel.fc + dc, true);
      else select(sel.ar + dr, sel.ac + dc);
    };
    switch (e.key) {
      case 'ArrowDown': return move(1, 0);
      case 'ArrowUp': return move(-1, 0);
      case 'ArrowLeft': return move(0, -1);
      case 'ArrowRight': return move(0, 1);
      case 'PageDown': case 'PageUp': {
        e.preventDefault();
        if (mod) {
          const index=adjacentVisibleSheetIndex(wb.sheets,si,e.key==='PageDown'?1:-1);
          if(index>=0)activateSheet(wb.sheets[index]);
          return;
        }
        return select(sel.ar+(e.key==='PageDown'?20:-20),sel.ac);
      }
      case 'Home': e.preventDefault(); return select(mod ? 0 : sel.ar, 0);
      case 'Enter': e.preventDefault(); return select(sel.ar + (e.shiftKey ? -1 : 1), sel.ac);
      case 'Tab': e.preventDefault(); return select(sel.ar, sel.ac + (e.shiftKey ? -1 : 1));
      case 'F2': e.preventDefault(); return startEdit(sel.ar, sel.ac);
      case 'Delete': case 'Backspace': e.preventDefault(); return clearContents();
      default: break;
    }
    if (mod) {
      switch (e.key.toLowerCase()) {
        case 'z': e.preventDefault(); return e.shiftKey ? redo() : undo();
        case 'y': e.preventDefault(); return redo();
        case 'b': e.preventDefault(); return toggle('b');
        case 'i': e.preventDefault(); return toggle('i');
        case 'u': e.preventDefault(); return toggle('u');
        case 'a': e.preventDefault(); sel = { ar: 0, ac: 0, fr: dims().rows - 1, fc: dims().cols - 1 }; return render();
        case 'd': e.preventDefault(); return fill('down');
        case 'r': e.preventDefault(); return fill('right');
        case 's': e.preventDefault(); return void save(lastFmt, download, true);
        case 'o': e.preventDefault(); return $<HTMLInputElement>('fileinput').click();
        default: return;
      }
    }
    if (e.key.length === 1 && !e.altKey) { e.preventDefault(); startEdit(sel.ar, sel.ac, e.key); }
  });

  function fill(dir: 'down' | 'right') {
    const plan = planFill(wb, si, range(), dir);
    if (!plan.ok) { toast(root, plan.error); return; }
    if (!plan.writes.length) return;
    change(() => plan.writes.forEach(({r,c,cell}) => setCell(sheet(), r, c, cell)));
  }

  // ---------- schowek
  const toTsv = () => {
    const { r1, r2, c1, c2 } = range();
    const rows: string[] = [],cells=clipboardCells(sheet(),ev,si,{r1,r2,c1,c2});
    let length=0;
    for (let r = r1; r <= r2; r++) {
      const line: string[] = [];
      for (let c = c1; c <= c2; c++) {
        const cell = getCell(sheet(), r, c);
        const value = formatValue(ev.value(si, r, c), cell?.s?.fmt);
        const field=encodeClipboardField(value,c1===c2);
        length+=field.length+1;
        if(length>10000000)return null;
        line.push(field);
      }
      rows.push(line.join('\t'));
    }
    return { text: rows.join('\n'), cells, r: r1, c: c1 };
  };
  const clipType = 'application/x-paker-sheet-id';
  function copySelection(e: ClipboardEvent, cut: boolean) {
    if (editing) return;
    e.preventDefault();
    if (!e.clipboardData) return;
    const rect=range(),{r1,r2,c1,c2}=rect;
    if(!pasteSize(r2-r1+1,c2-c1+1,r1,c1))return;
    if(cut){
      const preflight=planCellWrites(wb,si,rect,[]);
      if(!preflight.ok){toast(root,preflight.error);return;}
    }
    const t=toTsv();
    if(!t){toast(root,'Tekst schowka jest zbyt duży.');return;}
    const token = Date.now() + '-' + Math.random();
    try { e.clipboardData.setData('text/plain', t.text); }
    catch { toast(root,'Nie udało się skopiować danych.'); return; }
    try { e.clipboardData.setData(clipType,token); }
    catch { clip=null; if (cut) toast(root,'Skopiowano sam tekst. Oryginał pozostaje w arkuszu.'); return; }
    clip = { ...t, sheet:sheet().name, token, cut };
    if(cut) change(()=>{for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)setCell(sheet(),r,c,undefined);});
  }
  wrap.addEventListener('copy', e => copySelection(e,false));
  wrap.addEventListener('cut', e => copySelection(e,true));
  function pasteSize(height:number,width:number,r1:number,c1:number):boolean {
    if(!height||!width)return false;
    if(r1+height>MAX_ROWS||c1+width>MAX_COLS||height*width>100000){
      toast(root,'Dane nie mieszczą się w dozwolonym zakresie (do 100 000 komórek).');return false;
    }
    return true;
  }
  function applyPaste(r1:number,c1:number,height:number,width:number,writes:{r:number;c:number;cell:Cell|undefined}[],after?:()=>void){
    const plan=planCellWrites(wb,si,{r1,c1,r2:r1+height-1,c2:c1+width-1},writes);
    if(!plan.ok){toast(root,plan.error);return;}
    if(!plan.writes.length)return;
    change(()=>{
      plan.writes.forEach(w=>setCell(sheet(),w.r,w.c,w.cell));
      after?.();
      sel={ar:r1,ac:c1,fr:r1+height-1,fc:c1+width-1};
    });
  }
  function pasteText(text:string,valuesOnly=false){
    if(!text)return;
    if(text.length>10000000){toast(root,'Tekst schowka jest zbyt duży.');return;}
    const {r1,c1}=range();
    let lines:string[][];
    try {lines=parseClipboardTsv(text);}
    catch(error){toast(root,error instanceof Error?error.message:'Nieprawidłowe dane schowka.');return;}
    const height=lines.length,width=lines.reduce((w,line)=>Math.max(w,line.length),0);
    if(!pasteSize(height,width,r1,c1))return;
    const writes:{r:number;c:number;cell:Cell|undefined}[]=[];
    lines.forEach((line,i)=>line.forEach((val,j)=>{
      const r=r1+i,c=c1+j,prev=getCell(sheet(),r,c),parsed=parseUser(val,prev);
      // A values-only text paste never turns formula-looking text into a formula,
      // and retains the destination style and note, not inferred number formats.
      const cell=valuesOnly?{v:parsed?.f!==undefined?val:parsed?.v,s:prev?.s,note:prev?.note}:parsed;
      writes.push({r,c,cell});
    }));
    applyPaste(r1,c1,height,width,writes);
  }
  wrap.addEventListener('paste', e => {
    if(editing)return;
    e.preventDefault();
    const data=e.clipboardData;
    if(!data)return;
    const local=clip&&data.getData(clipType)===clip.token?clip:null;
    if(!local){pasteText(data.getData('text/plain'));return;}
    const {r1,c1}=range(),height=local.cells.length,width=local.cells.reduce((w,line)=>Math.max(w,line.length),0);
    if(!pasteSize(height,width,r1,c1))return;
    const dr=local.cut?0:r1-local.r,dc=local.cut?0:c1-local.c;
    const writes:{r:number;c:number;cell:Cell|undefined}[]=[];
    local.cells.forEach((row,i)=>row.forEach((cell,j)=>writes.push({r:r1+i,c:c1+j,cell:copyShiftedCell(cell,dr,dc)})));
    applyPaste(r1,c1,height,width,writes,()=>{if(local.cut){local.cut=false;local.r=r1;local.c=c1;}});
  });
  // ---------- pasek narzędzi
  const click = (id: string, fn: () => void) => $(id).addEventListener('click', () => { fn(); wrap.focus(); });
  click('undo', undo); click('redo', redo);
  click('bold', () => toggle('b')); click('italic', () => toggle('i')); click('underline', () => toggle('u'));
  click('al-left', () => styleSel((s) => { s.align = s.align === 'left' ? undefined : 'left'; }));
  click('al-center', () => styleSel((s) => { s.align = s.align === 'center' ? undefined : 'center'; }));
  click('al-right', () => styleSel((s) => { s.align = s.align === 'right' ? undefined : 'right'; }));
  $<HTMLInputElement>('color').addEventListener('input', (e) => { const v = (e.target as HTMLInputElement).value; styleSel((s) => { s.color = v; }); });
  $<HTMLInputElement>('fill').addEventListener('input', (e) => { const v = (e.target as HTMLInputElement).value; styleSel((s) => { s.bg = v; }); });
  $<HTMLSelectElement>('numfmt').addEventListener('change', (e) => { const v = (e.target as HTMLSelectElement).value; styleSel((s) => { s.fmt = v || undefined; }); wrap.focus(); });
  click('merge', () => {
    const rect=range(),{r1,r2,c1,c2}=rect,sh=sheet();
    if(sh.protect){toast(root,'Arkusz jest chroniony.');return;}
    if(!pasteSize(r2-r1+1,c2-c1+1,r1,c1))return;
    const overlaps=(m:{r1:number;r2:number;c1:number;c2:number})=>m.r1<=r2&&m.r2>=r1&&m.c1<=c2&&m.c2>=c1;
    if(sh.merges.some(overlaps)){change(()=>{sh.merges=sh.merges.filter(m=>!overlaps(m));});return;}
    if(r1===r2&&c1===c2)return;
    const preflight=planCellWrites(wb,si,rect,[]);
    if(!preflight.ok){toast(root,preflight.error);return;}
    for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
      if(r===r1&&c===c1)continue;
      const cell=getCell(sh,r,c);
      if(cell&&(cell.f!==undefined||(cell.v!==undefined&&cell.v!=='')||cell.note)){
        toast(root,'Scalanie anulowane: zakres zawiera dane lub notatki poza pierwszą komórką.');return;
      }
    }
    change(()=>{sh.merges.push(rect);});
  });
  click('sum', () => {
    const { r1,r2,c1,c2 } = range();
    const sh = sheet();
    if(!pasteSize(r2-r1+1,c2-c1+1,r1,c1))return;
    const sums: [number,number,string][] = [];
    if (r1 === r2 && c1 === c2) {
      let top = r1, left = c1;
      while (top > 0 && typeof ev.value(si,top-1,c1) === 'number') top--;
      if (top < r1) sums.push([r1,c1,addr(top,c1)+':'+addr(r1-1,c1)]);
      else {
        while (left > 0 && typeof ev.value(si,r1,left-1) === 'number') left--;
        if (left < c1) sums.push([r1,c1,addr(r1,left)+':'+addr(r1,c1-1)]);
      }
    } else if (c1 === c2 || r2-r1 >= c2-c1) {
      for (let c=c1;c<=c2;c++) sums.push([r2+1,c,addr(r1,c)+':'+addr(r2,c)]);
    } else {
      for (let r=r1;r<=r2;r++) sums.push([r,c2+1,addr(r,c1)+':'+addr(r,c2)]);
    }
    if (!sums.length) { toast(root,'Brak liczb powyżej lub po lewej stronie.'); return; }
    for (const [r,c] of sums) {
      const cell = getCell(sh,r,c);
      if (r >= MAX_ROWS || c >= MAX_COLS || cell?.v != null || cell?.f !== undefined ||
          sh.merges.some(m => r>=m.r1 && r<=m.r2 && c>=m.c1 && c<=m.c2)) {
        toast(root,'Autosuma wymaga pustych, niescalonych komórek na wyniki.'); return;
      }
    }
    const writes=sums.map(([r,c,ref])=>({r,c,cell:{...getCell(sh,r,c),f:'SUM('+ref+')'}}));
    const plan=planSparseWrites(wb,si,writes);
    if(!plan.ok){toast(root,plan.error);return;}
    change(()=>plan.writes.forEach(w=>setCell(sh,w.r,w.c,w.cell)));
  });
  const sortSel = (desc: boolean, area?: { r1: number; r2: number; c1: number; c2: number }, by = sel.ac) => {
    let { r1, r2, c1, c2 } = area ?? range();
    if (!area && r1 === r2 && c1 === c2) { const u = usedRange(sheet()); r1 = 0; r2 = u.rows - 1; c1 = 0; c2 = u.cols - 1; }
    if (r2 < r1 || c2 < c1) return;
    if (r2 >= MAX_ROWS || c2 >= MAX_COLS || (r2-r1+1)*(c2-c1+1)>100000) {
      toast(root,'Sortuj mniejszy zakres w granicach edytora (do 100 000 komórek).'); return;
    }
    const rect={r1,r2,c1,c2};
    const preflight=planCellWrites(wb,si,rect,[]);
    if(!preflight.ok){toast(root,preflight.error);return;}
    const rows: { cells: (Cell | undefined)[]; key: any; original:number }[] = [];
    for (let r = r1; r <= r2; r++) {
      const cells: (Cell | undefined)[] = [];
      for (let c = c1; c <= c2; c++) cells.push(getCell(sheet(), r, c));
      rows.push({ cells, key: ev.value(si, r, by >= c1 && by <= c2 ? by : c1), original:r });
    }
    const rank = (v: any) => (v === null || v === '' ? 3 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    rows.sort((a, b) => {
      const ra = rank(a.key), rb = rank(b.key);
      if (ra === 3 || rb === 3) return ra - rb; // puste zawsze na końcu
      const d = ra !== rb ? ra - rb : ra === 0 ? a.key - b.key : String(a.key).localeCompare(String(b.key), 'pl', { sensitivity: 'base' });
      return desc ? -d : d;
    });
    const writes=rows.flatMap((row,i)=>row.original===r1+i?[]:row.cells.map((cell,j)=>({r:r1+i,c:c1+j,cell:cell?.f===undefined?cell:{...cell,f:shiftFormula(cell.f,r1+i-row.original,0)}})));
    if(!writes.length)return;
    const plan=planCellWrites(wb,si,rect,writes);
    if(!plan.ok){toast(root,plan.error);return;}
    change(()=>plan.writes.forEach(({r,c,cell})=>setCell(sheet(),r,c,cell)));
  };
  click('freeze', () => {
    const sh = sheet();
    if (sh.freeze && (sh.freeze.rows || sh.freeze.cols)) { change(() => { sh.freeze = undefined; }); toast(root, 'Odmrożono wiersze i kolumny'); return; }
    if (!sel.ar && !sel.ac) { toast(root, 'Zaznacz komórkę pod wierszami i na prawo od kolumn, które mają zostać zamrożone (np. B2 zamraża wiersz 1 i kolumnę A).'); return; }
    change(() => { sh.freeze = { rows: sel.ar, cols: sel.ac }; });
    toast(root, `Zamrożono: ${sel.ar} wier. i ${sel.ac} kol.`);
  });

  click('sortasc', () => sortSel(false)); click('sortdesc', () => sortSel(true));

  // ---------- formatowanie komórek (okno)
  const FONT_LIST = ['Calibri', 'Arial', 'Cambria', 'Courier New', 'Georgia', 'Tahoma', 'Times New Roman', 'Verdana'];
  function selectionOwner() {
    const owner = sheet(), before = {...sel};
    return () => !leftWorkbook && root.isConnected && sheet() === owner &&
      sel.ar === before.ar && sel.ac === before.ac && sel.fr === before.fr && sel.fc === before.fc;
  }
  function formatDialog() {
    if (!selectionFits()) return;
    const current = selectionOwner();
    const cur = getCell(sheet(), sel.ar, sel.ac)?.s ?? {};
    const bg = document.createElement('div'); bg.className = 'modal-bg';
    bg.innerHTML = `<form class="modal wide cell-format"><h3>Formatuj komórki</h3>
      <div class="grid2"><label>Czcionka<select id="fc-font"><option value="">(bez zmian)</option>${FONT_LIST.map((f) => `<option ${f === cur.font ? 'selected' : ''}>${f}</option>`).join('')}</select></label>
      <label>Rozmiar (pt)<input id="fc-size" type="number" min="6" max="72" step="any" value="${cur.size ?? ''}" placeholder="bez zmian"></label></div>
      <div class="border-heading">Obramowanie <span id="fc-caption" aria-live="polite"></span></div><div id="fc-bd"></div>
      <label>Własny format liczby<input id="fc-numfmt" type="text" maxlength="160" placeholder="bez zmian, np. 0.000 &quot;kg&quot;" autocomplete="off"></label>
      <label>Pozycja w pionie<select id="fc-va"><option value="">(bez zmian)</option><option value="top">Do góry</option><option value="middle">Środek</option><option value="bottom">Do dołu</option></select></label>
      <div class="grid2"><label>Grubość linii<select id="fc-bw"><option value="">(bez zmian)</option><option value="thin">Cienka</option><option value="medium">Średnia</option><option value="thick">Gruba</option></select></label>
      <label>Kolor linii<select id="fc-bc"><option value="">(bez zmian)</option><option value="#000000">Czarny</option><option value="#808080">Szary</option><option value="#c00000">Czerwony</option><option value="#2f855a">Zielony</option><option value="#2b6cb0">Niebieski</option></select></label></div>
      <div class="grid2"><label>Zawijanie tekstu<select id="fc-wrap"><option value="">(bez zmian)</option><option value="on">Włącz</option><option value="off">Wyłącz</option></select></label>
      <label>Kolor tła<select id="fc-bgc"><option value="">(bez zmian)</option><option value="none">Brak</option></select></label></div>
      <div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div></form>`;
    root.appendChild(bg);
    const borderMode = mountBorders(bg, cur, range(), sheet());
    const g = <T extends HTMLElement>(id: string) => bg.querySelector<T>('#' + id)!;
    const close = () => { bg.remove(); wrap.focus(); };
    bg.querySelector('[data-x=cancel]')!.addEventListener('click', close);
    bg.addEventListener('mousedown', (e) => { if (e.target === bg) close(); });
    bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault();
      if (!current() || !selectionFits()) { close(); return; }
      const font = g<HTMLSelectElement>('fc-font').value, size = parseFloat(g<HTMLInputElement>('fc-size').value), bd = borderMode();
      const va = g<HTMLSelectElement>('fc-va').value as Style['va'] | '', wr = g<HTMLSelectElement>('fc-wrap').value, bgc = g<HTMLSelectElement>('fc-bgc').value;
      const bw = g<HTMLSelectElement>('fc-bw').value, bc = g<HTMLSelectElement>('fc-bc').value;
      const numberFormat=g<HTMLInputElement>('fc-numfmt').value.trim();
      if(numberFormat&&!isEditableNumberFormat(numberFormat)){
        toast(root,'Nieobsługiwany lub nieprawidłowy kod formatu liczby.');return;
      }
      const { r1, r2, c1, c2 } = range();
      change(() => forEachSel((r, c) => {
        const cell = getCell(sheet(), r, c) ?? {};
        const s: Style = { ...cell.s };
        if (font) s.font = font; if (size > 0) s.size = size;
        if(numberFormat){
          if(/^general$/i.test(numberFormat))delete s.fmt;
          else s.fmt=numberFormat;
        }
        if (va) s.va = va; if (wr) s.wrap = wr === 'on' ? true : undefined; if (bgc === 'none') delete s.bg;
        if (bd) {
          const edges = cellBorder(bd,{r1,r2,c1,c2},r,c,s.bd);
          if (edges) s.bd = edges; else delete s.bd;
        }
        if (bw) s.bw = bw === 'thin' ? undefined : (bw as Style['bw']);
        if (bc) s.bc = bc === '#000000' ? undefined : bc;
        if (!s.bd) { delete s.bw; delete s.bc; }
        setCell(sheet(), r, c, { ...cell, s: Object.keys(s).length ? s : undefined });
      }));
      close();
    });
  }
  click('fmtcells', formatDialog);

  // ---------- formatowanie warunkowe i poprawność danych
  const modal = (html: string) => {
    const bg = document.createElement('div'); bg.className = 'modal-bg';
    bg.innerHTML = `<form class="modal wide">${html}</form>`; root.appendChild(bg);
    const close = () => { bg.remove(); wrap.focus(); };
    bg.addEventListener('mousedown', (e) => { if (e.target === bg) close(); });
    bg.querySelector('[data-x=cancel]')?.addEventListener('click', close);
    return { bg, close, g: <T extends HTMLElement>(id: string) => bg.querySelector<T>('#' + id)! };
  };
  const rangeLabel = (g: { r1: number; c1: number; r2: number; c2: number }) => `${addr(g.r1, g.c1)}${g.r1 === g.r2 && g.c1 === g.c2 ? '' : ':' + addr(g.r2, g.c2)}`;
  const SCALES: [string, string[] | null][] = [
    ['Biały → zielony', ['#ffffff', '#63be7b']], ['Zielony → biały', ['#63be7b', '#ffffff']],
    ['Czerwony → żółty → zielony', ['#f8696b', '#ffeb84', '#63be7b']], ['Zielony → żółty → czerwony', ['#63be7b', '#ffeb84', '#f8696b']],
    ['Biały → niebieski', ['#ffffff', '#5a8ac6']], ['Usuń skale z zaznaczenia', null],
  ];
  async function sparkDialog() {
    if (!selectionFits()) return;
    const g = range(), current = selectionOwner();
    const r = await dialog(root, 'Minigrafy', [
      { label: `Zakres docelowy ${rangeLabel(g)} — zakres danych (np. A1:F5)`, value: '' },
      { label: 'Rodzaj', value: 'Liniowy', options: ['Liniowy', 'Słupkowy', 'Usuń minigrafy'] },
      { label: 'Kolor', value: '#2b6cb0', type: 'color' },
    ]);
    if (!r || !current()) return;
    const inG = (x: Sparkline) => x.r1 >= g.r1 && x.r1 <= g.r2 && x.c1 >= g.c1 && x.c1 <= g.c2;
    if (r[1] === 'Usuń minigrafy') { change(() => { const sh = sheet(); sh.spark = (sh.spark ?? []).filter((x) => !inG(x)); if (!sh.spark.length) delete sh.spark; }); return; }
    const m = /^\s*\$?([A-Za-z]+)\$?(\d+)\s*(?::\s*\$?([A-Za-z]+)\$?(\d+))?\s*$/.exec(r[0]);
    const a = m && parseAddr(m[1] + m[2]), b = m && parseAddr((m[3] ?? m[1]) + (m[4] ?? m[2]));
    if (!a || !b) { toast(root, 'Podaj zakres danych, np. A1:F5.'); return; }
    const src = { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
    const nr = g.r2 - g.r1 + 1, nc = g.c2 - g.c1 + 1, sr = src.r2 - src.r1 + 1, sc = src.c2 - src.c1 + 1;
    if (!pasteSize(sr,sc,src.r1,src.c1)) return;
    const out: Sparkline[] = [];
    const type = r[1] === 'Słupkowy' ? 'column' : 'line';
    for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) {
      let s2 = src;
      if (nr * nc > 1) {
        if (nc === 1 && sr === nr) s2 = { ...src, r1: src.r1 + i, r2: src.r1 + i };
        else if (nr === 1 && sc === nc) s2 = { ...src, c1: src.c1 + j, c2: src.c1 + j };
        else if (nc === 1 && sc === nr) s2 = { ...src, c1: src.c1 + i, c2: src.c1 + i };
        else if (nr === 1 && sr === nc) s2 = { ...src, r1: src.r1 + j, r2: src.r1 + j };
        else { toast(root, 'Rozmiar zakresu danych nie pasuje do zaznaczonych komórek.'); return; }
      }
      out.push({ r1: g.r1 + i, c1: g.c1 + j, r2: g.r1 + i, c2: g.c1 + j, src: s2, type, color: r[2] || '#2b6cb0' });
    }
    change(() => { const sh = sheet(); sh.spark = [...(sh.spark ?? []).filter((x) => !inG(x)), ...out]; });
  }
  async function scaleDialog() {
    if (!selectionFits()) return;
    const g = range(), current = selectionOwner();
    const r = await dialog(root, 'Skala kolorów', [{ label: `Zakres ${rangeLabel(g)} — wybierz skalę`, value: SCALES[2][0], options: SCALES.map((x) => x[0]) }]);
    if (!r || !current()) return;
    const pick = SCALES.find((x) => x[0] === r[0]); if (!pick) return;
    change(() => {
      const sh = sheet();
      sh.scales = (sh.scales ?? []).filter((x) => !(x.r1 <= g.r2 && x.r2 >= g.r1 && x.c1 <= g.c2 && x.c2 >= g.c1));
      if (pick[1]) sh.scales.push({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2, colors: pick[1] });
      if (!sh.scales.length) delete sh.scales;
    });
  }
  function condDialog() {
    const owner=sheet(),current=selectionOwner();
    const { r1, r2, c1, c2 } = range();
    const render2 = () => (owner.cf ?? []).map((g, i) => `<div class="rule-i"><span class="sw" style="background:${conditionalColor(g.bg) ?? '#fff'};color:${conditionalColor(g.color) ?? '#000'};font-weight:${g.b ? 700 : 400}">Aa</span> ${esc(rangeLabel(g))}: ${esc(OP_LABEL[g.op])}${['empty', 'notempty'].includes(g.op) ? '' : ' ' + esc(g.v1 ?? '')}${g.op === 'between' ? ' i ' + esc(g.v2 ?? '') : ''}<button type="button" class="btn" data-del="${i}">Usuń</button></div>`).join('') || '<div class="cmt-e">Brak reguł w tym arkuszu.</div>';
    const m = modal(`<h3>Formatowanie warunkowe</h3><div id="cf-list" class="rule-list">${render2()}</div>
      <div class="lbl2">Nowa reguła dla zaznaczenia ${esc(rangeLabel({ r1, c1, r2, c2 }))}</div>
      <div class="grid2"><label>Gdy wartość jest<select id="cf-op">${(Object.keys(OP_LABEL) as CondOp[]).map((o) => `<option value="${o}">${OP_LABEL[o]}</option>`).join('')}</select></label>
      <label>Wartość<input id="cf-v1" type="text"></label></div>
      <div class="grid2"><label id="cf-v2l" hidden>i<input id="cf-v2" type="text"></label></div>
      <div class="grid3"><label>Kolor tekstu<input id="cf-color" type="color" value="#9c0006"></label><label>Kolor tła<input id="cf-bg" type="color" value="#ffc7ce"></label><label class="chk"><input id="cf-b" type="checkbox"> Pogrubienie</label></div>
      <div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Zamknij</button><button class="btn primary">Dodaj regułę</button></div>`);
    const upd = () => { const o = m.g<HTMLSelectElement>('cf-op').value; m.g('cf-v1').hidden = ['empty', 'notempty'].includes(o); m.g('cf-v2l').hidden = o !== 'between'; };
    m.g('cf-op').addEventListener('change', upd); upd();
    const live=()=>{
      if(!current()){m.close();return false;}
      if(owner.protect){toast(root,'Arkusz jest chroniony.');return false;}
      return true;
    };
    m.bg.addEventListener('click', (e) => {
      const d=(e.target as HTMLElement).dataset.del;
      if(d==null||!live())return;
      const i=Number(d);
      if(!Number.isSafeInteger(i)||i<0||i>=(owner.cf?.length??0))return;
      change(()=>{owner.cf!.splice(i,1);if(!owner.cf!.length)delete owner.cf;});
      m.g('cf-list').innerHTML=render2();
    });
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault();
      if(!live())return;
      const op = m.g<HTMLSelectElement>('cf-op').value as CondOp;
      const rule: CondRule = { r1, c1, r2, c2, op, v1: m.g<HTMLInputElement>('cf-v1').value, v2: m.g<HTMLInputElement>('cf-v2').value, color: m.g<HTMLInputElement>('cf-color').value, bg: m.g<HTMLInputElement>('cf-bg').value, b: m.g<HTMLInputElement>('cf-b').checked || undefined };
      change(() => { (owner.cf ??= []).push(rule); });
      m.g('cf-list').innerHTML = render2();
    });
  }
  function dvDialog() {
    const target=range(),{r1,r2,c1,c2}=target,owner=sheet();
    const cur=validationAt(owner,r1,c1);
    const m = modal(`<h3>Poprawność danych — ${esc(rangeLabel({ r1, c1, r2, c2 }))}</h3>
      <label>Zezwalaj na<select id="dv-kind"><option value="none">Dowolną wartość</option><option value="list" ${cur?.kind === 'list' ? 'selected' : ''}>Listę (rozwijana)</option><option value="whole" ${cur?.kind === 'whole' ? 'selected' : ''}>Liczbę całkowitą</option><option value="decimal" ${cur?.kind === 'decimal' ? 'selected' : ''}>Liczbę dziesiętną</option><option value="textLength" ${cur?.kind==='textLength'?'selected':''}>Długość tekstu</option><option value="date" ${cur?.kind==='date'?'selected':''}>Datę</option><option value="time" ${cur?.kind==='time'?'selected':''}>Godzinę</option></select></label>
      <label id="dv-il">Elementy listy (po przecinku)<input id="dv-items" type="text" value="${esc((cur?.items ?? []).join(', '))}" placeholder="np. Tak, Nie, Może"></label>
      <div id="dv-nl"><label>Warunek<select id="dv-mode"><option value="">Dozwolony zakres</option><option value="equal" ${cur?.exclude==='equal'?'selected':''}>Różne od wartości</option><option value="between" ${cur?.exclude==='between'?'selected':''}>Poza zakresem</option></select></label>
      <div class="grid2"><label><span id="dv-min-label">Minimum</span><input id="dv-min" type="text" value="${esc(String(cur?.min ?? ''))}"></label><label id="dv-max-label">Maksimum<input id="dv-max" type="text" value="${esc(String(cur?.max ?? ''))}"></label></div>
      <div id="dv-strict" class="grid2"><label class="chk"><input id="dv-min-strict" type="checkbox" ${cur?.minExclusive?'checked':''}> Powyżej minimum</label><label class="chk"><input id="dv-max-strict" type="checkbox" ${cur?.maxExclusive?'checked':''}> Poniżej maksimum</label></div>
      <div class="lbl2" id="dv-hint"></div></div>
      <div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div>`);
    const upd = () => {
      const k=m.g<HTMLSelectElement>('dv-kind').value,mode=m.g<HTMLSelectElement>('dv-mode').value;
      m.g('dv-il').hidden=k!=='list';m.g('dv-nl').hidden=!validationBoundKind(k);
      m.g('dv-max-label').hidden=mode==='equal';m.g('dv-strict').hidden=mode!=='';
      m.g('dv-min-label').textContent=mode==='equal'?'Wartość':'Minimum';
      m.g('dv-hint').textContent=k==='date'?'Wpisz datę (np. 31.12.2026) lub numer seryjny.':k==='time'?'Wpisz godzinę (np. 14:30) lub ułamek doby.':k==='textLength'?'Wpisz liczbę znaków.':'';
    };
    m.g('dv-kind').addEventListener('change',upd);m.g('dv-mode').addEventListener('change',upd);upd();
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault();
      if (leftWorkbook || !root.isConnected || sheet()!==owner) { m.close(); return; }
      if (owner.protect) { toast(root,'Arkusz jest chroniony.'); return; }
      const k=m.g<HTMLSelectElement>('dv-kind').value;
      let rule:Validation|undefined;
      if(k==='list'){
        const raw=m.g<HTMLInputElement>('dv-items').value;
        const items=cur?.kind==='list'&&raw===(cur.items??[]).join(', ')
          ? [...(cur.items??[])] : raw.split(',').map(x=>x.trim()).filter(Boolean);
        if(!items.length){toast(root,'Podaj co najmniej jedną dozwoloną wartość.');return;}
        rule={...target,kind:k,items};
      }else if(validationBoundKind(k)){
        const mode=m.g<HTMLSelectElement>('dv-mode').value;
        const bounds=validationBounds(k,m.g<HTMLInputElement>('dv-min').value,m.g<HTMLInputElement>('dv-max').value,
          mode==='equal'||mode==='between'?mode:undefined,
          m.g<HTMLInputElement>('dv-min-strict').checked,m.g<HTMLInputElement>('dv-max-strict').checked);
        if(!bounds){toast(root,'Podaj poprawne granice i wymagane wartości warunku.');return;}
        rule={...target,...bounds};
      }
      const rest=replaceValidation(owner.dv??[],target,rule);
      if(JSON.stringify(rest)!==JSON.stringify(owner.dv??[]))change(()=>{
        if(rest.length)owner.dv=rest;else delete owner.dv;
      });
      m.close();
    });
  }
  function noteDialog() {
    const owner = sheet(), {ar, ac} = sel;
    const cur = getCell(owner, ar, ac)?.note ?? '';
    const m = modal(`<h3>Notatka — ${esc(addr(sel.ar, sel.ac))}</h3>
      <label>Treść notatki<textarea id="nt-t" rows="5" style="width:100%">${esc(cur)}</textarea></label>
      <div class="row">${cur ? '<button type="button" class="btn" data-x="del">Usuń notatkę</button>' : ''}<span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div>`);
    const apply = (t: string) => {
      if (leftWorkbook || !root.isConnected || sheet() !== owner || sel.ar !== ar || sel.ac !== ac) return;
      const old = getCell(owner, ar, ac);
      if ((old?.note ?? '') !== cur || t === cur) return;
      change(() => {
        const ce = {...old};
        if (t) ce.note = t; else delete ce.note;
        setCell(owner, ar, ac, ce);
      });
    };
    m.bg.querySelector('form')!.addEventListener('submit', (e) => { e.preventDefault(); apply(m.g<HTMLTextAreaElement>('nt-t').value.trim()); m.close(); });
    m.bg.querySelector('[data-x=del]')?.addEventListener('click', () => { apply(''); m.close(); });
  }
  function pivotDialog() {
    const owner = sheet(), book = wb, before = importState();
    const { r1, r2, c1, c2 } = range();
    if (r2 - r1 < 1 || c2 - c1 < 1) { toast(root, 'Zaznacz dane z nagłówkami (min. 2 wiersze i 2 kolumny), np. całą tabelę.'); return; }
    if(!pasteSize(r2-r1+1,c2-c1+1,r1,c1))return;
    const rows: unknown[][] = [];
    for (let r = r1; r <= r2; r++) { const row: unknown[] = []; for (let c = c1; c <= c2; c++) row.push(ev.value(si, r, c)); rows.push(row); }
    const m = modal(`<h3>Tabela przestawna — ${esc(rangeLabel({ r1, c1, r2, c2 }))}</h3>
      <div id="pv-config" style="max-height:55vh;overflow:auto"></div>
      <p class="cmt-e">Wynik trafi do nowego arkusza jako tabela wartości (odśwież, tworząc ją ponownie po zmianie danych).</p>
      <div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">Utwórz</button></div>`);
    const config=mountPivotConfigurator(m.g<HTMLElement>('pv-config'),rows);
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault();
      if (leftWorkbook || !root.isConnected || wb !== book || sheet() !== owner || importState() !== before) {
        m.close(); toast(root, 'Zmieniono źródło — tabela przestawna anulowana.'); return;
      }
      if (owner.protect) { toast(root, 'Arkusz jest chroniony.'); return; }
      let res: ReturnType<typeof buildPivotTable>;
      try { res = buildPivotTable(rows, config.getSpec()); }
      catch (error) { toast(root, (error as Error).message); return; }
      change(() => {
        let n = 1; while (wb.sheets.some((s) => s.name.toLowerCase() === `przestawna${n}`)) n++;
        const ns = newSheet(`Przestawna${n}`);
        writePivotTable(ns,res); wb.sheets.push(ns); si = wb.sheets.length - 1; sel = { ar: 0, ac: 0, fr: 0, fc: 0 };
      });
      renderTabs(); m.close();
    });
  }
  click('pivotbtn', pivotDialog);
  click('cfbtn', condDialog); click('dvbtn', dvDialog);
  // lista rozwijana: podpowiedzi w polu edycji
  const dl = document.createElement('datalist'); dl.id = 'dvlist'; root.appendChild(dl);
  /** Wartość z listy tak, jak pokazuje ją komórka (np. 23% zamiast 0.23). */
  const listLabel = (x: string, r: number, c: number) => { const f = getCell(sheet(), r, c)?.s?.fmt; return f && x.trim() && Number.isFinite(Number(x)) ? formatValue(Number(x), f) : x; };
  function openList() {
    const { ar: r, ac: c } = sel, owner = sheet(), rule = validationAt(owner, r, c), at = gridEl.querySelector(`td.c[data-r="${r}"][data-c="${c}"]`)?.getBoundingClientRect();
    if (rule?.kind !== 'list' || owner.protect || !at) return;
    tools.pickList((rule.items ?? []).map((x) => [x, listLabel(x, r, c)]), at, (x) => {
      if (leftWorkbook || !root.isConnected || sheet() !== owner || owner.protect) return;
      // Liczba z listy trafia do komórki jako liczba, a reszta dokładnie tak, jak jest na liście.
      const prev = getCell(owner, r, c), n = Number(x), numeric = !!x.trim() && Number.isFinite(n) && String(n) === x;
      applyCellInput(r, c, { s: prev?.s, note: prev?.note, v: numeric ? n : x }, true); render(); wrap.focus();
    });
  }
  editor.addEventListener('focus', () => {
    if (!editing) return; const dv = validationAt(sheet(), editing.r, editing.c);
    if (dv?.kind === 'list') { dl.innerHTML = (dv.items ?? []).map((x) => `<option value="${esc(listLabel(x, editing!.r, editing!.c))}">`).join(''); editor.setAttribute('list', 'dvlist'); } else editor.removeAttribute('list');
  });

  // ---------- filtr wg wartości (ukrywanie wierszy)
  function filterByCell() {
    const sh = sheet(), occupied = dataRowSet(sh,ev,si);
    let top = sel.ar, bottom = sel.ar;
    while (top > 0 && occupied.has(top - 1)) top--;
    while (bottom + 1 < MAX_ROWS && occupied.has(bottom + 1)) bottom++;
    if (sel.ar === top) { toast(root, 'Zaznacz komórkę pod nagłówkiem (w wierszu z danymi), po której filtrować.'); return; }
    const txt = (r:number)=>filterValue(ev.value(si,r,sel.ac));
    const want=txt(sel.ar),matches=want.toLowerCase(),filtered:Record<number,true>={};
    for(let r=top+1;r<=bottom;r++)if(txt(r).toLowerCase()!==matches)filtered[r]=true;
    if(sh.af&&sel.ar>sh.af.r1&&sel.ar<=sh.af.r2&&sel.ac>=sh.af.c1&&sel.ac<=sh.af.c2){const af=sh.af,i=sel.ac-af.c1;change(()=>{af.cols[i]=want===''?{vals:[],blank:true}:{vals:[want]};applyFilters(sh,(r,c)=>ev.value(si,r,c));});return;}
    change(() => { delete sh.af; sh.filterHidden=filtered;sh.filter={r1:top,r2:bottom,c:sel.ac,value:want}; });
    toast(root, `Filtr: tylko „${want || '(puste)'}”. Wiersze odfiltrowane: ${Object.keys(filtered).length}.`);
  }
  const selRange = () => ({ r1: Math.min(sel.ar, sel.fr), r2: Math.max(sel.ar, sel.fr), c1: Math.min(sel.ac, sel.fc), c2: Math.max(sel.ac, sel.fc) });
  const hideCols = () => { const g = selRange(); change(() => { const sh = sheet(); sh.hiddenCols ??= {}; for (let c = g.c1; c <= g.c2; c++) sh.hiddenCols[c] = true; }); toast(root, 'Ukryto kolumny. Odkryjesz je: Widok → Pokaż wszystkie kolumny.'); };
  const showCols = () => { if (!Object.keys(sheet().hiddenCols ?? {}).length) return; change(() => { delete sheet().hiddenCols; }); toast(root, 'Pokazano wszystkie kolumny.'); };
  const hideRows = () => { const g = selRange(); change(() => { const sh = sheet(); sh.hidden ??= {}; for (let r = g.r1; r <= g.r2; r++) sh.hidden[r] = true; }); };
  async function namesDialog() {
    const owner = sheet(), book = wb, before = snapshot();
    const g = selRange(); const sn = owner.name;
    const ref = `'${sn.replace(/'/g, "''")}'!$${colName(g.c1)}$${g.r1 + 1}` + (g.r1 !== g.r2 || g.c1 !== g.c2 ? `:$${colName(g.c2)}$${g.r2 + 1}` : '');
    const cur = wb.names ?? [];
    const r = await dialog(root, 'Nazwane zakresy', [
      { label: `Istniejące: ${cur.length ? cur.map((n) => `${n.name} = ${n.ref}`).join('; ') : '(brak)'}`, value: 'Dodaj lub zmień', options: ['Dodaj lub zmień', 'Usuń'] },
      { label: 'Nazwa (litery, cyfry, _ ; np. Przychody)', value: '' },
      { label: 'Zakres (domyślnie bieżące zaznaczenie)', value: ref },
    ]);
    if (!r) return;
    if (leftWorkbook || !root.isConnected || wb !== book || sheet() !== owner || snapshot() !== before) {
      toast(root, 'Zmieniono skoroszyt — edycja nazwy anulowana.'); return;
    }
    const name = r[1].trim();
    if (!name) return;
    const existing = cur.find(n => n.name.toLowerCase() === name.toLowerCase());
    if (r[0] === 'Usuń') { if (!existing) return; change(() => { wb.names = cur.filter((n) => n.name.toLowerCase() !== name.toLowerCase()); if (!wb.names.length) delete wb.names; }); return; }
    if (!validRangeName(name)) { toast(root, 'Niepoprawna nazwa (nie może być adresem komórki ani wartością logiczną).'); return; }
    const z = r[2].trim();
    if (!validNamedRange(z,wb)) { toast(root, 'Niepoprawny zakres lub nieistniejący arkusz (np. Arkusz1!A1:B5).'); return; }
    if (existing?.name === name && existing.ref === z) return;
    change(() => { wb.names = [...cur.filter((n) => n.name.toLowerCase() !== name.toLowerCase()), { name, ref: z }]; });
    toast(root, `Zapisano nazwę „${name}”. Użyj jej w formułach, np. =SUMA(${name}).`);
  }
  const clearDataFilter = () => { const sh=sheet();if(!sh.filter&&!sh.filterHidden)return;change(()=>{delete sh.filter;if(sh.af)sh.af.cols={};for(const t of sh.tables??[])if(t.filter)t.filter={};delete sh.filterHidden;});toast(root,'Usunięto filtr; ręcznie ukryte wiersze pozostają ukryte.'); };
  const clearFilter = () => { const sh=sheet();if(!Object.keys(rowHiddenMap(sh)??{}).length&&!sh.filter)return;change(()=>{delete sh.hidden;delete sh.filterHidden;delete sh.filter;if(sh.af)sh.af.cols={};for(const t of sh.tables??[])if(t.filter)t.filter={};});toast(root,'Pokazano wszystkie wiersze.'); };

  // ---------- menu prawego przycisku
  async function readClip(valuesOnly=false){
    const origin=sheet(),original={...sel};
    try{
      const text=await navigator.clipboard.readText();
      if(!root.isConnected)return;
      if(sheet()!==origin||sel.ar!==original.ar||sel.ac!==original.ac||sel.fr!==original.fr||sel.fc!==original.fc){
        toast(root,'Zmieniono zaznaczenie — wklejanie anulowane.');return;
      }
      pasteText(text,valuesOnly);
    }catch{toast(root,'Przeglądarka zablokowała odczyt schowka — użyj Ctrl+V.');}
  }
  const clearContents = () => {
    const rect=range(),{r1,r2,c1,c2}=rect;
    if(!pasteSize(r2-r1+1,c2-c1+1,r1,c1))return;
    const writes:{r:number;c:number;cell:Cell|undefined}[]=[];
    for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
      const cell=getCell(sheet(),r,c);
      if(cell&&(cell.v!==undefined||cell.f!==undefined))writes.push({r,c,cell:{s:cell.s,note:cell.note}});
    }
    const plan=planCellWrites(wb,si,rect,writes);
    if(!plan.ok){toast(root,plan.error);return;}
    if(plan.writes.length)change(()=>plan.writes.forEach(w=>setCell(sheet(),w.r,w.c,w.cell)));
  };
  // Context actions on row/column headers use actual axis indices, not just
  // the currently virtualised DOM cells. All writes retain existing guards.
  type HeaderAxis='row'|'col';
  function headerMenu(axis:HeaderAxis,index:number,x:number,y:number) {
    const row=axis==='row',limit=row?MAX_ROWS:MAX_COLS;
    if(!Number.isInteger(index)||index<0||index>=limit)return;
    if(editing)commitEdit('none');
    const owner=sheet(),book=wb;
    const g=range(),d=dims(),u=usedRange(owner);
    const full=row ? g.c1===0&&g.c2>=Math.max(25,u.cols-1) : g.r1===0&&g.r2>=Math.max(99,u.rows-1);
    const from=row?g.r1:g.c1,to=row?g.r2:g.c2;
    const first=full&&index>=from&&index<=to?from:index;
    const last=full&&index>=from&&index<=to?to:index;
    // Keep visual selection bounded by the viewport/data, while structural
    // and sparse-clear operations apply across the complete logical axis.
    sel=row?{ar:first,ac:0,fr:last,fc:d.cols-1}:{ar:0,ac:first,fr:d.rows-1,fc:last};
    selImg=null;placeImgSel();wrap.focus();render();
    const before={...sel};
    const current=()=>!leftWorkbook&&root.isConnected&&wb===book&&sheet()===owner
      &&sel.ar===before.ar&&sel.ac===before.ac&&sel.fr===before.fr&&sel.fc===before.fc;
    const run=(fn:()=>unknown)=>()=>{if(current())return fn();};
    const count=last-first+1;
    const inAxis=(r:number,c:number)=>{const n=row?r:c;return n>=first&&n<=last;};
    const clearAxis=()=>{
      const writes:{r:number;c:number;cell:Cell|undefined}[]=[];
      for(const [k,cell] of Object.entries(owner.cells)){
        const [r,c]=k.split(',').map(Number);
        if(inAxis(r,c)&&(cell.f!==undefined||cell.v!==undefined))writes.push({r,c,cell:{s:cell.s,note:cell.note}});
      }
      const plan=planSparseWrites(wb,si,writes);
      if(!plan.ok){toast(root,plan.error);return;}
      if(plan.writes.length)change(()=>plan.writes.forEach(w=>setCell(owner,w.r,w.c,w.cell)));
    };
    const sizeMap=()=>row?owner.rowH:owner.colW;
    const min=row?10:30,max=row?546:1790,defaultSize=row?ROW_H:DEF_COL_W;
    const setSize=async()=>{
      if(owner.protect)return;
      const title=row?'Wysokość wiersza…':'Szerokość kolumny…';
      const original=sizeMap()?.[first]??defaultSize;
      const result=await dialog(root,title,[{label:'Rozmiar (px)',value:String(original),type:'number'}]);
      if(!result||!current()||owner.protect)return;
      const n=Number(result[0]);
      if(!result[0].trim()||!Number.isInteger(n)||n<min||n>max){toast(root,T('Nieprawidłowy rozmiar.'));return;}
      if(Array.from({length:count},(_,i)=>sizeMap()?.[first+i]??defaultSize).every(v=>v===n))return;
      change(()=>{
        const map=row?(owner.rowH??={}):owner.colW;
        for(let i=first;i<=last;i++)map[i]=n;
      });
    };
    const optimalSize=()=>{
      if(owner.protect)return;
      const sizes=new Map<number,number>();
      const occupied=new Set([...Object.keys(owner.cells),...ev.spillOf(si).keys()]);
      // One scan over occupied cells, not a scan of the entire virtual grid.
      const canvas=document.createElement('canvas').getContext('2d');
      for(const k of occupied){
        const [r,c]=k.split(',').map(Number),i=row?r:c;
        if(!inAxis(r,c))continue;
        const st=getCell(owner,r,c)?.s,px=Math.max(8,Math.min(96,(st?.size??11)*4/3));
        if(canvas)canvas.font=(st?.i?'italic ':'')+(st?.b?'bold ':'')+Math.round(px)+'px '+(st?.font??'Calibri')+', Arial, sans-serif';
        const text=formatValue(ev.value(si,r,c),st?.fmt);
        const measure=(line:string)=>canvas?.measureText(line).width??Array.from(line).length*px*0.55;
        const lines=text.split(/\r?\n/);
        let n:number;
        if(row){
          const width=Math.max(1,(owner.colW[c]??DEF_COL_W)-14);
          const lineCount=lines.reduce((sum,line)=>sum+(st?.wrap?Math.max(1,Math.ceil(measure(line)/width)):1),0);
          n=Math.max(ROW_H,Math.ceil(lineCount*px*1.25+6));
        }else n=lines.reduce((best,line)=>Math.max(best,Math.ceil(measure(line)+14)),40);
        if(Number.isFinite(n))sizes.set(i,Math.max(sizes.get(i)??0,Math.min(row?max:600,n)));
      }
      const updates:[number,number][]=[];
      for(let i=first;i<=last;i++){
        const n=sizes.get(i)??defaultSize;
        if((sizeMap()?.[i]??defaultSize)!==n)updates.push([i,n]);
      }
      if(updates.length)change(()=>{
        const map=row?(owner.rowH??={}):owner.colW;for(const [i,n] of updates)map[i]=n;
      });
    };
    const hiddenKey=row?'hidden':'hiddenCols';
    const reveal=()=>{
      const hidden=owner[hiddenKey];if(!hidden)return;
      let a=first,b=last;
      while(a>0&&hidden[a-1])a--;
      while(b<limit-1&&hidden[b+1])b++;
      const keys=Object.keys(hidden).map(Number).filter(n=>n>=a&&n<=b);
      if(keys.length)change(()=>{keys.forEach(n=>delete hidden[n]);if(!Object.keys(hidden).length)delete owner[hiddenKey];});
    };
    const hide=()=>{
      const hidden=(row?rowHiddenMap(owner):owner[hiddenKey])??{};
      const missing=count-Object.keys(hidden).map(Number).filter(n=>n>=first&&n<=last).length;
      if(!missing)return;
      if(Object.keys(hidden).length+missing>=limit){toast(root,'Nie można ukryć całego arkusza.');return;}
      change(()=>{const h=owner[hiddenKey]??={};for(let i=first;i<=last;i++)h[i]=true;});
    };
    const items:([string,()=>unknown]|'-')[]=[
      ['Kopiuj',run(()=>{wrap.focus();document.execCommand('copy');})],
      ...(!owner.protect?[
        ['Wytnij',run(()=>{wrap.focus();document.execCommand('cut');})] as [string,()=>unknown],
        ['Wklej',run(()=>readClip())] as [string,()=>unknown],
        ['Wklej tylko wartości',run(()=>readClip(true))] as [string,()=>unknown],
        '-' as const,
        [row?'Wstaw wiersz powyżej':'Wstaw kolumnę z lewej',run(()=>insertAxis(axis,first,count))] as [string,()=>unknown],
        [row?'Wstaw wiersz poniżej':'Wstaw kolumnę z prawej',run(()=>insertAxis(axis,last+1,count))] as [string,()=>unknown],
        [row?'Usuń wiersz':'Usuń kolumnę',run(()=>change(()=>shiftAxis(axis,first,-count)))] as [string,()=>unknown],
        ['Wyczyść zawartość',run(clearAxis)] as [string,()=>unknown],
        '-' as const,
        [row?'Wysokość wiersza…':'Szerokość kolumny…',run(setSize)] as [string,()=>unknown],
        [row?'Optymalna wysokość wiersza':'Optymalna szerokość kolumny',run(optimalSize)] as [string,()=>unknown],
        [row?'Ukryj wiersze':'Ukryj kolumny',run(hide)] as [string,()=>unknown],
        ...(Object.keys(owner[hiddenKey]??{}).length?[
          [row?'Pokaż wiersze':'Pokaż kolumny',run(reveal)] as [string,()=>unknown],
          [row?'Pokaż wszystkie wiersze':'Pokaż wszystkie kolumny',run(row?clearFilter:showCols)] as [string,()=>unknown],
        ]:[]),
        '-' as const,
        ['Formatuj komórki…',run(formatDialog)] as [string,()=>unknown],
        ['Kreator tabeli…',run(()=>$('tblwiz').click())] as [string,()=>unknown],
      ]:[]),
    ];
    showCtxMenu(x,y,items);
  }
  gridEl.addEventListener('contextmenu', (e) => {
    const target=e.target as HTMLElement;
    const rh=target.closest<HTMLElement>('[data-rh]'),ch=target.closest<HTMLElement>('[data-ch]');
    if(rh||ch){
      e.preventDefault();e.stopPropagation();closeCtx();
      headerMenu(rh?'row':'col',Number(rh?rh.dataset.rh:ch!.dataset.ch),e.clientX,e.clientY);
      return;
    }
    const td = target.closest<HTMLElement>('td.c'); if (!td) return;
    e.preventDefault(); closeCtx();
    const r = +td.dataset.r!, c = +td.dataset.c!;
    const { r1, r2, c1, c2 } = range();
    if (!(r >= r1 && r <= r2 && c >= c1 && c <= c2)) { sel = { ar: r, ac: c, fr: r, fc: c }; render(); }
    const items: ([string, () => void] | '-')[] = [
      ['Wytnij', () => { wrap.focus(); document.execCommand('cut'); }],
      ['Kopiuj', () => { wrap.focus(); document.execCommand('copy'); }],
      ['Wklej', () => void readClip()],
      ['Wklej tylko wartości', () => void readClip(true)],
      '-',
      ['Wstaw wiersz powyżej', () => $('addrow').click()],
      ['Wstaw kolumnę z lewej', () => $('addcol').click()],
      ['Usuń wiersz', () => $('delrow').click()],
      ['Usuń kolumnę', () => $('delcol').click()],
      ['Wyczyść zawartość', clearContents],
      '-',
      [sheet().cells[key(sel.ar, sel.ac)]?.note ? 'Edytuj notatkę…' : 'Dodaj notatkę…', noteDialog],
      ['Formatuj komórki…', formatDialog],
      ['Formatowanie warunkowe…', condDialog], ['Paski danych, ikony, formuły…', () => tools.rulesDialog()], ['Skala kolorów…', scaleDialog],
      ['Tabela Excela…', () => tools.tableDialog()], ['Łącze…', () => tools.linkDialog()],
      ['Tabela przestawna…', pivotDialog],
      ['Poprawność danych…', dvDialog],
      ['Sortuj A → Z', () => sortSel(false)],
      ['Sortuj Z → A', () => sortSel(true)],
      ['Filtruj wg wartości tej komórki', filterByCell],
      ...(sheet().filter||sheet().filterHidden?[['Wyczyść filtr',clearDataFilter] as [string,()=>void]]:[]),
      ['Ukryj kolumny', hideCols],
      ...(Object.keys(sheet().hiddenCols ?? {}).length ? ([['Pokaż wszystkie kolumny', showCols]] as [string, () => void][]) : []),
      ...(Object.keys(rowHiddenMap(sheet()) ?? {}).length ? ([['Pokaż wszystkie wiersze', clearFilter]] as [string, () => void][]) : []),
    ];
    showCtxMenu(e.clientX, e.clientY, items);
  });
  wrap.addEventListener('scroll', closeCtx);

  function shiftAxis(axis: 'row' | 'col', index: number, delta: number) {
    const sh = sheet();
    const axisOf = axis === 'row' ? rowAxis : columnAxis;
    const origin = axis === 'row' ? HEAD_H : ROWHEAD_W;
    const dimension = axis === 'row' ? 'r' : 'c';
    const coord = axis === 'row' ? 'y' : 'x';
    const shifted = (v:number) => v < index ? v : Math.max(index,v+delta);
    const oldAxis = axisOf(sh);
    const anchors = sh.charts?.map(chart => oldAxis.locate(chart[coord]-origin));
    const moved: Record<string, Cell> = {};
    for (const [k, cell] of Object.entries(sh.cells)) {
      let [r, c] = k.split(',').map(Number);
      const v = axis === 'row' ? r : c;
      let nv: number | null = v;
      if (delta > 0) nv = v >= index ? v + delta : v;
      else nv = v < index ? v : v >= index - delta ? v + delta : null;
      if (nv === null) continue;
      if (axis === 'row') r = nv; else c = nv;
      moved[key(r, c)] = cell;
    }
    sh.cells = moved;
    if (axis === 'col') {
      const w: Record<number, number> = {};
      for (const [c, x] of Object.entries(sh.colW)) { const v = Number(c); const nv = delta > 0 ? (v >= index ? v + delta : v) : v < index ? v : v >= index - delta ? v + delta : null; if (nv !== null) w[nv] = x; }
      sh.colW = w;
    }
    if (axis === 'row' && sh.rowH) {
      const w: Record<number, number> = {};
      for (const [r0, x] of Object.entries(sh.rowH)) { const v = Number(r0); const nv = delta > 0 ? (v >= index ? v + delta : v) : v < index ? v : v >= index - delta ? v + delta : null; if (nv !== null) w[nv] = x; }
      sh.rowH = w;
    }
    const visibility = axis === 'row' ? ['hidden','filterHidden'] as const : ['hiddenCols'] as const;
    for(const hiddenKey of visibility){
    const hidden = sh[hiddenKey];
    if (hidden) {
      const updated: Record<number,true> = {};
      for (const k of Object.keys(hidden)) {
        const v=Number(k);
        if (delta < 0 && v >= index && v < index-delta) continue;
        updated[shifted(v)] = true;
      }
      sh[hiddenKey] = updated;
    }}
    if(sh.filter){
      const f=sh.filter,rect=shiftRect({r1:f.r1,r2:f.r2,c1:f.c,c2:f.c},axis,index,delta);
      if(rect&&rect.r2>rect.r1){sh.filter={...f,r1:rect.r1,r2:rect.r2,c:rect.c1};}
      else{delete sh.filter;delete sh.filterHidden;}
    }
    for (const image of sh.images ?? []) image[dimension] = shifted(image[dimension]);
    if (sh.charts && anchors) {
      const newAxis = axisOf(sh);
      sh.charts.forEach((chart,i) => {
        const anchor = anchors[i];
        chart[coord] = origin + newAxis.offset(shifted(anchor.index)) + anchor.delta;
        const source = shiftRect(chart,axis,index,delta);
        if (source && chart.look && axis === 'col') chart.look = Object.fromEntries(Object.entries(chart.look).flatMap(([o, l]) => {
          const v = chart.c1 + Number(o); return delta < 0 && v >= index && v < index - delta ? [] : [[shifted(v) - source.c1, l]];
        }));
        if (source) Object.assign(chart,source);
        else chart.sourceDeleted = true;
      });
    }
    // Only names explicitly bound to this sheet have an unambiguous target.
    for (const name of wb.names ?? []) {
      const bang = name.ref.lastIndexOf('!');
      if (bang < 0) continue;
      const owner = name.ref.slice(0,bang).replace(/^'|'$/g,'').replace(/''/g,"'");
      if (owner.toLowerCase() !== sh.name.toLowerCase()) continue;
      const ref = adjustFormula(name.ref.slice(bang+1),sh.name,sh.name,axis,index,delta);
      name.ref = ref==='#REF!' ? ref : name.ref.slice(0,bang+1) + ref;
    }
    if (sh.printAreas) sh.printAreas = sh.printAreas.flatMap(a => shiftRect(a,axis,index,delta) ?? []);
    if (sh.cf) sh.cf = sh.cf.flatMap((g) => { const n = shiftRect(g, axis, index, delta); return n ? [{ ...g, ...n }] : []; });
    if (sh.scales) sh.scales = sh.scales.flatMap((g) => { const n = shiftRect(g, axis, index, delta); return n ? [{ ...g, ...n }] : []; });
    if (sh.spark) sh.spark = sh.spark.flatMap((g) => { const n = shiftRect(g, axis, index, delta); const sr = shiftRect(g.src, axis, index, delta); return n && sr ? [{ ...g, ...n, src: sr }] : []; });
    if (sh.dv) sh.dv = sh.dv.flatMap((g) => { const n = shiftRect(g, axis, index, delta); return n ? [{ ...g, ...n }] : []; });
    sh.merges = sh.merges.flatMap(m => {
      const next = shiftRect(m,axis,index,delta);
      return next && (next.r1 !== next.r2 || next.c1 !== next.c2) ? [next] : [];
    });
    shiftExtras(wb, sh, axis, index, delta);
    for (const s2 of wb.sheets) for (const cell of Object.values(s2.cells)) {
      if (cell.f !== undefined) cell.f = adjustFormula(cell.f, s2.name, sh.name, axis, index, delta);
    }
  }
  function insertAxis(axis:'row'|'col',index:number,count:number){
    const sh=sheet(),row=axis==='row',limit=row?MAX_ROWS:MAX_COLS;
    // Refuse the entire operation if existing content or metadata would move
    // beyond the editable grid. Do not silently drop imported content.
    const overflow=(v:number)=>v>=index&&v+count>=limit;
    const rectOverflow=(rect:{r2:number;c2:number})=>overflow(row?rect.r2:rect.c2);
    const geometry=row?rowAxis(sh):columnAxis(sh);
    if(sh.protect){toast(root,'Arkusz jest chroniony.');return;}
    if(index<0||count<1||index+count>limit||
      Object.keys(sh.cells).some(k=>overflow(Number(k.split(',')[row?0:1])))||
      Object.keys((row?sh.rowH:sh.colW)??{}).some(k=>overflow(+k))||
      Object.keys((row?rowHiddenMap(sh):sh.hiddenCols)??{}).some(k=>overflow(+k))||
      (sh.filter&&overflow(row?sh.filter.r2:sh.filter.c))||
      [sh.merges,sh.printAreas??[],sh.cf??[],sh.scales??[],sh.dv??[],sh.spark??[],sh.tables??[],sh.links??[],sh.dvx??[],sh.af?[sh.af]:[],(sh.cfx??[]).flatMap(g=>g.rects)].some(list=>list.some(rectOverflow))||
      sh.spark?.some(s=>rectOverflow(s.src))||
      sh.images?.some(im=>overflow(row?im.r:im.c))||
      sh.charts?.some(ch=>(!ch.sourceDeleted&&rectOverflow(ch))||overflow(geometry.locate((row?ch.y:ch.x)-(row?HEAD_H:ROWHEAD_W)).index))){
      toast(root,'Wstawienie przesunęłoby dane lub ustawienia poza granice edytora. Nie zmieniono arkusza.');return;
    }
    change(()=>shiftAxis(axis,index,count));
  }
  click('addrow', () => { const { r1, r2 } = range(); insertAxis('row',r1,r2-r1+1); });
  click('addcol', () => { const { c1, c2 } = range(); insertAxis('col',c1,c2-c1+1); });
  click('delrow', () => { const { r1, r2 } = range(); change(() => shiftAxis('row', r1, -(r2 - r1 + 1))); });
  click('delcol', () => { const { c1, c2 } = range(); change(() => shiftAxis('col', c1, -(c2 - c1 + 1))); });

  // ---------- zakładki arkuszy
  const visibleSheets = () => wb.sheets.filter(s => !s.visibility);
  function visibleIndex(preferred:number):number {
    return nearestVisibleSheetIndex(wb.sheets,preferred);
  }
  function updateActiveTab() {
    $('tabs').querySelectorAll<HTMLButtonElement>('.tab[data-i]').forEach(b=>{
      const active=Number(b.dataset.i)===si;
      b.classList.toggle('on',active); if(active)b.setAttribute('aria-current','true');else b.removeAttribute('aria-current');
      const grouped=active||selectedTabs.has(wb.sheets[Number(b.dataset.i)]);
      b.setAttribute('aria-pressed',String(grouped));
      b.classList.toggle('group-selected',grouped&&!active);
    });
  }
  function activateSheet(owner:Sheet) {
    const next=wb.sheets.indexOf(owner);
    if(next<0||owner.visibility)return;
    selectedTabs.clear();
    if(next===si){updateActiveTab();return;}
    if(editing)commitEdit('none');
    views.set(sheet(),currentView()); si=next; restoreView();
    // Keep the tab DOM alive across the first click of a double click.
    updateActiveTab(); render(); persistSoon();
  }
  function selectTab(owner:Sheet,e:MouseEvent) {
    if(owner.visibility||!wb.sheets.includes(owner))return;
    if(!e.ctrlKey&&!e.metaKey&&!e.shiftKey){activateSheet(owner);return;}
    if(editing)commitEdit('none');
    if(e.shiftKey){
      selectedTabs.clear();
      const a=wb.sheets.indexOf(owner),lo=Math.min(si,a),hi=Math.max(si,a);
      for(let i=lo;i<=hi;i++)if(!wb.sheets[i].visibility&&i!==si)selectedTabs.add(wb.sheets[i]);
    }else if(owner!==sheet()){
      if(selectedTabs.has(owner))selectedTabs.delete(owner);else selectedTabs.add(owner);
    }
    updateActiveTab();
  }
  function selectedGroup(owner:Sheet):Sheet[] {
    const group=visibleSheets().filter(s=>s===sheet()||selectedTabs.has(s));
    return group.includes(owner)?group:[owner];
  }
  const sheetAlive=(owner:Sheet,book:Workbook)=>!leftWorkbook&&root.isConnected&&wb===book&&wb.sheets.includes(owner);
  function uniqueSheetName(base:string) {
    let n=1,name=base;
    while(wb.sheets.some(s=>s.name.toLowerCase()===name.toLowerCase())){
      const suffix=' ('+(++n)+')';
      name=base.slice(0,31-suffix.length).replace(/[\uD800-\uDBFF]$/,'')+suffix;
    }
    return name;
  }
  async function renameTab(owner:Sheet) {
    const book=wb;
    if(!sheetAlive(owner,book)||owner.protect)return;
    if(editing)commitEdit('none');
    const old=owner.name;
    const r=await dialog(root,'Nazwa arkusza',[{label:'Nazwa',value:old}]);
    if(!r||!sheetAlive(owner,book)||owner.name!==old||owner.protect)return;
    const raw=r[0].trim(),name=raw.slice(0,31).replace(/[\uD800-\uDBFF]$/,'');
    if(name===old)return;
    if(!name||/[\\/?*[\]:\u0000-\u001f]/.test(raw)||/^'|'$/.test(raw)||/^'|'$/.test(name)||/^history$/i.test(name)
      ||wb.sheets.some(s=>s!==owner&&s.name.toLowerCase()===name.toLowerCase())){
      toast(root,T('Nieprawidłowa lub zajęta nazwa arkusza.'));return;
    }
    if(editing)commitEdit('none');
    change(()=>{
      owner.name=name;
      for(const s2 of wb.sheets)for(const cell of Object.values(s2.cells))if(cell.f)cell.f=renameReferences(cell.f,old,name);
      renameSheetExtras(wb,old,name);
      for(const d of wb.names??[])d.ref=renameReferences(d.ref,old,name);
      for(const d of wb.chartNames??[])d.ref=renameReferences(d.ref,old,name);
    },true);
    renderTabs();
    if(raw!==name)toast(root,'Nazwę skrócono do 31 znaków bez dzielenia znaku Unicode.');
  }
  async function colorTab(owner:Sheet) {
    const book=wb;
    if(!sheetAlive(owner,book)||owner.protect)return;
    if(editing)commitEdit('none');
    const old=owner.tabColor;
    const r=await dialog(root,'Kolor zakładki…',[{label:'Kolor (#RRGGBB)',type:'color',value:validTabColor(old)?old:'#287C65'}]);
    if(!r||!sheetAlive(owner,book)||owner.protect||owner.tabColor!==old)return;
    const color=r[0].trim();
    if(!validTabColor(color)){toast(root,'Nieprawidłowy kolor zakładki.');return;}
    if(color.toUpperCase()===old?.toUpperCase())return;
    if(editing)commitEdit('none');
    change(()=>{owner.tabColor=color.toUpperCase();},true);renderTabs();
  }
  function clearTabColor(owner:Sheet) {
    if(!sheetAlive(owner,wb)||owner.protect||!owner.tabColor)return;
    if(editing)commitEdit('none');
    change(()=>{delete owner.tabColor;},true);renderTabs();
  }
  function insertTab(after?:Sheet) {
    if(after&&!wb.sheets.includes(after))return;
    if(editing)commitEdit('none');
    let n=wb.sheets.length+1;
    while(wb.sheets.some(s=>s.name.toLowerCase()===('Arkusz'+n).toLowerCase()))n++;
    change(()=>{
      views.set(sheet(),currentView());
      const at=after?wb.sheets.indexOf(after)+1:wb.sheets.length;
      wb.sheets.splice(at,0,newSheet('Arkusz'+n));si=at;restoreView();
    },true);renderTabs();
  }
  function canDeleteTab(owner:Sheet) {
    return wb.sheets.includes(owner)&&!owner.protect&&(owner.visibility?wb.sheets.length>1:visibleSheets().length>1);
  }
  function deleteTab(owner:Sheet) {
    const book=wb;
    if(!canDeleteTab(owner))return;
    if(!confirm(T('Usunąć arkusz „{0}”?',owner.name)))return;
    if(!sheetAlive(owner,book)||!canDeleteTab(owner))return;
    if(editing)commitEdit('none');
    change(()=>{
      const active=sheet(),index=wb.sheets.indexOf(owner);
      views.set(active,currentView());wb.sheets.splice(index,1);
      for(const other of wb.sheets)for(const cell of Object.values(other.cells))if(cell.f)cell.f=invalidateSheet(cell.f,owner.name);
      for(const d of wb.names??[])d.ref=invalidateSheet(d.ref,owner.name);
      for(const d of wb.chartNames??[])d.ref=invalidateSheet(d.ref,owner.name);
      si=active===owner?visibleIndex(Math.max(0,index-1)):wb.sheets.indexOf(active);
      restoreView();
    },true);renderTabs();
  }
  function duplicateTab(owner:Sheet) {
    if(!wb.sheets.includes(owner)||owner.foreign?.length)return;
    if(editing)commitEdit('none');
    const copy:Sheet=JSON.parse(JSON.stringify(owner));
    // origName is provenance for foreign XLSX relationships, not the new tab identity.
    delete copy.origName;
    copy.name=uniqueSheetName(owner.name);
    // Nazwa tabeli musi być jedna w skoroszycie, a pamięć tabeli przestawnej należy do oryginału.
    for(const [k,cell] of Object.entries(copy.cells))if(cell.f?.includes('[')){const [r,c]=k.split(',').map(Number);cell.f=resolveStruct(cell.f,wb,wb.sheets.indexOf(owner),r,c,undefined,true);}
    delete copy.tables;delete copy.pivots;delete copy.slicers;delete copy.tabId;for(const ch of copy.charts??[]){delete ch.src;delete ch.srcKey;}
    change(()=>{
      views.set(sheet(),currentView());
      const at=wb.sheets.indexOf(owner)+1;wb.sheets.splice(at,0,copy);si=at;restoreView();
    },true);renderTabs();
  }
  function moveTab(owner:Sheet,delta:number) {
    const visible=visibleSheets(),from=visible.indexOf(owner),other=visible[from+delta];
    if(from<0||!other)return;
    if(editing)commitEdit('none');
    change(()=>{
      const active=sheet(),a=wb.sheets.indexOf(owner),b=wb.sheets.indexOf(other);
      wb.sheets.splice(a,1);wb.sheets.splice(b,0,owner);
      si=wb.sheets.indexOf(active);
    },true);renderTabs();
  }
  function hideTab(owner:Sheet) {
    if(!wb.sheets.includes(owner)||owner.visibility||visibleSheets().length<2)return;
    if(editing)commitEdit('none');
    change(()=>{
      const active=sheet(); views.set(active,currentView());owner.visibility='hidden';
      if(active===owner){si=visibleIndex(si);restoreView();}
    },true);renderTabs();
  }
  async function revealTab() {
    const book=wb,hidden=wb.sheets.filter(s=>s.visibility==='hidden');
    if(!hidden.length)return;
    if(editing)commitEdit('none');
    const options=hidden.map(s=>s.name);
    const r=await dialog(root,'Pokaż arkusz',[{label:'Nazwa',value:options[0],options}]);
    const owner=hidden.find(s=>s.name===r?.[0]);
    if(!owner||!sheetAlive(owner,book)||owner.visibility!=='hidden')return;
    if(editing)commitEdit('none');
    change(()=>{
      views.set(sheet(),currentView());delete owner.visibility;
      si=wb.sheets.indexOf(owner);restoreView();
    },true);renderTabs();
  }
  function protectTab(owner:Sheet) {
    if(!wb.sheets.includes(owner))return;
    if(editing)commitEdit('none');
    change(()=>{owner.protect=!owner.protect;},true);
    toast(root,owner.protect?'Arkusz chroniony przed edycją.':'Ochrona zdjęta.');
    renderTabs();
  }
  function toggleGridLines(owner:Sheet) {
    if(!sheetAlive(owner,wb))return;
    if(editing)commitEdit('none');
    // View-only setting; protected cell content is never modified.
    change(()=>{if(owner.showGridLines===false)delete owner.showGridLines;else owner.showGridLines=false;},true);
  }
  function tabMenu(owner:Sheet,x:number,y:number) {
    const book=wb,run=(fn:()=>unknown)=>()=>{if(sheetAlive(owner,book))return fn();};
    const visible=visibleSheets(),i=visible.indexOf(owner);
    const group=selectedGroup(owner);
    // Guard delayed commands against a changed workbook or selection.
    const groupRun=(fn:()=>void)=>run(()=>{
      const now=selectedGroup(owner);
      if(now.length!==group.length||now.some((s,j)=>s!==group[j]))return;
      if(editing)commitEdit('none');
      fn();
    });
    const sameGroup=()=>sheetAlive(owner,book)&&selectedGroup(owner).length===group.length&&selectedGroup(owner).every((s,j)=>s===group[j]);
    const suffix=' ('+group.length+')';
    const items:([string,()=>unknown]|'-')[]=[
      ...(group.length>1?[
        ...(group.length<visible.length&&!group.some(s=>s.protect)? [[T('Ukryj arkusz')+suffix,groupRun(()=>{
          if(group.some(s=>s.protect||s.visibility)||group.length>=visibleSheets().length)return;
          change(()=>{
            const active=sheet();views.set(active,currentView());
            group.forEach(s=>s.visibility='hidden');
            if(group.includes(active)){si=visibleIndex(si);restoreView();}
          },true);renderTabs();
        })] as [string,()=>unknown]]:[]),
        [T(owner.showGridLines===false?'Pokaż linie siatki':'Ukryj linie siatki')+suffix,groupRun(()=>{
          const show=owner.showGridLines===false;
          if(group.every(s=>show?s.showGridLines!==false:s.showGridLines===false))return;
          change(()=>group.forEach(s=>{if(show)delete s.showGridLines;else s.showGridLines=false;}),true);
        })] as [string,()=>unknown],
        ...(!group.some(s=>s.protect)? [[T('Kolor zakładki…')+suffix,groupRun(()=>{void (async()=>{
          if(group.some(s=>s.protect))return;
          const previous=group.map(s=>s.tabColor);
          const r=await dialog(root,'Kolor zakładki…',[{label:'Kolor (#RRGGBB)',type:'color',value:validTabColor(owner.tabColor)?owner.tabColor:'#287C65'}]);
          if(!r||!sameGroup()||group.some((s,j)=>s.protect||s.tabColor!==previous[j]))return;
          const color=r[0].trim();
          if(!validTabColor(color)){toast(root,'Nieprawidłowy kolor zakładki.');return;}
          if(group.every(s=>s.tabColor?.toUpperCase()===color.toUpperCase()))return;
          if(editing)commitEdit('none');
          change(()=>group.forEach(s=>s.tabColor=color.toUpperCase()),true);renderTabs();
        })();})] as [string,()=>unknown]]:[]),
        ...(!group.some(s=>s.protect)&&group.some(s=>s.tabColor)? [[T('Usuń kolor zakładki')+suffix,groupRun(()=>{
          if(group.some(s=>s.protect)||!group.some(s=>s.tabColor))return;
          change(()=>group.forEach(s=>{delete s.tabColor;}),true);renderTabs();
        })] as [string,()=>unknown]]:[]),
        [T(group.every(s=>s.protect)?'Odblokuj arkusz':'Chroń arkusz')+suffix,groupRun(()=>{
          const protect=!group.every(s=>s.protect);
          change(()=>group.forEach(s=>{if(protect)s.protect=true;else delete s.protect;}),true);renderTabs();
        })] as [string,()=>unknown],
        '-' as const
      ]:[]),
      ['Nowy arkusz',run(()=>insertTab(owner))],
      ['Kopiuj arkusze z pliku…',run(()=>$<HTMLInputElement>('copybookinput').click())],
      ['Kopiuj wybrane arkusze z pliku…',run(()=>$<HTMLInputElement>('copyselectedbookinput').click())],
      ...(!owner.protect? [['Zmień nazwę',run(()=>renameTab(owner))] as [string,()=>unknown]]:[]),
      ...(!owner.protect? [['Kolor zakładki…',run(()=>colorTab(owner))] as [string,()=>unknown]]:[]),
      ...(!owner.protect&&owner.tabColor? [['Usuń kolor zakładki',run(()=>clearTabColor(owner))] as [string,()=>unknown]]:[]),
      ...(canDeleteTab(owner)? [['Usuń arkusz',run(()=>deleteTab(owner))] as [string,()=>unknown]]:[]),
      ...(!owner.foreign?.length? [['Powiel arkusz',run(()=>duplicateTab(owner))] as [string,()=>unknown]]:[]),
      '-',
      ...(i>0? [['Przenieś w lewo',run(()=>moveTab(owner,-1))] as [string,()=>unknown]]:[]),
      ...(i>=0&&i<visible.length-1? [['Przenieś w prawo',run(()=>moveTab(owner,1))] as [string,()=>unknown]]:[]),
      [owner.showGridLines===false?'Pokaż linie siatki':'Ukryj linie siatki',run(()=>toggleGridLines(owner))],
      ...(visible.length>1? [['Ukryj arkusz',run(()=>hideTab(owner))] as [string,()=>unknown]]:[]),
      ...(wb.sheets.some(s=>s.visibility==='hidden')? [['Pokaż arkusz…',run(revealTab)] as [string,()=>unknown]]:[]),
      [owner.protect?'Odblokuj arkusz':'Chroń arkusz',run(()=>protectTab(owner))],
    ];
    showCtxMenu(x,y,items);
  }
  function renderTabs() {
    const t=$('tabs');
    // Structural updates or workbook replacement invalidate the transient group.
    selectedTabs.clear();
    // Keep at least one usable tab for malformed all-hidden imports, without changing file metadata.
    const visible=visibleSheets();
    t.innerHTML=wb.sheets.map((s,i)=>s.visibility&&visible.length?'':'<button '+(i===si?'aria-current="true" ':'')+'aria-pressed="'+(i===si)+'" aria-haspopup="menu" class="tab'+(i===si?' on':'')+'" data-i="'+i+'"'+(validTabColor(s.tabColor)?' style="box-shadow:inset 0 -3px 0 '+s.tabColor+'"':'')+' title="Dwukrotne kliknięcie: zmień nazwę">'+esc(s.name)+'</button>').join('')+
      '<button class="tab add" id="addsheet" title="Nowy arkusz">＋</button>'+
      (visible.length>1?'<button class="tab add" id="delsheet" title="Usuń bieżący arkusz">🗑</button>':'')+
      '<button class="tab add" id="sheetmenu" aria-haspopup="menu" title="Opcje arkusza" aria-label="Opcje arkusza">⋯</button>';
    t.querySelectorAll<HTMLButtonElement>('.tab[data-i]').forEach(b=>{
      const owner=wb.sheets[Number(b.dataset.i)];
      b.addEventListener('click',e=>selectTab(owner,e));
      b.addEventListener('dblclick',e=>{if(!e.ctrlKey&&!e.metaKey&&!e.shiftKey)void renameTab(owner);});
      b.addEventListener('contextmenu',e=>{e.preventDefault();e.stopPropagation();b.focus();tabMenu(owner,e.clientX,e.clientY);});
      b.addEventListener('keydown',e=>{
        if(e.key==='ContextMenu'||(e.key==='F10'&&e.shiftKey)){
          e.preventDefault();e.stopPropagation();const r=b.getBoundingClientRect();tabMenu(owner,r.left,r.bottom);
        }
      });
    });
    root.querySelector('#addsheet')?.addEventListener('click',()=>insertTab());
    root.querySelector('#delsheet')?.addEventListener('click',()=>deleteTab(sheet()));
    root.querySelector('#sheetmenu')?.addEventListener('click',e=>{
      const r=(e.currentTarget as HTMLElement).getBoundingClientRect();tabMenu(sheet(),r.left,r.top);
    });
  }

  // ---------- pliki
  const baseName = () => (title.value.trim() || 'Skoroszyt').replace(/[\\/:*?"<>|]+/g, '_');
  const importState = () => state() + JSON.stringify(editing && [editing.r, editing.c, editor.value]);
  const fileOpens = fileImportGate(importState, () => !leftWorkbook && root.isConnected, () => toast(root, 'Przerwano otwieranie: skoroszyt został zmieniony. Spróbuj ponownie.'));
  window.addEventListener('paker:leave', fileOpens.close, {once:true});
  async function openFile(file: File) {
    commitEdit();
    if (baseline && (dirty || state() !== baseline) && !confirm('Otworzyć inny plik i porzucić niezapisane zmiany?')) return;
    const current = fileOpens.begin();
    const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
    try {
      const dec = (ext === 'xlsx' || ext === 'xlsm' || ext === 'xltx' || ext === 'xltm' || ext === 'ods') ? await readMaybeEncrypted(root, file, current) : null;
      if (!current() || ((ext === 'xlsx' || ext === 'xlsm' || ext === 'xltx' || ext === 'xltm' || ext === 'ods') && !dec)) return;
      let imported: Workbook, format: Fmt;
      if (ext === 'xlsx' || ext === 'xlsm' || ext === 'xltx' || ext === 'xltm') { const { importXlsx } = await import('./xlsx'); imported = await importXlsx(dec!); format = 'xlsx'; }
      else if (ext === 'ods') { const { importOds } = await import('./ods'); imported = await importOds(dec!); format = 'ods'; }
      else if (ext === 'csv' || ext === 'tsv' || ext === 'txt') { const { importCsv } = await import('./csv'); imported = { sheets: [importCsv(await file.text(), file.name.replace(/\.[^.]+$/, '').slice(0, 31), ext === 'tsv')] }; format = ext === 'tsv' ? 'tsv' : 'csv'; }
      else { toast(root, `Nieobsługiwany format: .${ext}`); return; }
      if (!current()) return;
      if (ext === 'xlsm' || ext === 'xltx' || ext === 'xltm') toast(root, ext === 'xlsm' || ext === 'xltm' ? 'Plik z makrami: makra są pomijane, a zapis będzie zwykłym XLSX.' : 'Szablon otwarty jako skoroszyt.');
      wb = imported; lastFmt = format;
      title.value = file.name.replace(/\.[^.]+$/, '');
      si = visibleIndex(0); sel = { ar: 0, ac: 0, fr: 0, fc: 0 }; undoStack = []; redoStack = []; ev = new Evaluator(wb); settle(wb, ev); saves.reset(); dirty = false; baseline = state();
      drafts.cancel();
      wrap.scrollTop = 0; renderTabs(); render();
      void addRecent(file, 'tabele');
      toast(root, wb.lost?.length ? `Otwarto: ${file.name}. Uwaga: zapis nie zachowa: ${wb.lost.join(', ')}. Zapisz pod nową nazwą.` : `Otwarto: ${file.name}`);
    } catch (e) { if (current()) toast(root, `Nie udało się otworzyć pliku: ${(e as Error).message}`); }
  }
  async function copyBook(file:File,advanced=false) {
    if(editing)commitEdit('none');
    const current=fileOpens.begin();
    const ext=file.name.split('.').pop()?.toLowerCase();
    if(ext!=='xlsx'&&ext!=='ods'){toast(root,'Nieobsługiwany format.');return;}
    try{
      const data=await readMaybeEncrypted(root,file,current);
      if(!data||!current())return;
      const source=ext==='xlsx'?await (await import('./xlsx')).importXlsx(data):await (await import('./ods')).importOds(data);
      if(!current())return;
      const book=wb, owner=sheet();
      let selected:number[]|undefined, afterActive=false;
      if(advanced){
        if(!source.sheets.length||source.sheets.length>500){toast(root,T('Wybór arkuszy obsługuje od 1 do 500 zakładek.'));return;}
        const yes=T('Kopiuj'),no=T('Pomiń'),end=T('Na końcu'),after=T('Za bieżącym arkuszem');
        const result=await dialog(root,T('Kopiuj wybrane arkusze'),[
          ...source.sheets.map((s,i)=>({label:(i+1)+'. '+s.name+(s.visibility?' ('+T('ukryty')+')':''),value:yes,options:[yes,no]})),
          {label:T('Miejsce wstawienia'),value:end,options:[end,after]},
        ]);
        if(!result||!current()||wb!==book||!book.sheets.includes(owner))return;
        selected=source.sheets.map((_,i)=>i).filter(i=>result[i]===yes);
        if(!selected.length){toast(root,T('Wybierz co najmniej jeden arkusz.'));return;}
        afterActive=result[source.sheets.length]===after;
      }
      const copies=copyWorkbookSheets(source,wb,selected);
      if(!current()||wb!==book||!book.sheets.includes(owner))return;
      change(()=>{
        const active=sheet();
        views.set(active,currentView());
        const start=afterActive?wb.sheets.indexOf(owner)+1:wb.sheets.length;
        wb.sheets.splice(start,0,...copies);
        const firstVisible=copies.findIndex(s=>!s.visibility);
        si=firstVisible>=0?start+firstVisible:wb.sheets.indexOf(active);
        restoreView();
      },true);renderTabs();
    }catch(e){if(current())toast(root,T((e as Error).message));}
  }
  async function mergeFiles(files: File[]) {
    commitEdit();
    const current = fileOpens.begin();
    try {
      const { mergeSheets } = await import('./merge');
      const parts = [];
      for (const f of files) {
        if (!current()) return;
        const ext = f.name.split('.').pop()?.toLowerCase() ?? '';
        const base = f.name.replace(/\.[^.]+$/, '');
        if (ext === 'csv' || ext === 'tsv' || ext === 'txt') { const { importCsv } = await import('./csv'); parts.push({ name: base, sheet: importCsv(await f.text(), base.slice(0, 31), ext === 'tsv') }); }
        else if (ext === 'xlsx' || ext === 'xlsm') { const { importXlsx } = await import('./xlsx'); parts.push({ name: base, sheet: (await importXlsx(await f.arrayBuffer())).sheets[0] }); }
        else if (ext === 'ods') { const { importOds } = await import('./ods'); parts.push({ name: base, sheet: (await importOds(await f.arrayBuffer())).sheets[0] }); }
      }
      if (!current()) return;
      if (parts.length < 2) { toast(root, 'Wybierz co najmniej dwa pliki (CSV, XLSX lub ODS).'); return; }
      const merged = mergeSheets(parts, 'Scalone');
      let nm = 'Scalone', k = 2; while (wb.sheets.some((s) => s.name === nm)) nm = `Scalone ${k++}`;
      merged.name = nm;
      change(() => { wb.sheets.push(merged); si = wb.sheets.length - 1; sel = { ar: 0, ac: 0, fr: 0, fc: 0 }; });
      renderTabs();
      toast(root, `Scalono ${parts.length} plików w nowym arkuszu „${nm}”. Pierwsza kolumna wskazuje plik źródłowy.`);
    } catch (e) { if (current()) toast(root, `Nie udało się scalić: ${(e as Error).message}`); }
  }
  function sheetsJob(): PrintJob {
    const parts = wb.sheets.map((sh, i) => {
      if (sh.visibility || sh.printAreas?.length === 0) return '';
      let h = printTable(sh, (r,c) => ev.value(i,r,c), ev.spillOf(i), { deco: decorator(sh, ev, i, wb.accents), page: sheet().page });
      for (const ch of sh.charts ?? []) {
        if (sh.printAreas) {
          const {r,c} = pxToCell(sh,ch.x,ch.y);
          if (!sh.printAreas.some(a => r>=a.r1 && r<=a.r2 && c>=a.c1 && c<=a.c2)) continue;
        }
        const d = readChartData((r, c) => ev.value(i, r, c), ch);
        h += `<div style="margin-top:10pt;break-inside:avoid">${chartSvg(ch, d, 520, 320)}</div>`;
      }
      return h;
    }).filter(Boolean);
    return { name: baseName(), ...pagePrint(sheet()), html: parts.map(part => '<section class="print-sheet">' + part + '</section>').join('') };
  }
  async function save(fmt: Fmt, deliver = download, reuse = false) {
    commitEdit();
    if (fmt === 'pdf') { try { await printJob(sheetsJob()); } catch (e) { toast(root, `Nie udało się drukować: ${(e as Error).message}`); } return; }
    const capturing = deliver !== download;
    if (!capturing) deliver = saves.writer(reuse);
    const savingState = state();
    const name = baseName(), index = si;
    try {
      const snapshot: Workbook = JSON.parse(savingState).wb;
      if (fmt === 'xlsx') { const { exportXlsx } = await import('./xlsx'); if (!(await deliver(`${name}.xlsx`, (await exportXlsx(snapshot)) as BlobPart, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'))) return; }
      else if (fmt === 'ods') { for (const [i, s] of snapshot.sheets.entries()) for (const [k, cell] of Object.entries(s.cells)) if (cell.f?.includes('[')) { const [r, c] = k.split(',').map(Number); cell.f = resolveStruct(cell.f, snapshot, i, r, c, undefined, true); } const { exportOds } = await import('./ods'); if (!(await deliver(`${name}.ods`, (await exportOds(snapshot)) as BlobPart, 'application/vnd.oasis.opendocument.spreadsheet'))) return; }
      else {
        const { exportCsv } = await import('./csv');
        const tsv = fmt === 'tsv';
        if (!(await deliver(`${name}.${tsv ? 'tsv' : 'csv'}`, exportCsv(snapshot, index, tsv ? '\t' : ';'), tsv ? 'text/tab-separated-values;charset=utf-8' : 'text/csv;charset=utf-8'))) return;
      }
      if (fmt !== 'xlsx' && snapshot.sheets.some((s) => s.foreign?.length)) toast(root, 'Uwaga: nieobsługiwane wykresy i kształty zapisują się tylko w XLSX.');
      if (fmt === 'ods' && snapshot.sheets.some((s) => s.tables?.length || s.cfx?.length || s.af)) toast(root, 'ODS zachowa dane, łącza i układ strony, ale nie tabele Excela, filtry w nagłówku i paski danych. Do tego wybierz XLSX.');
      if (capturing) return;
      if (state() !== savingState) return;
      // Delimited formats cannot store all workbook data. Keep the full
      // editable workbook in the draft and retain the unsaved-changes guard.
      lastFmt = fmt;
      if (fmt !== 'csv' && fmt !== 'tsv') { dirty = false; baseline = state(); }
      drafts.schedule(); drafts.flush();
      $('saved').textContent = `Zapisano ${new Date().toLocaleTimeString('pl-PL', { hour: '2-digit', minute: '2-digit' })}`;
      return true;
    } catch (e) { if (capturing) throw e; toast(root, `Błąd zapisu: ${(e as Error).message}`); }
  }
  // ---------- narzędzia na komputerze: filtr, tabele, łącza, układ strony, powiększenie
  const tools = sheetTools({
    root, wrap, wb: () => wb, si: () => si, sheet, ev: () => ev, range, active: () => ({ r: sel.ar, c: sel.ac }), change, modal,
    alive: () => !leftWorkbook && root.isConnected,
    go: (i, r, c) => { if (i !== si) { views.set(sheet(), currentView()); si = i; restoreView(); renderTabs(); } sel = { ar: r, ac: c, fr: r, fc: c }; render(); scrollTo(r, c); render(); },
  });
  tools.setSort((g, c, desc) => sortSel(desc, g, c)); tools.setNormalize(normalizeFormula);
  click('afilter', () => tools.toggleFilter()); click('xtable', () => tools.tableDialog());
  $<HTMLSelectElement>('cfont').addEventListener('change', (e) => { const f = (e.target as HTMLSelectElement).value; setStyle((s) => { if (f === 'Calibri') delete s.font; else s.font = f; }); wrap.focus(); });
  $<HTMLSelectElement>('csize').addEventListener('change', (e) => { const n = Number((e.target as HTMLSelectElement).value); setStyle((s) => { if (n === 11) delete s.size; else s.size = n; }); wrap.focus(); });
  function setStyle(fn: (s: Style) => void) {
    if (!selectionFits()) return;
    change(() => forEachSel((r, c) => { const cell = getCell(sheet(), r, c) ?? {}, s: Style = { ...cell.s }; fn(s); setCell(sheet(), r, c, { ...cell, s: Object.keys(s).length ? s : undefined }); }));
  }
  const zoomEl = $<HTMLInputElement>('zoom');
  zoomEl.addEventListener('input', () => { const z = Number(zoomEl.value) / 100; $('zoomv').textContent = zoomEl.value + '%'; wrap.style.zoom = z === 1 ? '' : String(z); tools.closePop(); render(); });
  const zoomBy = (v: number | null) => { zoomEl.value = String(v === null ? 100 : Number(zoomEl.value) + v); zoomEl.dispatchEvent(new Event('input')); };
  wrap.addEventListener('wheel', (e) => { if (!e.ctrlKey) return; e.preventDefault(); zoomBy(e.deltaY < 0 ? 10 : -10); }, { passive: false });
  wrap.addEventListener('keydown', (e) => {
    if (editing || e.altKey || !(e.ctrlKey || e.metaKey)) return;
    const k = e.key.toLowerCase();
    if (e.shiftKey && k === 'l') tools.toggleFilter(); else if (!e.shiftKey && k === 't') tools.tableDialog(); else if (!e.shiftKey && k === 'k') tools.linkDialog(); else return;
    e.preventDefault(); e.stopPropagation();
  });
    // ---------- pasek menu
  const press = (id: string) => () => root.querySelector<HTMLElement>('#' + id)?.click();
  const chartType = (v: string) => () => { const s = $<HTMLSelectElement>('mkchart'); s.value = v; s.dispatchEvent(new Event('change')); };

  mountMenuBar(root.querySelector('.toolbar')!, [
    ['Plik', [
      item('Nowy', press('new')), item('Otwórz…', press('open'), 'Ctrl+O'), item('Scal pliki…', press('mergefiles')), '-',
      item('Zapisz', () => void save(lastFmt, download, true), 'Ctrl+S'), item('Zapisz jako Excel (.xlsx)', () => void save('xlsx')), item('Zapisz jako OpenDocument (.ods)', () => void save('ods')), item('Zapisz arkusz jako CSV', () => void save('csv')), item('Zapisz arkusz jako TSV', () => void save('tsv')), '-',
      item('Układ strony…', () => tools.pageDialog()), item('Drukuj…', () => void save('pdf'), 'Ctrl+P'), item('Udostępnij…', press('share')),
    ]],
    ['Edycja', [
      item('Cofnij', press('undo'), 'Ctrl+Z'), item('Ponów', press('redo'), 'Ctrl+Y'), '-',
      item('Wytnij', () => { wrap.focus(); document.execCommand('cut'); }, 'Ctrl+X'), item('Kopiuj', () => { wrap.focus(); document.execCommand('copy'); }, 'Ctrl+C'), item('Wklej', () => void readClip(), 'Ctrl+V'),
      item('Wyczyść zawartość', () => clearContents(), 'Del'), '-',
      item('Znajdź i zamień…', press('find'), 'Ctrl+H'),
    ]],
    ['Widok', [
      allToolsItem(root),
      item('Linie siatki',()=>toggleGridLines(sheet()),'',{checked:()=>sheet().showGridLines!==false}),
      item('Zamroź / odmroź okienka', press('freeze')), item('Ukryj zaznaczone kolumny', () => hideCols()), item('Ukryj zaznaczone wiersze', () => hideRows()), item('Pokaż wszystkie kolumny', () => showCols()), item('Pokaż wszystkie wiersze', () => clearFilter()), '-',
      item('Powiększ', () => zoomBy(10)), item('Pomniejsz', () => zoomBy(-10)), item('Rozmiar 100%', () => zoomBy(null)), '-',
      item('Pełny ekran', () => { void (document.fullscreenElement ? document.exitFullscreen() : document.documentElement.requestFullscreen()); }, 'F11'),
    ]],
    ['Wstaw', [
      item('Wiersz powyżej', press('addrow')), item('Kolumna z lewej', press('addcol')), item('Nowy arkusz', press('addsheet')), item('Kreator tabeli…', () => openTableWizard(root, buildFromSpec)), '-',
      item('Wykres kolumnowy', chartType('column')), item('Wykres liniowy', chartType('line')), item('Wykres kołowy', chartType('pie')), item('Wykres słupkowy (poziomy)', chartType('bar')), item('Wykres warstwowy', chartType('area')), item('Wykres punktowy (XY)', chartType('scatter')), item('Wykres złożony (kolumny i linia)', chartType('combo')), '-',
      item('Obraz…', () => insertImage()), item('Tabela przestawna…', () => pivotDialog()), item('Tabela Excela…', () => tools.tableDialog(), 'Ctrl+T'), item('Łącze…', () => tools.linkDialog(), 'Ctrl+K'), item('Notatka…', () => noteDialog()), item('Autosuma', press('sum')),
    ]],
    ['Format', [
      item('Komórki…', () => formatDialog()), '-', item('Pogrubienie', press('bold'), 'Ctrl+B'), item('Pochylenie', press('italic'), 'Ctrl+I'), item('Podkreślenie', press('underline'), 'Ctrl+U'), '-',
      item('Wyrównaj do lewej', press('al-left')), item('Wyśrodkuj', press('al-center')), item('Wyrównaj do prawej', press('al-right')), item('Scal / rozdziel komórki', press('merge')), '-',
      item('Formatowanie warunkowe…', () => condDialog()), item('Paski danych, ikony, formuły…', () => tools.rulesDialog()), item('Skala kolorów…', () => void scaleDialog()), item('Minigrafy…', () => void sparkDialog()),
    ]],
    ['Arkusz', [
      item('Usuń wiersz', press('delrow')), item('Usuń kolumnę', press('delcol')), item('Opcje arkusza', press('sheetmenu')), item('Usuń arkusz', press('delsheet'), '', { disabled: () => !canDeleteTab(sheet()) }),
    ]],
    ['Dane', [
      item('Sortuj A → Z', press('sortasc')), item('Sortuj Z → A', press('sortdesc')), item('Filtr w nagłówku', () => tools.toggleFilter(), 'Ctrl+Shift+L', { checked: () => !!sheet().af || !!sheet().filter }), item('Filtruj wg wartości komórki', () => filterByCell()), item('Wyczyść filtr',clearDataFilter), item('Poprawność danych…', () => dvDialog()), item('Chroń / odblokuj arkusz', () => { change(() => { sheet().protect = !sheet().protect; }, true); toast(root, sheet().protect ? 'Arkusz chroniony przed edycją.' : 'Ochrona zdjęta.'); }), item('Nazwane zakresy…', () => void namesDialog()), item('Szukaj wyniku…', () => tools.seekDialog()), '-', item('Usuń duplikaty (zaznaczenie)', removeDuplicates), item('Podświetl powtórzenia', highlightDuplicates), item('Oczyść tekst…', () => void cleanText()), item('Tabela ze zdjęcia (AI)…', photoToSheet),
    ]],
    ['Pomoc', [
      item('Asystent AI…', press('ai')),
      item('Skróty klawiszowe', () => sheetBox(root, 'Skróty klawiszowe', shortcutsTable([['Ctrl+S', 'Zapisz'], ['Ctrl+O', 'Otwórz'], ['F2 / Enter', 'Edytuj komórkę'], ['Ctrl+C / X / V', 'Kopiuj, wytnij, wklej'], ['Ctrl+Z / Y', 'Cofnij, ponów'], ['Del', 'Wyczyść zawartość']]))),
      item('Sprawdź nową wersję', openSite),
    ]],
  ]);

  compactToolbar(root, ['undo', 'redo', 'cfont', 'csize', 'numfmt', 'bold', 'italic', 'underline', 'color', 'fill', 'al-left', 'al-center', 'al-right', 'merge', 'sum', 'mkchart', 'afilter', 'xtable', 'painter', 'voice', 'tblwiz'], ['find', 'new', 'open', 'mergefiles']);

  const mergeInput = $<HTMLInputElement>('mergeinput');
  $('mergefiles').addEventListener('click', () => mergeInput.click());
  mergeInput.addEventListener('change', () => { const fs = [...(mergeInput.files ?? [])]; mergeInput.value = ''; if (fs.length) void mergeFiles(fs); });
  const copyBookInput=$<HTMLInputElement>('copybookinput');
  copyBookInput.addEventListener('change',()=>{const file=copyBookInput.files?.[0];copyBookInput.value='';if(file)void copyBook(file);});
  const copySelectedBookInput=$<HTMLInputElement>('copyselectedbookinput');
  copySelectedBookInput.addEventListener('change',()=>{const file=copySelectedBookInput.files?.[0];copySelectedBookInput.value='';if(file)void copyBook(file,true);});
  const fileInput = $<HTMLInputElement>('fileinput');
  $('open').addEventListener('click', () => fileInput.click());
  fileInput.addEventListener('change', () => { const f = fileInput.files?.[0]; if (f) void openFile(f); fileInput.value = ''; });
  $('new').addEventListener('click', () => {
    commitEdit('none');
    if ((dirty || state() !== baseline) && !confirm('Są niezapisane zmiany. Utworzyć nowy skoroszyt?')) return;
    fileOpens.invalidate();
    wb = newWorkbook(); si = 0; sel = { ar: 0, ac: 0, fr: 0, fc: 0 }; undoStack = []; redoStack = []; ev = new Evaluator(wb); dirty = false; title.value = T('Skoroszyt bez nazwy');
    saves.reset(); drafts.cancel(); lastFmt = 'xlsx'; baseline = state();
    try { localStorage.removeItem(DRAFT_KEY); } catch { /* */ }
    renderTabs(); render();
  });
  mountShare(root, sheetsJob, (fmt, deliver) => save(fmt as Fmt, deliver));
  const menu = $('savemenu');
  const closeMenu = mountSaveMenu($('save'), menu);
  menu.querySelectorAll<HTMLButtonElement>('button').forEach((b) => b.addEventListener('click', () => { closeMenu(); void save(b.dataset.fmt as Fmt); }));
  root.addEventListener('dragover', (e) => e.preventDefault());
  root.addEventListener('drop', (e) => { const f = (e as DragEvent).dataTransfer?.files?.[0]; if (f) { e.preventDefault(); void openFile(f); } });
  const beforeUnload = (e: BeforeUnloadEvent) => { if (dirty || (editing && editor.value !== editing.orig) || state() !== baseline) e.preventDefault(); };
  window.addEventListener('beforeunload', beforeUnload);
  window.addEventListener('paker:leave', () => { drafts.cancel(); document.removeEventListener('mouseup', stopDrag); window.removeEventListener('beforeunload', beforeUnload); }, { once: true });
  title.addEventListener('input', () => { dirty = true; persistSoon(); });

  let resumeEdit: {r:number; c:number; text:string} | undefined;
  const validCell = (r:number,c:number) => Number.isInteger(r) && r >= 0 && r < MAX_ROWS && Number.isInteger(c) && c >= 0 && c < MAX_COLS;
  // ---------- start
  baseline = state();
  if (initial) await openFile(initial);
  else {
    try {
      const d = JSON.parse(localStorage.getItem(DRAFT_KEY) ?? 'null');
      if (Array.isArray(d?.wb?.sheets) && d.wb.sheets.length && d.wb.sheets.every((s: Sheet) => s?.cells && s.colW && Array.isArray(s.merges))) {
        wb = d.wb;
        draftOwners.add(wb);
        if (Array.isArray(d.views)) wb.sheets.forEach((s,i) => {
          const v = d.views[i];
          if (v?.sel && validCell(v.sel.ar,v.sel.ac) && validCell(v.sel.fr,v.sel.fc) &&
              Number.isFinite(v.left) && v.left >= 0 && Number.isFinite(v.top) && v.top >= 0) views.set(s,v);
        });
        if (typeof d.title === 'string') title.value = d.title;
        lastFmt = ['xlsx','ods','csv','tsv'].includes(d.fmt) ? d.fmt : 'xlsx';
        if (Number.isInteger(d.si) && wb.sheets[d.si]) si = visibleIndex(d.si); else si=visibleIndex(0);
        if (d.sel && validCell(d.sel.ar,d.sel.ac) && validCell(d.sel.fr,d.sel.fc)) sel = d.sel;
        if ((d.si===undefined||si===d.si) && d.pending && validCell(d.pending.r,d.pending.c) && typeof d.pending.text === 'string') resumeEdit = d.pending;
        ev = new Evaluator(wb);
        toast(root, 'Przywrócono ostatnią wersję roboczą');
      }
    } catch { /* */ }
  }
  void parseAddr;
  renderTabs(); render(); wrap.focus();
  if (resumeEdit) {
    select(resumeEdit.r, resumeEdit.c);
    startEdit(resumeEdit.r, resumeEdit.c, resumeEdit.text);
  } else if (views.has(sheet())) {
    restoreView(); render();
  } else if (sel.ar || sel.ac) scrollTo(sel.ar, sel.ac);

  const gridText = (r1: number, r2: number, c1: number, c2: number, max = 400) => {
    const lines: string[] = [];
    for (let r = r1; r <= Math.min(r2, r1 + max - 1); r++) {
      const row: string[] = [];
      for (let c = c1; c <= c2; c++) { const cell = getCell(sheet(), r, c); row.push(cell?.f ? `=${cell.f.replace(/^=/, '')}` : cell?.v === undefined ? '' : String(cell.v)); }
      lines.push(row.join('\t'));
    }
    return `(kolumny od ${colName(c1)}, wiersze od ${r1 + 1}; pierwsza linia to wiersz ${r1 + 1})\n` + lines.join('\n');
  };
  const ai = mountAiPanel(root, {
    app: 'tabele',
    system: 'Jesteś asystentem w arkuszu kalkulacyjnym (jak Excel). Odpowiadaj po polsku, zwięźle. Gdy użytkownik prosi o formułę, podaj ją w osobnej linii zaczynającej się od "=", używając angielskich nazw funkcji i przecinków (np. =SUM(A1:A10), =IF(B2>5,"tak","nie"), =VLOOKUP(...)), z adresami komórek pasującymi do danych; potem krótko wyjaśnij. Gdy prosisz o dane tabelaryczne, zwróć tabelę w Markdownie.',
    placeholder: 'Np. „Napisz formułę sumującą kolumnę B, jeśli A to Ania”',
    context: () => {
      const { r1, r2, c1, c2 } = range();
      const u = usedRange(sheet());
      const one = r1 === r2 && c1 === c2;
      return { selection: one ? '' : gridText(r1, r2, c1, c2), document: gridText(0, Math.max(0, u.rows - 1), 0, Math.max(0, u.cols - 1)) + `\n(aktywna komórka: ${addr(sel.ar, sel.ac)})` };
    },
    quick: [
      { label: 'Napisz formułę', prompt: 'Napisz formułę do aktywnej komórki, która: ' },
      { label: 'Wyjaśnij formuły', prompt: 'Wyjaśnij prosto, co robią formuły w tych danych.' },
      { label: 'Podsumuj dane', prompt: 'Podsumuj te dane: najważniejsze wnioski, wartości skrajne i zauważone problemy.' },
    ],
    actions: [
      { label: 'Wstaw formułę do aktywnej komórki', show: (a) => !!extractFormula(a), run: (a) => { const f=extractFormula(a);if(f)applyCellInput(sel.ar,sel.ac,parseUser(f,getCell(sheet(),sel.ar,sel.ac))); } },
      { label: 'Wstaw tabelę od aktywnej komórki', show: (a) => !!extractTable(a), run: (a) => { const t = extractTable(a); if (t) insertExtractedTable(t,sel.ar,sel.ac); } },
    ],
  });
  root.querySelector('#ai')!.addEventListener('click', () => ai.toggle());

  // ---------- znajdź i zamień (bieżący arkusz)
  let fq = '', fo: FindOpts = { matchCase: false, whole: false }, fhits: [number, number][] = [], fcur = 0;
  const fscan = () => {
    const re = makeRegex(fq, fo); fhits = [];
    if (!re) return;
    const keys = searchCellCoordinates(sheet());
    for (const [r, c] of keys) { re.lastIndex = 0; if (re.test(rawOf(r, c))) fhits.push([r, c]); }
  };
  const fgo = (i: number) => { if (fhits.length) { fcur = i; select(fhits[i][0], fhits[i][1]); } };
  const finfo = () => ({ index: fhits.length ? fcur + 1 : 0, total: fhits.length });
  function canReplace() {
    if (!sheet().protect) return true;
    toast(root, 'Arkusz jest chroniony. Nie zmieniono danych.');
    return false;
  }
  function replacementWrites(hits:[number,number][],re:RegExp,rep:string) {
    let remaining=8000000;
    return hits.flatMap(([r,c])=>{
      const prev=getCell(sheet(),r,c),raw=rawOf(r,c);
      const text=boundedReplace(raw,re,rep,!!fo.regex,remaining);
      remaining-=text.length;
      if(text===raw)return [];
      const next=text&&typeof prev?.v==='string'&&prev.f===undefined?{v:text,s:prev.s}:parseUser(text,prev);
      const cell=prev?.note?{...next,note:prev.note}:next;
      return [{r,c,cell}];
    });
  }
  function applyReplacement(hits:[number,number][],rep:string):number {
    if(!canReplace()||!hits.length)return 0;
    if(hits.length>100000){toast(root,'Zbyt wiele trafień (limit 100 000).');return 0;}
    const writes=replacementWrites(hits,makeRegex(fq,fo)!,rep);
    if(!writes.length)return 0;
    const plan=planSparseWrites(wb,si,writes);
    if(!plan.ok){toast(root,plan.error);return 0;}
    change(()=>plan.writes.forEach(({r,c,cell})=>setCell(sheet(),r,c,cell)));
    return writes.length;
  }
  const find = mountFindBar(root, {
    seed: () => { const t = rawOf(sel.ar, sel.ac); return sel.ar === sel.fr && sel.ac === sel.fc && !t.startsWith('=') ? t : ''; },
    search(q, o) { fq = q; fo = o; fscan(); const i = fhits.findIndex(([r, c]) => r > sel.ar || (r === sel.ar && c >= sel.ac)); fcur = i < 0 ? 0 : i; return fhits.length; },
    step(dir) { if (!fhits.length) return { index: 0, total: 0 }; fgo((fcur + (fq ? dir : 0) + fhits.length) % fhits.length); return finfo(); },
    replaceCurrent(rep) {
      const current = fhits[fcur];
      fscan();
      if (!current || !fhits.length) return finfo();
      const [r,c] = current;
      if (!fhits.some(([row,col]) => row === r && col === c)) {
        fgo(0); return finfo();
      }
      if (!applyReplacement([[r,c]],rep)) return finfo();
      fscan();
      const next = fhits.findIndex(([row,col]) => row > r || (row === r && col > c));
      fgo(next < 0 ? 0 : next);
      return finfo();
    },
    replaceAll(rep) {
      fscan();
      const n=applyReplacement(fhits,rep);
      fscan(); fcur=0; return n;
    },
    clear() { fq = ''; fhits = []; wrap.focus(); },
  });
  root.querySelector('#find')?.addEventListener('click', () => find.open(false));
  const onFindKey = (e: KeyboardEvent) => {
    if (!(e.ctrlKey || e.metaKey) || !root.isConnected || editing) return;
    const k = e.key.toLowerCase();
    if (k === 'f' || k === 'h') { e.preventDefault(); find.open(k === 'h'); }
  };
  window.addEventListener('keydown', onFindKey);

  const mpress = (id: string) => () => $(id).click();
  const chart = (type: string) => () => { const s = $<HTMLSelectElement>('mkchart'); s.value = type; s.dispatchEvent(new Event('change')); };
  mountMobile(root, {
    save: () => void save(lastFmt, download, true),
    bar: [
      { id: 'voice', label: '🎤', title: 'Wpisywanie głosem' },
      { id: 'bold', label: '<b>B</b>', title: 'Pogrubienie' }, { id: 'italic', label: '<i>I</i>', title: 'Pochylenie' },
      { color: 'color', label: 'A', title: 'Kolor tekstu' }, { color: 'fill', label: '🪣', title: 'Wypełnienie' },
      { run: () => { const a = getCell(sheet(), sel.ar, sel.ac)?.s?.align; mpress(a === 'center' ? 'al-right' : a === 'right' ? 'al-left' : 'al-center')(); }, label: '≡', title: 'Wyrównanie (kolejne dotknięcia: środek, prawo, lewo)' },
      { id: 'sum', label: 'Σ', title: 'Suma' },
      { select: 'numfmt', title: 'Format liczb' },
    ],
    insert: [['Wstaw', null], ['Wiersz', mpress('addrow'), undefined, '▤'], ['Kolumnę', mpress('addcol'), undefined, '▥'], ['Nowy arkusz', mpress('addsheet'), undefined, '📄'], ['📋 Kreator tabeli', mpress('tblwiz')], ['🖼 Obraz', () => insertImage()], ['📊 Wykres kolumnowy', chart('column')], ['🥧 Wykres kołowy', chart('pie')], ['📈 Wykres liniowy', chart('line')], ['📊 Wykres złożony', chart('combo')], ['🔗 Łącze…', () => tools.linkDialog()]],
    more: [['Plik', null], ['📄 Nowy skoroszyt', mpress('new')], ['📂 Otwórz…', mpress('open')], ['✏️ Zmień nazwę', () => $<HTMLInputElement>('title').select()], ['Edycja', null], ['🔍 Znajdź i zamień', mpress('find')], ['Dane', null], ['A→Z Sortuj rosnąco', mpress('sortasc')], ['Z→A Sortuj malejąco', mpress('sortdesc')], ['Filtr w nagłówku', () => tools.toggleFilter()], ['🎯 Szukaj wyniku…', () => tools.seekDialog()], ['Usuń wiersz', mpress('delrow')], ['Usuń kolumnę', mpress('delcol')], ['Arkusz', null], ['Komórki…', () => formatDialog()], ['Scal / rozdziel komórki', mpress('merge')], ['Zamroź / odmroź okienka', mpress('freeze')], ['📐 Układ strony…', () => tools.pageDialog()], ['Narzędzia', null], ['📋 Kreator tabeli', mpress('tblwiz')], ['✨ Asystent AI', mpress('ai')]],
  });
  window.addEventListener('paker:leave', () => window.removeEventListener('keydown', onFindKey), { once: true });
  return documentGuard(root, {
    discardFile: () => { dirty = false; baseline = state(); },
    saveFile: () => save(lastFmt === 'ods' ? 'ods' : 'xlsx', download, true),
    prepare: () => commitEdit(),
    dirty: () => dirty || state() !== baseline,
    draftKey: DRAFT_KEY,
    saveDraft: () => { localStorage.setItem(DRAFT_KEY, draftState()); drafts.cancel(); },
    discard: () => { localStorage.removeItem(DRAFT_KEY); draftOwners.delete(wb); drafts.cancel(); },
  });
}
