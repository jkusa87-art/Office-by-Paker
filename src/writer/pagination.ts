export function paperScale(doc: HTMLElement) {
  const sheet = doc.closest<HTMLElement>('#sheet');
  if (!sheet || !sheet.offsetWidth) return 1;
  return sheet.getBoundingClientRect().width / (parseFloat(getComputedStyle(sheet).width) || sheet.offsetWidth) || 1;
}

export interface PageBlock {
  top: number;
  bottom: number;
  manual?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  // Read line or row positions only for blocks crossing a page boundary.
  starts?: (height: number) => number[];
  rows?: boolean;
}

export function paginate(blocks: PageBlock[], height: number) {
  const cuts: number[] = [];
  const gaps: {index:number; size:number}[] = [];
  let shift = 0, end = height;
  // Guard the visual pagination pass against corrupt or enormous measurements.
  // Returning no calculated cuts leaves the document contents intact.
  const maxCuts = 10000;
  // An invalid measurement or subpixel printable area must not generate an
  // unbounded sequence of page cuts. The document remains untouched.
  if (!Number.isFinite(height) || height < 1 || blocks.some(b => !Number.isFinite(b.top) || !Number.isFinite(b.bottom))) return {cuts,gaps};
  function advance(at: number, index?: number) {
    const gap = index == null ? 0 : Math.max(0, end - at);
    if (gap && index != null) {
      gaps.push({index, size:gap});
      shift += gap;
    }
    cuts.push(at + gap);
    end = at + gap + height;
  }
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i];
    if(cuts.length>=maxCuts||b.bottom<b.top||!Number.isFinite(b.bottom+shift)||!Number.isFinite(end))return {cuts:[],gaps:[]};
    if (b.manual) {
      const next = blocks[i+1]?.top ?? b.bottom;
      // A large vertical space is still part of the layout. Account for all
      // intervening physical pages before the explicit break.
      // The marker itself takes no room in print, so a break that merely follows the last
      // line of a full page must not add an empty one.
      const before=blocks[i-1]?.bottom, from=before!==undefined&&b.top-before<=24?Math.min(before,b.top):b.top;
      while(from+shift>end+0.5){
        if(cuts.length>=maxCuts)return {cuts:[],gaps:[]};
        advance(end);
      }
      if(cuts.length>=maxCuts)return {cuts:[],gaps:[]};
      advance(next + shift, i);
      continue;
    }
    const top = b.top + shift;
    while(top>end+0.5){
      if(cuts.length>=maxCuts)return {cuts:[],gaps:[]};
      advance(end);
    }
    let last = i;
    while (blocks[last].keepNext && blocks[last+1] && !blocks[last+1].manual &&
           blocks[last+1].bottom - b.top <= height) last++;
    let groupEnd = blocks[last].bottom + shift;
    // A heading can share a page with the start of a long paragraph or table.
    const following = blocks[last + 1];
    if (blocks[last].keepNext && following && !following.manual && groupEnd <= end &&
        following.bottom + shift > end && following.bottom - b.top > height) {
      const starts = following.starts?.(height) ?? [];
      const required = starts[following.rows || following.widowControl===false ? 1 : 2] ?? following.bottom;
      if (required - b.top <= height) groupEnd = required + shift;
    }
    if (top > end - height + 0.5 && groupEnd > end + 0.5 &&
        (last > i || b.keepNext || (b.keepLines&&b.bottom-b.top<=height) || top >= end)) advance(top, i);
    if (b.bottom + shift <= end + 0.5) continue;
    const starts = b.starts?.(height) ?? [];
    const protectWidows=!b.rows&&b.widowControl!==false;
    let first = 0;
    while (b.bottom + shift > end + 0.5) {
      if(cuts.length>=maxCuts||!Number.isFinite(end)||!Number.isFinite(b.bottom+shift))return {cuts:[],gaps:[]};
      let split = first;
      while (split < starts.length && starts[split] + shift <= end + 0.5) split++;
      // The line preceding the first overflowing start may itself cross the edge.
      if (split > first) split--;
      if (protectWidows && starts.length - split === 1 && split - first >= 3) split--;
      const min = protectWidows ? 2 : 1;
      if (first === 0 && b.top + shift > end - height + 0.5 &&
          (split < min || (protectWidows && starts.length < 4))) {
        advance(b.top + shift, i);
      } else if (split > first && starts[split] + shift > end - height + 0.5) {
        advance(starts[split] + shift);
        first = split;
      } else {
        // An oversized image or row cannot be kept on one page.
        advance(end);
      }
    }
  }
  return Number.isFinite(end)&&Number.isFinite(shift)?{cuts,gaps}:{cuts:[],gaps:[]};
}

const layoutTable=(el:Element):HTMLTableElement|null=>el.matches('table')?el as HTMLTableElement:el.matches('.tableWrapper')?el.querySelector<HTMLTableElement>('table'):null;
const tableOrBlockFlag=(el:Element,table:HTMLTableElement|null,attr:string,tableAttr:string,fallback=false):boolean=>{
 const explicit=el.getAttribute(attr);if(explicit!==null)return explicit==='1';
 const value=table?.getAttribute(tableAttr);return value==null?fallback:value==='1';
};

/** When a row explicitly permits splitting, find horizontal boundaries
 * that do not cut text or images in any of its cells. Conservative: when
 * geometry is unavailable, the ordinary whole-row boundary remains. */
function rowContentStarts(row:HTMLTableRowElement,coordinate:(v:number)=>number):number[]{
  const bounds=row.getBoundingClientRect(),boxes:{top:number;bottom:number}[]=[];
  const add=(r:DOMRect)=>{
    if(r.height>0&&Number.isFinite(r.top)&&Number.isFinite(r.bottom))boxes.push({top:r.top,bottom:r.bottom});
  };
  for(const cell of Array.from(row.cells)){
    // Nested tables require their own layout; don't advertise an unsafe cut
    // through one of those structures.
    if(cell.querySelector('table'))return [];
    const walker=document.createTreeWalker(cell,NodeFilter.SHOW_TEXT);
    const range=document.createRange();
    for(let text=walker.nextNode();text;text=walker.nextNode()){
      if(!text.nodeValue?.trim())continue;
      range.selectNodeContents(text);
      if(typeof range.getClientRects!=='function')return [];
      for(const rect of Array.from(range.getClientRects()))add(rect);
    }
    for(const obj of Array.from(cell.querySelectorAll('img,svg,video,[contenteditable="false"]')))add(obj.getBoundingClientRect());
  }
  boxes.sort((a,b)=>a.top-b.top||b.bottom-a.bottom);
  let covered=-Infinity,previous=-Infinity;
  const starts:number[]=[];
  for(const box of boxes){
    if(covered!==-Infinity&&box.top>bounds.top+1&&box.top<bounds.bottom-1&&box.top>=covered-0.5&&box.top>previous+1){
      starts.push(coordinate(box.top));previous=box.top;
    }
    covered=Math.max(covered,box.bottom);
  }
  return starts;
}

export function measureBlocks(doc: HTMLElement, sheet: HTMLElement): PageBlock[] {
  const origin = sheet.getBoundingClientRect();
  const zoom = origin.width / sheet.offsetWidth || 1;
  const padding = parseFloat(getComputedStyle(sheet).paddingTop || '0');
  const y = (v: number) => (v - origin.top) / zoom - padding;
  return Array.from(doc.children, el => {
    const rect = el.getBoundingClientRect();
    const heading = /^H[1-6]$/.test(el.tagName);
    const rows = el.matches('table,.tableWrapper,ul,ol');
    const table=layoutTable(el);
    return {
      top:y(rect.top), bottom:y(rect.bottom), manual:el.hasAttribute('data-page-break'), rows,
      keepNext:tableOrBlockFlag(el,table,'data-keep-next','data-table-keep-next',heading),
      keepLines:tableOrBlockFlag(el,table,'data-keep-lines','data-table-keep-together',heading),
      widowControl:el.getAttribute('data-widow-control')!=='0',
      starts: (height: number) => {
        if (rows) {
          if (el.matches('ul,ol') || !table) return Array.from(el.children, r => y(r.getBoundingClientRect().top));
          // Native rows follow visual section order and exclude nested tables.
          const records = Array.from(table.rows);
          const starts = records.map(r => y(r.getBoundingClientRect().top));
          const body = records.findIndex(r => r.parentElement?.tagName !== 'THEAD' &&
            Array.from(r.cells).some(cell => cell.tagName === 'TD'));
          // Keep the header with the first record when the pair fits on a page.
          const keepHeader=body>0&&(starts[body+1]??y(rect.bottom))-y(rect.top)<=height;
          const boundaries:number[]=[];
          for(const [i,row] of records.entries()){
            if(!keepHeader||i===0||i>body)boundaries.push(starts[i]);
            if((!keepHeader||i>body)&&row.getAttribute('data-row-split')==='1')
              boundaries.push(...rowContentStarts(row,y));
          }
          return [...new Set(boundaries)].sort((a,b)=>a-b);
        }
        const range = document.createRange();
        range.selectNodeContents(el);
        const lines: number[] = [];
        let bottom = -Infinity;
        for (const rect of range.getClientRects()) {
          if (!rect.height || rect.top < bottom - 1) continue;
          lines.push(y(rect.top));
          bottom = rect.bottom;
        }
        return lines;
      },
    };
  });
}

export function columnBreakHeight(y: number, height: number, previous: number) {
  // A break exactly on a boundary must not add another empty page.
  const boundary = Math.max(previous + height, Math.ceil((y - 0.1) / height) * height);
  return Math.max(0, boundary - y);
}

// Keep layout out of the editable DOM and out of exported HTML. Browsers with
// wrapped columns fragment text into rows, each one printable page high.
export function layoutColumns(doc: HTMLElement, style: HTMLStyleElement, height: number): number[] {
  return columnCuts(doc, height, [], (rules) => { style.textContent = '@media screen {' + rules.join('') + '}'; }, [{from: 0, to: doc.children.length}])[0]!;
}

export const wrapsColumns = () => typeof CSS !== 'undefined' && CSS.supports('column-height:1px') && CSS.supports('column-wrap:wrap');
export const columnSize = (height: number) => Math.floor(height * 64) / 64;
/** Free space after `y` so that the next set of columns starts a full row: browsers count
 * column rows from the top of the document, full-width blocks included. */
export const rowSpace = (y: number, size: number) => (Math.ceil((y - 0.1) / size) * size - y + 0.1);

/** Page cuts of each range of blocks set in the document columns, counted from
 * the top of the range. Rules are added to `rules`. Ranges are separated by
 * full-width blocks, so each one starts a new set of columns. */
export function columnCuts(doc: HTMLElement, height: number, rules: string[], show: (rules: string[]) => void, ranges: {from:number; to:number}[]): number[][] {
  const size = columnSize(height);
  if (size < 1 || !Number.isFinite(size)) return ranges.map(() => []);
  const scope = '#sheet .doc';
  rules.push(
    scope + '{column-height:' + size + 'px;column-wrap:wrap;row-gap:0;min-height:0}',
    scope + ' > .pagebreak{column-span:all;height:0;margin:0;border:0;overflow:visible}',
    scope + ' > :is(.cols-sec,.page-sect){column-span:all}',
    scope + ' :is(h1,h2,h3,h4,h5,h6,[data-keep-next="1"],table[data-table-keep-next="1"]):not([data-keep-next="0"]){break-after:avoid}',
    scope + ' .tableWrapper:has(> table[data-table-keep-next="1"]){break-after:avoid}',
    scope + ' :is(tr:not([data-row-split="1"]),[data-keep-lines="1"],table[data-table-keep-together="1"]){break-inside:avoid}',
    scope + ' tr[data-row-split="1"]{break-inside:auto}',
    scope + ' .tableWrapper:has(> table[data-table-keep-together="1"]){break-inside:avoid}',
    scope + ' p{widows:2;orphans:2}',
    scope + ' [data-widow-control="0"]{widows:1;orphans:1}',
  );
  const apply = () => show(rules);
  const native = wrapsColumns();
  const ends = native ? [] : legacyRules(doc, size, scope, rules, apply);
  apply();
  const zoom = paperScale(doc);
  const automatic = new Set(ends);
  const children = Array.from(doc.children);
  return ranges.map(({from, to}) => {
  if (native && children[from-1]?.hasAttribute('data-page-sect')) {
    const y = (children[from-1]!.getBoundingClientRect().bottom - doc.getBoundingClientRect().top) / zoom;
    rules.push(scope + ' > :nth-child(' + from + '){padding-bottom:' + rowSpace(y, size) + 'px}');
    apply();
  }
  const origin = {top: from ? children[from-1]!.getBoundingClientRect().bottom : doc.getBoundingClientRect().top};
  let previous = 0;
  for (let i = from; i < to; i++) {
    const child = children[i]!;
    if (i > from && automatic.has(i-1)) {
      const start = (child.getBoundingClientRect().top - origin.top) / zoom;
      const gap = Math.max(0, previous + size - start);
      previous = start + gap;
      if (gap > 0.1) {
        rules.push(scope + ' > :nth-child(' + i + ')::after{height:' + gap + 'px}');
        apply();
      }
    }
    if (!child.hasAttribute('data-page-break')) continue;
    const top = (child.getBoundingClientRect().top - origin.top) / zoom;
    const space = columnBreakHeight(top, size, previous);
    previous = top + space;
    // The break must fit in its row, and the text after it must begin past the row end:
    // a sliver of a row left in between would squeeze the first lines together.
    rules.push(scope + ' > .pagebreak:nth-child(' + (i+1) + '){height:' + Math.max(0, space - (from ? 0.15 : 0.05)) + 'px;margin-bottom:0.2px}');
    apply();
  }
  // Measure actual fragments, not the editor's minimum height. Older engines
  // still balance columns and honor full-width manual page breaks.
  let bottom = 0;
  for (const child of children.slice(from, to)) {
    for (const rect of child.getClientRects()) bottom = Math.max(bottom, (rect.bottom - origin.top) / zoom);
  }
  const pages = Math.max(Math.ceil((bottom - 0.5) / size), Math.round(previous / size) + 1);
  // Same bound as the ordinary pagination path: keep the editable content
  // and column layout intact if the browser reports pathological fragments.
  if (!Number.isSafeInteger(pages) || pages < 1 || pages > 10001) return [];
  return Array.from({length: pages - 1}, (_,i) => size * (i+1));
  });
}

// Page breaks inside a CSS multicolumn context can turn into column breaks
// when printed. Keep each page group in a separate fragmentation context.
export function printSections(doc: HTMLElement): HTMLElement {
  const copy = document.createElement('div');
  copy.className = 'doc print-sections';
  const children = Array.from(doc.children);
  const titleEnd = children.findIndex(el => el.hasAttribute('data-title') && el.hasAttribute('data-page-break'));
  let page: HTMLElement | undefined, columns: HTMLElement | undefined;
  for (const [i,child] of children.entries()) {
    if (!page) {
      page = document.createElement('section');
      copy.appendChild(page);
    }
    // Fragment pionowy lub poziomy drukuje się poza kolumnami, na własnych stronach.
    if (child.hasAttribute('data-page-sect')) {
      if (!page.childElementCount) page.appendChild(child.cloneNode(true));
      else copy.appendChild(document.createElement('section')).appendChild(child.cloneNode(true));
      columns = page = undefined;
      continue;
    }
    if (child.hasAttribute('data-page-break')) {
      if (children[i-1]?.hasAttribute('data-page-sect')) page.remove();
      columns = page = undefined;
      continue;
    }
    const node = child.cloneNode(true) as HTMLElement;
    if (i < titleEnd || child.hasAttribute('data-columns')) {
      page.appendChild(node);
      columns = undefined;
    } else {
      if (!columns) {
        columns = document.createElement('div');
        columns.style.columnCount = doc.style.columnCount;
        columns.style.columnGap = doc.style.columnGap;
        columns.style.columnRule = doc.style.columnRule;
        page.appendChild(columns);
      }
      columns.appendChild(node);
    }
  }
  // A final explicit break also starts a page, even without a following paragraph.
  if (doc.lastElementChild?.hasAttribute('data-page-break')) copy.appendChild(document.createElement('section'));
  return copy;
}

export function mountPrintLayout(doc: HTMLElement) {
  let copy: HTMLElement | undefined;
  const clear = () => {
    copy?.remove();
    copy = undefined;
    doc.classList.remove('printing-source');
  };
  const prepare = () => {
    clear();
    if (!doc.querySelector('[data-page-break], [data-columns]') && !(Number(doc.style.columnCount) > 1 && doc.querySelector('[data-page-sect]'))) return;
    copy = printSections(doc);
    doc.after(copy);
    doc.classList.add('printing-source');
  };
  window.addEventListener('beforeprint', prepare);
  window.addEventListener('afterprint', clear);
  return () => {
    window.removeEventListener('beforeprint', prepare);
    window.removeEventListener('afterprint', clear);
    clear();
  };
}

// Older engines balance a single tall set of columns. Measure at the real
// column width, then reset balancing between groups of complete paragraphs.
export function legacyColumnEnds(blocks: {height:number; keep:boolean; span:boolean}[], capacity:number) {
  const ends: number[] = [];
  let used = 0, start = 0;
  for (let i=0; i<blocks.length; i++) {
    const b = blocks[i];
    if (b.span) { used = 0; start = i+1; continue; }
    // Keep consecutive headings with the following paragraph as one unit.
    let last = i, group = b.height;
    while (blocks[last].keep && blocks[last+1] && !blocks[last+1].span &&
           group + blocks[last+1].height <= capacity) {
      group += blocks[++last].height;
    }
    if (i > start && used + group > capacity) {
      ends.push(i-1);
      start = i;
      used = 0;
    }
    used += group;
    i = last;
  }
  return ends;
}

function legacyRules(doc: HTMLElement, size: number, scope: string, rules: string[], apply: () => void) {
  const children = Array.from(doc.children);
  const title = children.findIndex(el => el.hasAttribute('data-title'));
  if (title >= 0) rules.push(scope + ' > :nth-child(-n+' + (title+1) + '){column-span:all}');
  const css = getComputedStyle(doc);
  const cols = Number(css.columnCount) || 1;
  const width = (parseFloat(css.width) - (cols-1) * (parseFloat(css.columnGap) || 0)) / cols;
  if (cols < 2 || !(width > 0)) return [];
  rules.push(scope + '{column-count:1!important;width:' + width + 'px!important}');
  apply();
  const zoom = paperScale(doc);
  const blocks = children.map((el,i) => {
    const span = i <= title || el.matches('[data-page-break],[data-columns],[data-page-sect]');
    const style = getComputedStyle(el);
    const keep = tableOrBlockFlag(el,layoutTable(el),'data-keep-next','data-table-keep-next',el.matches('h1,h2,h3,h4,h5,h6'));
    return {span, keep, height:el.getBoundingClientRect().height / zoom + (parseFloat(style.marginBottom) || 0)};
  });
  rules.pop();
  const ends = legacyColumnEnds(blocks, cols * size);
  for (const i of ends) rules.push(scope + ' > :nth-child(' + (i+1) + ')::after{content:"";display:block;column-span:all;height:0}');
  return ends;
}

/** Resolve a physical page without modifying selection or editor content. */
export function pageMarker(sheet:HTMLElement,marks:HTMLElement,index:number,count:number):HTMLElement|null {
  if(!Number.isSafeInteger(index)||index<1||index>count)return null;
  return index===1?sheet:marks.querySelector<HTMLElement>('[data-page="'+index+'"]');
}

