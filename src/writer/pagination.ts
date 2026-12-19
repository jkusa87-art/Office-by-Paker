export interface PageBlock {
  top: number;
  bottom: number;
  manual?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  // Read line or row positions only for blocks crossing a page boundary.
  starts?: () => number[];
  rows?: boolean;
}

export function paginate(blocks: PageBlock[], height: number) {
  const cuts: number[] = [];
  const gaps: {index:number; size:number}[] = [];
  let shift = 0, end = height;
  if (!(height > 0)) return {cuts,gaps};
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
    if (b.manual) {
      const next = blocks[i+1]?.top ?? b.bottom;
      advance(next + shift, i);
      continue;
    }
    const top = b.top + shift;
    let last = i;
    while (blocks[last].keepNext && blocks[last+1] && !blocks[last+1].manual &&
           blocks[last+1].bottom - b.top <= height) last++;
    let groupEnd = blocks[last].bottom + shift;
    // A heading can share a page with the start of a long paragraph or table.
    const following = blocks[last + 1];
    if (blocks[last].keepNext && following && !following.manual && groupEnd <= end &&
        following.bottom + shift > end && following.bottom - b.top > height) {
      const starts = following.starts?.() ?? [];
      const required = starts[following.rows ? 1 : 2] ?? following.bottom;
      if (required - b.top <= height) groupEnd = required + shift;
    }
    if (top > end - height + 0.5 && groupEnd > end + 0.5 &&
        (last > i || b.keepNext || b.keepLines || top >= end)) advance(top, i);
    if (b.bottom + shift <= end + 0.5) continue;
    const starts = b.starts?.() ?? [];
    let first = 0;
    while (b.bottom + shift > end + 0.5) {
      let split = first;
      while (split < starts.length && starts[split] + shift <= end + 0.5) split++;
      // The line preceding the first overflowing start may itself cross the edge.
      if (split > first) split--;
      if (!b.rows && starts.length - split === 1 && split - first >= 3) split--;
      const min = b.rows ? 1 : 2;
      if (first === 0 && b.top + shift > end - height + 0.5 &&
          (split < min || (!b.rows && starts.length < 4))) {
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
  return {cuts,gaps};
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
    return {
      top:y(rect.top), bottom:y(rect.bottom), manual:el.hasAttribute('data-page-break'), rows,
      keepNext:el.hasAttribute('data-keep-next') ? el.getAttribute('data-keep-next') === '1' : heading,
      keepLines:el.hasAttribute('data-keep-lines') ? el.getAttribute('data-keep-lines') === '1' : heading,
      starts: () => {
        if (rows) return Array.from(el.querySelectorAll(':scope > li, :scope > tbody > tr, :scope > table > tbody > tr'), r => y(r.getBoundingClientRect().top));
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
  const size = Math.floor(height * 64) / 64;
  if (size < 1 || !Number.isFinite(size)) return [];
  const scope = '#sheet .doc';
  const rules = [
    scope + '{column-height:' + size + 'px;column-wrap:wrap;row-gap:0;min-height:0}',
    scope + ' > .pagebreak{column-span:all;height:0;margin:0;border:0;overflow:visible}',
    scope + ' > .cols-sec{column-span:all}',
    scope + ' :is(h1,h2,h3,h4,h5,h6,[data-keep-next="1"]):not([data-keep-next="0"]){break-after:avoid}',
    scope + ' :is(tr,[data-keep-lines="1"]){break-inside:avoid}',
    scope + ' p{widows:2;orphans:2}',
  ];
  const apply = () => { style.textContent = '@media screen {' + rules.join('') + '}'; };
  apply();
  const origin = doc.getBoundingClientRect();
  const zoom = Number(doc.closest<HTMLElement>('#sheet')?.style.zoom) || 1;
  let previous = 0;
  const children = Array.from(doc.children);
  for (const [i, child] of children.entries()) {
    if (!child.hasAttribute('data-page-break')) continue;
    const top = (child.getBoundingClientRect().top - origin.top) / zoom;
    const space = columnBreakHeight(top, size, previous);
    previous = top + space;
    rules.push(scope + ' > .pagebreak:nth-child(' + (i+1) + '){height:' + Math.max(0, space - 0.05) + 'px}');
    apply();
  }
  // Measure actual fragments, not the editor's minimum height. Older engines
  // still balance columns and honor full-width manual page breaks.
  let bottom = 0;
  for (const child of children) {
    for (const rect of child.getClientRects()) bottom = Math.max(bottom, (rect.bottom - origin.top) / zoom);
  }
  const pages = Math.max(Math.ceil((bottom - 0.5) / size), Math.round(previous / size) + 1);
  return Array.from({length: pages - 1}, (_,i) => size * (i+1));
}
