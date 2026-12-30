/** Równania w zapisie liniowym: a/b (ułamek), x^2, x_i, sqrt(x), root(3;x), alpha, pi, <=, >=, !=, +-, inf, sum, int. */
export type Eq =
  | { k: 'seq'; c: Eq[] } | { k: 't'; s: string } | { k: 'grp'; c: Eq[] }
  | { k: 'f'; n: Eq; d: Eq } | { k: 'sup'; b: Eq; e: Eq } | { k: 'sub'; b: Eq; e: Eq } | { k: 'rad'; c: Eq[]; degree?: Eq[] }
  | { k:'pre'; sub:Eq[]; sup:Eq[]; base:Eq[] };

const SYM: Record<string, string> = {
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ε', theta: 'θ', lambda: 'λ', mu: 'μ', pi: 'π', rho: 'ρ', sigma: 'σ', tau: 'τ', phi: 'φ', omega: 'ω',
  Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Pi: 'Π', Sigma: 'Σ', Phi: 'Φ', Omega: 'Ω',
  inf: '∞', infty: '∞', sum: '∑', int: '∫', prod: '∏', times: '×', cdot: '·', approx: '≈', deg: '°', partial: '∂', nabla: '∇',
};
const OPS: [string, string][] = [['<=', '≤'], ['>=', '≥'], ['!=', '≠'], ['+-', '±'], ['->', '→'], ['=>', '⇒']];

export function parseEq(src: string): Eq {
  // Keep the original text editable when an imported expression would exceed
  // the parser/renderer's safe recursion budget.
  let depth = 0, operators = 0;
  if (src.length > 4096) return { k: 't', s: src };
  for (const ch of src) {
    if (ch === '(') depth++;
    else if (ch === ')') depth = Math.max(0, depth - 1);
    else if (ch === '/' || ch === '^' || ch === '_') operators++;
    if (depth > 64 || operators > 256) return { k: 't', s: src };
  }
  let i = 0;
  const peek = () => src[i];
  const space = (c: string | undefined) => c !== undefined && /\s/u.test(c);
  const skipWs = () => { while (i < src.length && space(src[i])) i++; };
  const seq = (nested = false, stopSemi = false): Eq[] => {
    const out: Eq[] = [];
    while (i < src.length && (!nested || peek() !== ')') && (!stopSemi || peek() !== ';')) {
      if (space(peek())) { i++; continue; }
      out.push(frac());
    }
    return out;
  };
  const unwrap = (e: Eq): Eq => (e.k === 'grp' ? { k: 'seq', c: e.c } : e);
  // A unary sign belongs to the operand after '/' or a script marker.
  // Read signs iteratively so a long pasted sign sequence cannot recurse.
  const signed=(read:()=>Eq):Eq=>{
    const start=i, signs:Eq[]=[];
    while(i<src.length){
      const ch=peek();
      if(src.startsWith('->',i))break;
      if(src.startsWith('+-',i)){signs.push({k:'t',s:'±'});i+=2;}
      else if(ch==='+'||ch==='-'||ch==='−'||ch==='±'||ch==='∓'){signs.push({k:'t',s:ch});i++;}
      else break;
      skipWs();
    }
    if(!signs.length || i>=src.length || /[)\/^_;]/.test(peek())){
      i=start;return read();
    }
    const operand=read();
    return {k:'seq',c:[...signs,operand]};
  };
  const frac = (): Eq => {
    let l = script(); skipWs();
    while (peek() === '/') { i++; skipWs(); const r = signed(script); l = { k: 'f', n: unwrap(l), d: unwrap(r) }; skipWs(); }
    return l;
  };
  const script = (): Eq => {
    let b = atom(); skipWs();
    while (peek() === '^' || peek() === '_') {
      const op = src[i++]; skipWs();
      const a = unwrap(signed(atom));
      b = op === '^' ? { k: 'sup', b, e: a } : { k: 'sub', b, e: a };
      skipWs();
    }
    return b;
  };
  const atom = (): Eq => {
    if (i >= src.length) return { k: 't', s: '' };
    // JavaScript positions are UTF-16 offsets; a mathematical symbol can
    // occupy two code units. Keep the whole code point as a single atom.
    const ch = String.fromCodePoint(src.codePointAt(i)!);
    if (ch === '√') {
      // eqPlain/ODT and copied math often use the Unicode spelling rather
      // than "sqrt". Preserve a grouped root as a structural rad node.
      i++; const after=i; skipWs();
      if(peek()==='('){
        i++; const c=seq(true);
        if(peek()!==')') return {k:'seq',c:[{k:'t',s:'√('},...c]};
        i++; return {k:'rad',c};
      }
      i=after; return {k:'t',s:'√'};
    }
    if (ch === '(') {
      i++; const c = seq(true);
      if (peek() !== ')') return { k: 'seq', c: [{ k: 't', s: '(' }, ...c] };
      i++; return { k: 'grp', c };
    }
    if (ch === ')') { i++; return { k: 't', s: ')' }; }
    for (const [a, b] of OPS) if (src.startsWith(a, i)) { i += a.length; return { k: 't', s: b }; }
    if (/[A-Za-z]/.test(ch)) {
      let w = ''; while (i < src.length && /[A-Za-z]/.test(src[i])) w += src[i++];
      if(w==='pre'){
        const end=i;skipWs();
        if(peek()==='('){
          const begin=i;
          i++;
          const sub=seq(true,true), hasSub=peek()===';';
          if(hasSub)i++;
          const sup=hasSub?seq(true,true):[], hasSup=peek()===';';
          if(hasSup)i++;
          const base=hasSup?seq(true,true):[];
          if(hasSub&&hasSup&&base.length&&peek()===')'){
            i++;return {k:'pre',sub,sup,base};
          }
          // Preserve incomplete input without fabricating a prescript.
          return {k:'t',s:'pre'+src.slice(begin,i)};
        }
        i=end;
      }
      if (w === 'root') {
        const end = i;
        skipWs();
        if (peek() === '(') {
          i++;
          const degree = seq(true, true);
          const separated = peek() === ';';
          if (separated) i++;
          const c = separated ? seq(true) : [];
          const closed = peek() === ')';
          if (closed) i++;
          if (separated && closed && degree.length && c.length) return { k: 'rad', c, degree };
          // Preserve malformed expressions as editable text without reparsing.
          return { k: 'seq', c: [{ k: 't', s: 'root(' }, ...degree,
            ...(separated ? [{ k: 't', s: ';' } as Eq, ...c] : []),
            ...(closed ? [{ k: 't', s: ')' } as Eq] : [])] };
        }
        i = end;
      }
      if (w === 'sqrt') {
        // Do not turn a pasted space between the function and its
        // parentheses into four ordinary variable letters.
        const end = i;
        skipWs();
        if (peek() === '(') {
          i++; const c = seq(true);
          if (peek() !== ')') return { k: 'seq', c: [{ k: 't', s: 'sqrt(' }, ...c] };
          i++; return { k: 'rad', c };
        }
        i = end;
      }
      if (Object.prototype.hasOwnProperty.call(SYM, w)) return { k: 't', s: SYM[w] };
      // słowo = funkcja (sin, log…) zostaje w całości, pojedyncze litery to zmienne
      if (/^(sin|cos|tan|tg|ctg|log|ln|lim|exp|max|min)$/.test(w)) return { k: 't', s: w };
      i -= w.length - 1; return { k: 't', s: w[0] };
    }
    if (/[0-9.,]/.test(ch)) { let w = ''; while (i < src.length && /[0-9.,]/.test(src[i])) w += src[i++]; return { k: 't', s: w }; }
    i+=ch.length; return { k: 't', s: ch };
  };
  return { k: 'seq', c: seq() };
}

const e = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export function eqHtml(x: Eq): string {
  switch (x.k) {
    case 'seq': return x.c.map(eqHtml).join('');
    case 't': return /^[A-Za-zα-ωΑ-Ω]$/.test(x.s) ? `<i>${e(x.s)}</i>` : e(x.s);
    case 'grp': return '(' + x.c.map(eqHtml).join('') + ')';
    case 'f': return `<span class="eq-f"><span class="eq-n">${eqHtml(x.n)}</span><span class="eq-d">${eqHtml(x.d)}</span></span>`;
    case 'sup': return eqHtml(x.b) + `<sup>${eqHtml(x.e)}</sup>`;
    case 'sub': return eqHtml(x.b) + `<sub>${eqHtml(x.e)}</sub>`;
    case 'pre': return `<span class="eq-prescripts" style="display:inline-grid;vertical-align:middle;line-height:1;font-size:.7em;text-align:right"><span>${x.sup.map(eqHtml).join('') || '&#160;'}</span><span>${x.sub.map(eqHtml).join('') || '&#160;'}</span></span>` + x.base.map(eqHtml).join('');
    case 'rad': return `<span class="eq-r">${x.degree ? `<sup class="eq-degree">${x.degree.map(eqHtml).join('')}</sup>` : ''}√<span class="eq-rc">${x.c.map(eqHtml).join('')}</span></span>`;
  }
}

/** Zapis liniowy w postaci „czystego tekstu” (do ODT, wyszukiwania itp.). */
export function eqPlain(src: string): string {
  // Operands originating from parenthesized expressions become seq nodes
  // when parsed. Restore their grouping in the plain-text representation so
  // copying/export to ODT does not change mathematical precedence.
  const operand = (x: Eq, script = false): string => {
    if (x.k !== 'seq') return p(x);
    const child = x.c.length === 1 ? x.c[0] : undefined;
    // A single power/subscript in a fraction already binds more tightly
    // than '/', so OMML's extra grouping is redundant. In a script itself,
    // grouping a nested script is essential to preserve its structure.
    const simple = child && (child.k === 't' || (!script && (child.k === 'sup' || child.k === 'sub')));
    // Keep the established plain-text spelling of juxtaposed variables or
    // numbers in fraction operands (a/(bc) -> a/bc); compound expressions
    // containing operators, however, need their parentheses. Scripts still
    // require grouping for multi-atom exponents and subscripts.
    const juxtaposed = !script && x.c.length>0 && x.c.every(c=>c.k==='t' && /^[\p{L}\p{M}\p{N}.,]+$/u.test(c.s));
    // An unfinished opening parenthesis (or sqrt() call) is already a
    // literal part of the parsed sequence. Never invent its closing one.
    const first=x.c[0], unfinished=first?.k==='t' && (first.s==='(' || first.s==='sqrt(' || first.s==='√(');
    return simple || juxtaposed || unfinished ? p(x) : `(${p(x)})`;
  };
  const p = (x: Eq): string => {
    switch (x.k) {
      case 'seq': return x.c.map(p).join('');
      case 't': return x.s;
      case 'grp': return '(' + x.c.map(p).join('') + ')';
      case 'f': return `${operand(x.n)}/${operand(x.d)}`;
      case 'sup': return `${p(x.b)}^${operand(x.e, true)}`;
      case 'sub': return `${p(x.b)}_${operand(x.e, true)}`;
      case 'pre': return 'pre('+[x.sub,x.sup,x.base].map(c=>c.map(p).join('')).join(';')+')';
      case 'rad': return x.degree ? 'root(' + x.degree.map(p).join('') + ';' + x.c.map(p).join('') + ')' : '√(' + x.c.map(p).join('') + ')';
    }
  };
  return p(parseEq(src));
}

/** OMML (Word) -> zapis liniowy. */
export function ommlToLinear(el: Element): string {
  const kid = (n: Element, name: string) => Array.from(n.children).find((c) => c.localName === name);
  const lin = (n: Element | undefined): string => (n ? Array.from(n.children).map(one).join('') : '');
  const g = (s: string) => (/^(.|\d[\d.,]*)$/u.test(s) || s === '' ? s : `(${s})`);
  const one = (n: Element): string => {
    switch (n.localName) {
      case 't': return n.textContent ?? '';
      case 'r': return Array.from(n.children).map(one).join('');
      case 'f': return `${g(lin(kid(n, 'num')))}/${g(lin(kid(n, 'den')))}`;
      case 'sSup': return `${g(lin(kid(n, 'e')))}^${g(lin(kid(n, 'sup')))}`;
      case 'sSub': return `${g(lin(kid(n, 'e')))}_${g(lin(kid(n, 'sub')))}`;
      case 'sSubSup': return `${g(lin(kid(n, 'e')))}_${g(lin(kid(n, 'sub')))}^${g(lin(kid(n, 'sup')))}`;
      case 'sPre': {
        const part=(name:string)=>{const s=lin(kid(n,name));return s.includes(';')?'('+s+')':s;};
        return 'pre('+[part('sub'),part('sup'),part('e')].join(';')+')';
      }
      case 'rad': {
        const body = lin(kid(n, 'e'));
        const hide = kid(kid(n, 'radPr') ?? n, 'degHide');
        const value = hide?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'val') ?? hide?.getAttribute('m:val');
        const degree = lin(kid(n, 'deg'));
        return degree && !(hide && /^(1|true|on)$/i.test(value ?? 'true'))
          ? `root(${degree.includes(';') ? '('+degree+')' : degree};${body})`
          : `sqrt(${body})`;
      }
      case 'd': {
        const pr = kid(n, 'dPr');
        const attr = (name: string, fallback: string) => {
          const el = pr && kid(pr, name);
          // Empty strings explicitly suppress a delimiter.
          return el ? (el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'val') ?? el.getAttribute('m:val') ?? '') : fallback;
        };
        return attr('begChr', '(') +
          Array.from(n.children).filter(c => c.localName === 'e').map(lin).join(attr('sepChr', '|')) +
          attr('endChr', ')');
      }
      case 'm': {
        // The linear editor cannot lay out native OMML matrices yet.
        // Preserve the actual row/column boundaries instead of fusing
        // neighboring numbers into an unrelated value (e.g. 1 2 -> 12).
        const rows=Array.from(n.children).filter(c=>c.localName==='mr')
          .map(row=>Array.from(row.children).filter(c=>c.localName==='e').map(lin).join(' | '));
        return '['+rows.join('; ')+']';
      }
      case 'eqArr': {
        // Preserve distinct equations as an editable linear sequence.
        return Array.from(n.children).filter(c=>c.localName==='e').map(lin).join('; ');
      }
      case 'func': {
        const name = lin(kid(n, 'fName')), argument = lin(kid(n, 'e'));
        // Juxtaposition without a separator turns "sin" + "x" into the
        // variable sequence s i n x and loses the recognized operator.
        return name && argument ? name + ' ' + argument : name || argument;
      }
      case 'limLow': case 'limUpp': {
        const base = lin(kid(n, 'e')), limit = lin(kid(n, 'lim'));
        // Keep the bound attached to its base rather than making it an
        // ordinary trailing variable. Known upright operators remain intact.
        const b = /^(sin|cos|tan|tg|ctg|log|ln|lim|exp|max|min)$/.test(base) ? base : g(base);
        return limit ? b + (n.localName === 'limLow' ? '_' : '^') + g(limit) : b;
      }
      case 'e': case 'num': case 'den': case 'sup': case 'sub': case 'oMath': return lin(n);
      case 'nary': {
        const pr = kid(n, 'naryPr');
        const attr = (name: string) => {
          const el = pr && kid(pr, name);
          return el?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'val') ?? el?.getAttribute('m:val');
        };
        const hidden = (name: string) => !!pr && !!kid(pr, name) && /^(1|true|on)$/i.test(attr(name) ?? 'true');
        const sub = hidden('subHide') ? '' : lin(kid(n, 'sub'));
        const sup = hidden('supHide') ? '' : lin(kid(n, 'sup'));
        return (attr('chr') || '∑') + (sub ? '_' + g(sub) : '') + (sup ? '^' + g(sup) : '') + (sub || sup ? ' ' : '') + lin(kid(n, 'e'));
      }
      default: return Array.from(n.children).filter((c) => !/Pr$/.test(c.localName)).map(one).join('');
    }
  };
  return lin(el);
}

