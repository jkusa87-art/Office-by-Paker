// Animacje obiektów: wejścia, wyróżnienia i wyjścia. Jeden opis służy pokazowi, zapisowi PPTX i ODP.
import { animationElements, validAnimationDirection, validAnimationDuration, type AnimationDirection, type Deck, type El } from './model';

export type AnimClass = 'entr' | 'emph' | 'exit';
export type AnimKind = NonNullable<El['anim']>;
export interface AnimDef { id: AnimKind; label: string; cls: AnimClass; preset: number; sub?: number; dir?: boolean; ms?: number; odp: string }
/** Kolejność jak na liście wyboru; `preset` to numer efektu w PowerPoincie. */
export const ANIMS: AnimDef[] = [
  { id: 'appear', label: 'Pojawienie', cls: 'entr', preset: 1, odp: 'ooo-entrance-appear' },
  { id: 'fade', label: 'Zanikanie', cls: 'entr', preset: 10, odp: 'ooo-entrance-fade-in' },
  { id: 'wipe', label: 'Wycieranie', cls: 'entr', preset: 22, dir: true, odp: 'ooo-entrance-wipe' },
  { id: 'fly', label: 'Wlot', cls: 'entr', preset: 2, dir: true, odp: 'ooo-entrance-fly-in' },
  { id: 'float', label: 'Unoszenie', cls: 'entr', preset: 42, ms: 1000, odp: 'ooo-entrance-ascend' },
  { id: 'zoom', label: 'Powiększenie', cls: 'entr', preset: 23, sub: 16, odp: 'ooo-entrance-zoom' },
  { id: 'split', label: 'Podział', cls: 'entr', preset: 16, sub: 37, odp: 'ooo-entrance-split' },
  { id: 'circle', label: 'Koło', cls: 'entr', preset: 6, sub: 32, ms: 1000, odp: 'ooo-entrance-circle' },
  { id: 'turn', label: 'Powiększenie z obrotem', cls: 'entr', preset: 31, ms: 1000, odp: 'ooo-entrance-turn-and-grow' },
  { id: 'pulse', label: 'Puls', cls: 'emph', preset: 26, odp: 'ooo-emphasis-flash-bulb' },
  { id: 'grow', label: 'Zmiana rozmiaru', cls: 'emph', preset: 6, ms: 2000, odp: 'ooo-emphasis-grow-and-shrink' },
  { id: 'spin', label: 'Obrót', cls: 'emph', preset: 8, ms: 2000, odp: 'ooo-emphasis-spin' },
  { id: 'teeter', label: 'Kołysanie', cls: 'emph', preset: 32, ms: 1000, odp: 'ooo-emphasis-teeter' },
  { id: 'xAppear', label: 'Zniknięcie', cls: 'exit', preset: 1, odp: 'ooo-exit-disappear' },
  { id: 'xFade', label: 'Zanikanie', cls: 'exit', preset: 10, odp: 'ooo-exit-fade-out' },
  { id: 'xWipe', label: 'Wycieranie', cls: 'exit', preset: 22, dir: true, odp: 'ooo-exit-wipe' },
  { id: 'xFly', label: 'Wylot', cls: 'exit', preset: 2, dir: true, odp: 'ooo-exit-fly-out' },
  { id: 'xZoom', label: 'Pomniejszenie', cls: 'exit', preset: 23, sub: 32, odp: 'ooo-exit-zoom' },
];
export const CLASS_LABEL: Record<AnimClass, string> = { entr: 'Wejście', emph: 'Wyróżnienie', exit: 'Wyjście' };
const byId = new Map(ANIMS.map((a) => [a.id, a]));
export const animDef = (kind: unknown): AnimDef | undefined => byId.get(kind as AnimKind);
export const isInstant = (kind: unknown) => kind === 'appear' || kind === 'xAppear';
export const animMs = (e: El) => (isInstant(e.anim) ? 0 : validAnimationDuration(e.animDuration) ? e.animDuration : 500);
const dirOf = (e: El): AnimationDirection => (validAnimationDirection(e.animDirection) ? e.animDirection : 'left');
const delayOf = (e: El) => (typeof e.animDelay === 'number' && Number.isFinite(e.animDelay) && e.animDelay > 0 ? Math.min(60000, Math.round(e.animDelay)) : 0);

/** Kroki pokazu: każde kliknięcie to jedna grupa; „z poprzednim” i „po poprzednim” dołączają do poprzedniej. */
export function animationSteps(els: El[]): { items: { el: El; at: number }[]; ms: number; auto: boolean }[] {
  const steps: ReturnType<typeof animationSteps> = [];
  let start = 0;
  for (const el of animationElements(els)) {
    const mode = el.animStart ?? 'click';
    if (mode === 'click' || !steps.length) { steps.push({ items: [], ms: 0, auto: mode !== 'click' }); start = 0; }
    const step = steps[steps.length - 1];
    if (mode === 'after') start = step.ms;
    const at = start + delayOf(el);
    step.items.push({ el, at });
    step.ms = Math.max(step.ms, at + animMs(el));
  }
  return steps;
}

const clip = (d: AnimationDirection) => (d === 'right' ? 'inset(0 0 0 100%)' : d === 'top' ? 'inset(0 0 100% 0)' : d === 'bottom' ? 'inset(100% 0 0 0)' : 'inset(0 100% 0 0)');
/** Klatki dla przeglądarki; `base` to obrót obiektu, którego animacja nie może zgubić. */
export function keyframes(e: El, deck: Pick<Deck, 'w' | 'h'>, base: string): Keyframe[] {
  const t = (s: string) => `${s} ${base}`.trim(), rest = base || 'none', d = dirOf(e);
  const away = d === 'right' ? `translate(${deck.w - e.x}px,0)` : d === 'top' ? `translate(0,${-(e.y + e.h)}px)` : d === 'bottom' ? `translate(0,${deck.h - e.y}px)` : `translate(${-(e.x + e.w)}px,0)`;
  const enter: Partial<Record<AnimKind, Keyframe[]>> = {
    fade: [{ opacity: 0 }, { opacity: 1 }], wipe: [{ clipPath: clip(d) }, { clipPath: 'inset(0)' }],
    fly: [{ transform: t(away) }, { transform: rest }], float: [{ opacity: 0, transform: t(`translate(0,${deck.h * 0.1}px)`) }, { opacity: 1, transform: rest }],
    zoom: [{ transform: t('scale(0)') }, { transform: rest }], split: [{ clipPath: 'inset(0 50%)' }, { clipPath: 'inset(0)' }],
    circle: [{ clipPath: 'circle(0%)' }, { clipPath: 'circle(75%)' }], turn: [{ opacity: 0, transform: t('scale(0) rotate(90deg)') }, { opacity: 1, transform: rest }],
  };
  const out: Partial<Record<AnimKind, AnimKind>> = { xFade: 'fade', xWipe: 'wipe', xFly: 'fly', xZoom: 'zoom' };
  const k = e.anim!;
  if (enter[k]) return enter[k]!;
  if (out[k]) return [...enter[out[k]!]!].reverse();
  if (k === 'pulse') return [{ transform: rest }, { transform: t('scale(1.05)'), opacity: 0.6 }, { transform: rest }];
  if (k === 'grow') return [{ transform: rest }, { transform: t('scale(1.5)') }];
  if (k === 'spin') return [{ transform: t('rotate(0deg)') }, { transform: t('rotate(360deg)') }];
  if (k === 'teeter') return [0, 2, -2, 2, -2, 0].map((a) => ({ transform: t(`rotate(${a}deg)`) }));
  return [];
}

// ---------- PPTX
const SUB: Record<AnimationDirection, number> = { left: 8, right: 2, top: 1, bottom: 4 };
const WIPE_SUB: Record<AnimationDirection, number> = { left: 8, right: 2, top: 4, bottom: 1 };
const WIPE_DIR: Record<AnimationDirection, string> = { left: 'left', right: 'right', top: 'up', bottom: 'down' };
function effectXml(e: El, def: AnimDef, tgt: string, nid: () => number): string {
  const ms = animMs(e), d = dirOf(e), out = def.cls === 'exit';
  const ctn = (extra = '', dur = ms) => `<p:cTn id="${nid()}" dur="${dur}"${extra}/>`;
  const set = (show: boolean, delay = 0) => `<p:set><p:cBhvr><p:cTn id="${nid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>${tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${show ? 'visible' : 'hidden'}"/></p:to></p:set>`;
  const filter = (f: string) => `<p:animEffect transition="${out ? 'out' : 'in'}" filter="${f}"><p:cBhvr>${ctn()}${tgt}</p:cBhvr></p:animEffect>`;
  const val = (v: string | number) => (typeof v === 'number' ? `<p:fltVal val="${v}"/>` : `<p:strVal val="${v}"/>`);
  const anim = (attr: string, from: string | number, to: string | number, add = false) => {
    const [a, b] = out ? [to, from] : [from, to];
    return `<p:anim calcmode="lin" valueType="num"><p:cBhvr${add ? ' additive="base"' : ''}>${ctn(' fill="hold"')}${tgt}<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val>${val(a)}</p:val></p:tav><p:tav tm="100000"><p:val>${val(b)}</p:val></p:tav></p:tavLst></p:anim>`;
  };
  const rot = (by: number, dur: number, delay = 0) => `<p:animRot by="${by}"><p:cBhvr><p:cTn id="${nid()}" dur="${dur}" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>${tgt}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`;
  const size = () => anim('ppt_w', 0, '#ppt_w') + anim('ppt_h', 0, '#ppt_h');
  let x = '';
  switch (e.anim) {
    case 'fade': case 'xFade': x = filter('fade'); break;
    case 'wipe': case 'xWipe': x = filter(`wipe(${WIPE_DIR[d]})`); break;
    case 'split': x = filter('barn(outVertical)'); break;
    case 'circle': x = filter('circle(out)'); break;
    case 'fly': case 'xFly': {
      const w = out ? 'ppt_w' : '#ppt_w', h = out ? 'ppt_h' : '#ppt_h', px = out ? 'ppt_x' : '#ppt_x', py = out ? 'ppt_y' : '#ppt_y';
      x = anim('ppt_x', d === 'left' ? `0-${w}/2` : d === 'right' ? `1+${w}/2` : px, px, true) + anim('ppt_y', d === 'top' ? `0-${h}/2` : d === 'bottom' ? `1+${h}/2` : py, py, true); break;
    }
    case 'float': x = filter('fade') + anim('ppt_x', '#ppt_x', '#ppt_x') + anim('ppt_y', '#ppt_y+.1', '#ppt_y'); break;
    case 'zoom': x = size(); break;
    case 'xZoom': x = anim('ppt_w', 0, 'ppt_w') + anim('ppt_h', 0, 'ppt_h'); break;
    case 'turn': x = size() + anim('style.rotation', 90, 0) + filter('fade'); break;
    case 'pulse': { const half = Math.max(1, Math.round(ms / 2)); x = `<p:animScale><p:cBhvr><p:cTn id="${nid()}" dur="${half}" autoRev="1" fill="hold"/>${tgt}</p:cBhvr><p:by x="105000" y="105000"/></p:animScale>`; break; }
    case 'grow': x = `<p:animScale><p:cBhvr>${ctn(' fill="hold"')}${tgt}</p:cBhvr><p:by x="150000" y="150000"/></p:animScale>`; break;
    case 'spin': x = rot(21600000, ms); break;
    case 'teeter': { const q = Math.max(1, Math.round(ms / 5)); x = [120000, -240000, 240000, -240000, 120000].map((by, i) => rot(by, i ? q : Math.max(1, q >> 1), i * q)).join(''); break; }
  }
  return def.cls === 'entr' ? set(true) + x : def.cls === 'exit' ? x + set(false, Math.max(0, ms - 1)) : x;
}
/** Oś czasu slajdu: animacje obiektów, a po nich odtwarzanie filmów i dźwięku. */
export function timingXml(els: El[], idOf: (el: El) => number): string {
  let id = 2; const nid = () => ++id;
  const target = (el: El) => `<p:tgtEl><p:spTgt spid="${idOf(el)}"/></p:tgtEl>`;
  const start = (delay: string | number) => `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>`;
  const par = (cond: string, inner: string) => `<p:par><p:cTn id="${nid()}" fill="hold">${cond}<p:childTnLst>${inner}</p:childTnLst></p:cTn></p:par>`;
  const media = els.filter((e) => e.av), auto = media.filter((e) => e.av!.auto);
  const steps = animationSteps(els).map((step) => {
    // Efekty startujące w różnych chwilach dostają osobne grupy z przesunięciem.
    let body = '', at = 0, end = 0;
    const flush: { at: number; xml: string }[] = [];
    for (const { el, at: when } of step.items) {
      const mode = el.animStart ?? 'click', def = animDef(el.anim)!, delay = delayOf(el);
      if (mode === 'after' && end > at) at = end;
      const sub = def.dir ? (el.anim === 'wipe' || el.anim === 'xWipe' ? WIPE_SUB : SUB)[dirOf(el)] : def.sub ?? 0;
      const head = `id="${nid()}" presetID="${def.preset}" presetClass="${def.cls}" presetSubtype="${sub}"`;
      const xml = `<p:par><p:cTn ${head} fill="hold" grpId="0" nodeType="${mode === 'click' ? 'clickEffect' : mode === 'with' ? 'withEffect' : 'afterEffect'}">${start(delay)}<p:childTnLst>${effectXml(el, def, target(el), nid)}</p:childTnLst></p:cTn></p:par>`;
      const last = flush[flush.length - 1];
      if (last && last.at === at) last.xml += xml; else flush.push({ at, xml });
      end = Math.max(end, when + animMs(el));
    }
    for (const g of flush) body += par(start(g.at), g.xml);
    // Pierwszy efekt „z/po poprzednim” rusza sam, razem ze slajdem.
    return par(step.auto ? '<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>' : start('indefinite'), body);
  });
  if (auto.length) steps.unshift(par('<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>', par(start(0), auto.map((el, i) =>
    `<p:par><p:cTn id="${nid()}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="${i ? 'withEffect' : 'afterEffect'}">${start(0)}<p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="${nid()}" dur="1" fill="hold"/>${target(el)}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`).join(''))));
  if (!steps.length && !media.length) return '';
  const seq = steps.length ? `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${steps.join('')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>` : '';
  const nodes = media.map((el) => { const k = el.av!.kind; return `<p:${k}><p:cMediaNode vol="${el.av!.mute ? '0' : '80000'}"${el.av!.mute ? ' mute="1"' : ''}><p:cTn id="${nid()}"${el.av!.loop ? ' repeatCount="indefinite"' : ''} fill="hold" display="0">${start('indefinite')}</p:cTn>${target(el)}</p:cMediaNode></p:${k}>`; }).join('');
  return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${seq}${nodes}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
}
/** Efekt PowerPointa -> nasz; nieznane efekty dostają najbliższy odpowiednik swojej grupy. */
export function animFromPreset(cls: string | null, preset: number, sub: number): { anim: AnimKind; dir?: AnimationDirection } | undefined {
  if (cls !== 'entr' && cls !== 'emph' && cls !== 'exit') return undefined;
  const def = ANIMS.find((a) => a.cls === cls && a.preset === preset);
  if (!def) return { anim: preset === 47 && cls === 'entr' ? 'float' : preset === 53 && cls === 'entr' ? 'zoom' : cls === 'entr' ? 'fade' : cls === 'exit' ? 'xFade' : 'pulse' };
  if (!def.dir) return { anim: def.id };
  const table = def.preset === 22 ? WIPE_SUB : SUB, dir = (Object.keys(table) as AnimationDirection[]).find((k) => table[k] === sub);
  return { anim: def.id, ...(dir && dir !== 'left' ? { dir } : {}) };
}

// ---------- ODP
/** Zachowanie efektu w ODF (SMIL); `id` to identyfikator obiektu. */
export function odpEffect(e: El, id: string): string {
  const s = (ms: number) => `${ms / 1000}s`, dur = s(animMs(e)), d = dirOf(e), out = animDef(e.anim)?.cls === 'exit';
  const tgt = `smil:targetElement="${id}"`;
  const filter = (a: string) => `<anim:transitionFilter smil:dur="${dur}" ${tgt} ${a}${out ? ' smil:mode="out"' : ''}/>`;
  const move = (attr: string, from: string, to: string) => { const [a, b] = out ? [to, from] : [from, to]; return `<anim:animate smil:dur="${dur}" smil:fill="hold" ${tgt} smil:attributeName="${attr}" smil:values="${a};${b}" smil:keyTimes="0;1" presentation:additive="base"/>`; };
  const turn = (by: number, ms: number, begin = 0) => `<anim:animateTransform smil:begin="${s(begin)}" smil:dur="${s(ms)}" smil:fill="hold" ${tgt} smil:by="${by}" svg:type="rotate"/>`;
  switch (e.anim) {
    case 'fade': case 'xFade': return filter('smil:type="fade" smil:subtype="crossfade"');
    case 'wipe': case 'xWipe': return filter(`smil:type="barWipe" smil:subtype="${d === 'top' || d === 'bottom' ? 'topToBottom' : 'leftToRight'}"${d === 'right' || d === 'bottom' ? ' smil:direction="reverse"' : ''}`);
    case 'split': return filter('smil:type="barnDoorWipe" smil:subtype="vertical"');
    case 'circle': return filter('smil:type="ellipseWipe" smil:subtype="horizontal"');
    case 'fly': case 'xFly': return move('x', d === 'left' ? '0-width/2' : d === 'right' ? '1+width/2' : 'x', 'x') + move('y', d === 'top' ? '0-height/2' : d === 'bottom' ? '1+height/2' : 'y', 'y');
    case 'float': return filter('smil:type="fade" smil:subtype="crossfade"') + move('y', 'y+.1', 'y');
    case 'zoom': case 'xZoom': return move('width', '0', 'width') + move('height', '0', 'height');
    case 'turn': return filter('smil:type="fade" smil:subtype="crossfade"') + move('width', '0', 'width') + move('height', '0', 'height') + move('rotate', '90', '0');
    case 'pulse': return `<anim:animateTransform smil:dur="${s(animMs(e) / 2)}" smil:autoReverse="true" smil:fill="hold" ${tgt} smil:by="0.05,0.05" svg:type="scale"/>`;
    case 'grow': return `<anim:animateTransform smil:dur="${dur}" smil:fill="hold" ${tgt} smil:by="0.5,0.5" svg:type="scale"/>`;
    case 'spin': return turn(360, animMs(e));
    case 'teeter': { const q = animMs(e) / 5; return [2, -4, 4, -4, 2].map((a, i) => turn(a, q, i * q)).join(''); }
    default: return '';
  }
}
export const odpAnim = (preset: string): AnimDef | undefined => ANIMS.find((a) => a.odp === preset)
  ?? (/^ooo-entrance-/.test(preset) ? byId.get(/appear$/.test(preset) ? 'appear' : /wipe$/.test(preset) ? 'wipe' : 'fade') : /^ooo-exit-/.test(preset) ? byId.get('xFade') : /^ooo-emphasis-/.test(preset) ? byId.get('pulse') : undefined);
