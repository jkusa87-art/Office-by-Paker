// Pola do uzupełnienia w dokumencie: tekst w nawiasach kwadratowych zaczynający się od „wpisz”, np. [wpisz: imię i nazwisko].
import { T } from '../i18n';
import { askUntilNext, speak, norm, parseSpokenDate, splitNext, stopListening, stopSpeaking, speechInSupported } from '../speech';
import { Extension, type Editor } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { TableMap } from '@tiptap/pm/tables';
import type { Mark, Node as PMNode } from '@tiptap/pm/model';

const fieldOrdinals = 'pierwsze drugie trzecie czwarte piate szoste siodme osme dziewiate dziesiate jedenaste dwunaste trzynaste czternaste pietnaste szesnaste siedemnaste osiemnaste dziewietnaste dwudzieste'.split(' ');
const digitWords = ['zero', 'jeden', 'dwa', 'trzy', 'cztery', 'piec', 'szesc', 'siedem', 'osiem', 'dziewiec'];
function spokenDigits(text: string): string | null {
  if (!text || /[^\p{L}\d\s]/u.test(text)) return null;
  let digits = '';
  for (const token of norm(text).split(' ')) {
    if (/^\d+$/.test(token)) digits += token;
    else {
      const digit = digitWords.indexOf(token);
      if (digit < 0) return null;
      digits += digit;
    }
  }
  return digits;
}

const hundreds = 'sto dwiescie trzysta czterysta piecset szescset siedemset osiemset dziewiecset'.split(' ');
const tens = 'dwadziescia trzydziesci czterdziesci piecdziesiat szescdziesiat siedemdziesiat osiemdziesiat dziewiecdziesiat'.split(' ');
const teens = 'dziesiec jedenascie dwanascie trzynascie czternascie pietnascie szesnascie siedemnascie osiemnascie dziewietnascie'.split(' ');

function amountGroup(words: string[]): number | null {
  if (words.length === 1 && /^[1-9]\d{0,2}$/.test(words[0])) return Number(words[0]);
  let pos = 0, sum = 0;
  const h = hundreds.indexOf(words[pos]);
  if (h >= 0) { sum = (h + 1) * 100; pos++; }
  const teen = teens.indexOf(words[pos]);
  if (teen >= 0) { sum += 10 + teen; pos++; }
  else {
    const t = tens.indexOf(words[pos]);
    if (t >= 0) { sum += (t + 2) * 10; pos++; }
    const unit = digitWords.indexOf(words[pos]);
    if (unit > 0) { sum += unit; pos++; }
  }
  return pos === words.length && sum ? sum : null;
}

// Liczebniki dotyczą kwot, roczników i przebiegu. W numerach kont nie sumujemy grup cyfr.
function amountDigits(text: string): string | null {
  text = text.trim().replace(/\b(tys|mln)\.?(?=\s|$)/gi, (_, unit: string) => unit.toLowerCase() === 'tys' ? 'tysięcy' : 'milionów');
  const half = /^(pol|poltora) (tysiaca|miliona)$/.exec(norm(text));
  if (half && /^[\p{L}\s]+$/u.test(text)) return String((half[1] === 'pol' ? 5 : 15) * (half[2] === 'tysiaca' ? 100 : 100000));
  // Shift decimal digits as text. Never round a fractional remainder.
  const scaled = /^(\d+)[,.](\d+)\s*(tysi(?:ąc|ące|ęcy|ac|ace|ecy)|milion(?:y|ów|ow)?)$/i.exec(text);
  if (scaled) {
    const places = scaled[3].toLowerCase().startsWith('t') ? 3 : 6;
    if (scaled[2].length > places) return null;
    return (scaled[1] + scaled[2].padEnd(places, '0')).replace(/^0+(?=\d)/, '');
  }
  const digits = spokenDigits(text);
  if (digits !== null) return digits;
  if (!/^[\p{L}\d\s]+$/u.test(text)) return null;
  const words = norm(text).split(' ');
  let start = 0, total = 0, previous = Infinity;
  for (let i = 0; i < words.length; i++) {
    const word = words[i];
    const scale = /^milion(y|ow)?$/.test(word) ? 1000000 : /^tysi(ac|ace|ecy)$/.test(word) ? 1000 : 0;
    if (!scale) continue;
    if (scale >= previous) return null;
    const count = i === 0 && (word === 'tysiac' || word === 'milion') ? 1 : amountGroup(words.slice(start, i));
    if (!count) return null;
    total += count * scale;
    previous = scale;
    start = i + 1;
  }
  const rest = start === words.length ? 0 : amountGroup(words.slice(start));
  return rest === null ? null : String(total + rest);
}

// Expand explicit repetitions only in identifiers, never in amounts or measurements.
function expandRepeatedDigits(text: string) {
  return text.replace(/(^|\s)(dwa|trzy|cztery|pięć|piec|sześć|szesc|siedem|osiem|dziewięć|dziewiec|[2-9])\s+razy\s+(zero|jeden|dwa|trzy|cztery|pięć|piec|sześć|szesc|siedem|osiem|dziewięć|dziewiec|\d)(?=\s|$)/gi,
    (match, space, count, digit) => {
      const value = spokenDigits(digit);
      return value ? space + value.repeat(Number(spokenDigits(count))) : match;
    });
}

function identifierDigits(text: string) {
  return spokenDigits(expandRepeatedDigits(text));
}

const phoneLabel = /^(?:numer telefonu|telefon(?: komórkowy| kontaktowy)?|tel\.?)(?:\s*:\s*|\s+)/i;
const mailLabel = /^(?:adres\s+)?(?:e[ -]?mail|mejl)(?:\s*:\s*|\s+)/i;

/** Rozpoznaj tylko kompletny kontakt. Nie łącz dowolnych słów z sąsiednich pól. */
function contactValue(text: string, phone: boolean, mail: boolean): string | null {
  if (mail && (text.includes('@') || /\bmalp(?:a|ka)\b/.test(norm(text)))) {
    const symbols: Record<string, string> = { malpa: '@', malpka: '@', kropka: '.', myslnik: '-', minus: '-', podkreslenie: '_', dolny_myslnik: '_', dolna_kreska: '_', plus: '+' };
    const address = text.replace(mailLabel, '')
      .replace(/\bkropka\s+pe\s+el$/i, '.pl')
      .replace(/(^|\s)(małpka|malpka|małpa|malpa|kropka|dolny\s+my[sś]lnik|dolna\s+kreska|my[sś]lnik|minus|podkre[sś]lenie|plus)(?=\s|$)/gi,
        (_, _space, name: string) => symbols[norm(name).replace(' ', '_')])
      .replace(/\s*([@._+-])\s*/g, '$1');
    const [local, domain, extra] = address.split('@');
    if (extra !== undefined || !local || !domain || !domain.includes('.')) return null;
    if (!/^[a-z0-9_+-]+(?:\.[a-z0-9_+-]+)*$/i.test(local)) return null;
    if (!domain.split('.').every(part => /^[a-z0-9](?:[a-z0-9-]*[a-z0-9])?$/i.test(part))) return null;
    return local + '@' + domain.toLowerCase();
  }
  if (phone) {
    const number = text.replace(phoneLabel, '');
    const prefix = /^(?:plus\s+|\+\s*)/i;
    const body = number.replace(prefix, '').replace(/^\((\d{2,4})\)\s*/, '$1 ')
      .replace(/(\d)\s*[-–‑]\s*(?=\d)/g, '$1 ');
    // Only explicit pauses distinguish a spoken group from consecutive digits.
    const groups = body.split(/\s*[,;]\s*/);
    const digits = groups.length === 1 ? identifierDigits(body) : groups.map(group =>
      identifierDigits(group) ?? (group && /^[\p{L}\s]+$/u.test(group) ? amountGroup(norm(group).split(' ')) : null)
    ).reduce<string | null>((all, part) => all === null || !part ? null : all + part, '');
    if (digits && digits.length <= 15 && (groups.length === 1 || digits.length >= 7)) return (prefix.test(number) ? '+' : '') + digits;
  }
  return null;
}

export function senderLine(line: string): string {
  const label = (phoneLabel.exec(line) ?? mailLabel.exec(line))?.[0].replace(/[:\s]+$/, '') ?? '';
  const phone = phoneLabel.test(line);
  const value = contactValue(line.trim().replace(/[.!?]$/, ''), phone, !phone);
  return value ? (label ? label + ': ' : '') + value : line;
}

// Advisory, local-only checks: a valid checksum is not proof of identity or account existence.
function peselWarning(digits:string):string {
  if(!/^\d{11}$/.test(digits))return 'PESEL powinien mieć 11 cyfr.';
  const sum=[1,3,7,9,1,3,7,9,1,3].reduce((n,w,i)=>n+w*Number(digits[i]),0);
  if((10-sum%10)%10!==Number(digits[10]))return 'Sprawdź cyfrę kontrolną PESEL.';
  const encoded=Number(digits.slice(2,4)),month=encoded%20;
  const centuries:Record<number,number>={0:1900,1:2000,2:2100,3:2200,4:1800};
  const century=centuries[Math.floor(encoded/20)],year=century+Number(digits.slice(0,2)),day=Number(digits.slice(4,6));
  const date=new Date(Date.UTC(year,month-1,day));
  if(!century||month<1||month>12||day<1||date.getUTCFullYear()!==year||date.getUTCMonth()!==month-1||date.getUTCDate()!==day)
    return 'Sprawdź datę zakodowaną w PESEL.';
  return '';
}
function nipWarning(digits:string):string {
  if(!/^\d{10}$/.test(digits))return 'NIP powinien mieć 10 cyfr.';
  const sum=[6,5,7,2,3,4,5,6,7].reduce((n,w,i)=>n+w*Number(digits[i]),0);
  return digits.startsWith('000')||sum%11!==Number(digits[9])?'Sprawdź cyfrę kontrolną NIP.':'';
}
function polishAccountWarning(raw:string):string {
  const clean=raw.replace(/\s/g,'').replace(/^PL/i,'');
  if(!/^\d{26}$/.test(clean))return 'Sprawdź numer rachunku. Dla polskiego konta oczekuję 26 cyfr.';
  const rearranged=clean.slice(2)+'2521'+clean.slice(0,2);
  let remainder=0;
  for(const digit of rearranged)remainder=(remainder*10+Number(digit))%97;
  return remainder!==1?'Sprawdź liczbę kontrolną polskiego rachunku.':'';
}
export function identifierWarning(label: string, value: string): string {
  const name = norm(label);
  if (!value.trim()) return '';
  const raw = value.trim();
  if (name === 'vin' && !/^[A-HJ-NPR-Z0-9]{17}$/i.test(raw)) return 'Sprawdź VIN. Oczekuję 17 znaków bez liter I, O i Q.';
  if (name === 'seria i numer' && !/^[a-z]{3}\s?\d{6}$/i.test(raw)) return 'Sprawdź serię i numer dowodu.';
  if (name === 'kod pocztowy' && !/^\d\d-?\d{3}$/.test(raw)) return 'Sprawdź kod pocztowy. Oczekuję pięciu cyfr.';
  if (name === 'dzien' && !/^(?:0?[1-9]|[12]\d|3[01])$/.test(raw)) return 'Sprawdź dzień miesiąca.';
  if (/^numer (konta|rachunku)$/.test(name) && /^(?:pl|pe el|\d)/i.test(raw)) return polishAccountWarning(raw);
  const digits = value.trim().replace(/(\d)[-– ](?=\d)/g, '$1');
  if (name === 'pesel') return peselWarning(digits);
  if (name === 'nip') return nipWarning(digits);
  if (name === 'nip lub pesel') {
    if(!/^\d{10,11}$/.test(digits))return 'Podaj 10 cyfr NIP albo 11 cyfr PESEL.';
    return digits.length===10?nipWarning(digits):peselWarning(digits);
  }
  return '';
}

// A complete transcription can be normalized even if the checksum is wrong.
 // Checksum/date warnings are advisory, not a reason to discard recognized digits.
function completeIdentifier(name:string,digits:string):boolean {
  if(name==='pesel')return /^\d{11}$/.test(digits);
  if(name==='nip')return /^\d{10}$/.test(digits);
  if(name==='nip lub pesel')return /^\d{10,11}$/.test(digits);
  if(/^numer (konta|rachunku)$/.test(name))return /^\d{26}$/.test(digits);
  return false;
}

/** Nie zgaduj cyfr ani nie zaokrąglaj kwot, gdy rozpoznano tylko część wypowiedzi. */
export function spokenField(label: string, value: string): string {
  const name = norm(label);
  const text = value.trim().replace(/[.!?]$/, '');
  // Nie dopisuj domyślnie przyszłego roku do dat decyzji, zakupu lub zawarcia umowy.
  if (/^data(?: |$)/.test(name) && /\b(?:\d{4}|dwa tysiace|dwutysiecznego|dwutysieczny|dzis|dzisiaj|dzisiejsza|obecna|aktualna|jutro|pojutrze|wczoraj|przedwczoraj|za|temu|roku|miesiaca|kwartalu|ostatnia?|zeszl[ya]|minion[ya]|najblizsz[ya])\b/.test(norm(text))) {
    const date = parseSpokenDate(text);
    if (date) return date.split('-').reverse().join('.');
  }
  if (name === 'seria i numer') {
    const raw = text.replace(/^(?:seria i numer(?: dowodu(?: osobistego)?)?|dow[oó]d osobisty|numer dowodu(?: osobistego)?)(?:\s*:\s*|\s+)/i, '');
    const id = /^([a-z]\s*[a-z]\s*[a-z])[\s-]*(.+)$/i.exec(raw);
    const digits = id && identifierDigits(id[2]);
    return id && digits?.length === 6 ? id[1].replace(/\s/g,'').toUpperCase() + digits : value;
  }
  if (name === 'dzien') {
    if (!/^[\p{L}\d\s]+$/u.test(text)) return value;
    const ordinal = norm(text).replace(/\s+dnia(?: miesiaca)?$/, '');
    const units = 'pierwszego drugiego trzeciego czwartego piatego szostego siodmego osmego dziewiatego dziesiatego jedenastego dwunastego trzynastego czternastego pietnastego szesnastego siedemnastego osiemnastego dziewietnastego'.split(' ');
    const day = /^(dwudziestego|trzydziestego)(?: (\w+))?$/.exec(ordinal);
    if (day) {
      const unit = day[2] ? units.indexOf(day[2]) + 1 : 0;
      const result = (day[1] === 'dwudziestego' ? 20 : 30) + unit;
      return (day[2] && (!unit || unit > 9)) || result > 31 ? value : String(result);
    }
    const result = units.indexOf(ordinal) + 1 || Number(amountDigits(ordinal));
    return result >= 1 && result <= 31 ? String(result) : value;
  }
  if (name === 'liczba' || name === '7 14') {
    const days = amountDigits(text.replace(/\s+(?:dni|dzień)$/i,''));
    return days && (name !== '7 14' || /^(7|14)$/.test(days)) ? days : value;
  }
  if (/^m[²2]$/i.test(label.trim())) {
    const area = text.replace(/^(?:powierzchnia lokalu|powierzchnia)\s*:?\s+/i, '').replace(/\s*(?:m[²2]|metr(?:y|ów|a)? kwadratow(?:y|e|ych|ego))$/i,'');
    const half = /^(.+)\s+i\s+p[oó][łl]$/i.exec(area);
    if (half) {
      const whole = amountDigits(half[1]);
      return whole ? whole + ',5' : value;
    }
    const parts = area.split(/\s*(?:przecinek|[,.])\s*/i);
    const whole = amountDigits(parts[0]), fraction = parts.length === 2 ? amountDigits(parts[1]) : null;
    if (whole && parts.length === 1) return whole;
    return whole && fraction ? whole + ',' + fraction : value;
  }
  if (name === 'adres' || name === 'adres lokalu' || name === 'kod pocztowy') {
    const separated = text.replace(/(^|\s)kod pocztowy(?:\s*:\s*|\s+)((?:[\p{L}\d]+\s+){1,2})(?:my[sś]lnik|minus|kreska)\s+((?:(?:zero|jeden|dwa|trzy|cztery|pięć|piec|sześć|szesc|siedem|osiem|dziewięć|dziewiec|\d+)(?![\p{L}\d])\s*)+)/iu,
      (all,space,left,right) => {
        const prefix = spokenDigits(left.trim()), suffix = spokenDigits(right.trim());
        return prefix?.length === 2 && suffix?.length === 3
          ? space + prefix + '-' + suffix + right.slice(right.trimEnd().length) : all;
      });
    if (separated !== text && (name !== 'kod pocztowy' || /^\d{2}-\d{3}$/.test(separated))) return separated;
    const spoken = text.replace(/(^|\s)kod pocztowy\s+((?:(?:zero|jeden|dwa|trzy|cztery|pięć|sześć|siedem|osiem|dziewięć|\d+)(?:\s+|$)){1,5})/i,
      (all,space,words) => {
        const digits = spokenDigits(words.trim());
        return digits?.length === 5 ? space + digits.slice(0,2) + '-' + digits.slice(2) + (/\s$/.test(words) ? ' ' : '') : all;
      });
    if (spoken !== text && name !== 'kod pocztowy') return spoken;
    if (name === 'kod pocztowy' && /^\d\d-\d{3}$/.test(spoken)) return spoken;
    const postal = text.replace(/(?:^|\s)kod pocztowy\s+(\d{2})[\s-]?(\d{3})(?=\s|$)/i, ' $1-$2').trim();
    if (postal !== text) return postal;
    if (name === 'kod pocztowy') {
      const raw = text.replace(/^kod pocztowy\s+/i, '');
      const halves = raw.split(/\s+(?:my[sś]lnik|minus|kreska)\s+/i);
      if (halves.length > 1) {
        const [left, right] = halves.map(identifierDigits);
        return halves.length === 2 && left?.length === 2 && right?.length === 3 ? left + '-' + right : value;
      }
      const code = identifierDigits(raw);
      if (code?.length === 5) return code.slice(0, 2) + '-' + code.slice(2);
    }
  }
  if (/^numer (konta|rachunku)$/.test(name)) {
    const raw = text.replace(/^(?:numer (?:konta|rachunku)(?: bankowego)?|iban)(?:\s*:\s*|\s+)/i,'');
    const prefix = /^(?:pl|pe el)(?=\s|\d)\s*/i.exec(raw);
    if (raw !== text || prefix) {
      const digits = identifierDigits(raw.slice(prefix?.[0].length ?? 0));
      return digits?.length === 26 ? (prefix ? 'PL' : '') + digits : value;
    }
  }
  if (name === 'numer rejestracyjny') {
    const raw = text.replace(/^(?:numer|nr\.?) rejestracyjny(?:\s*:\s*|\s+)/i,'');
    const plate = expandRepeatedDigits(raw).split(/\s+/).map(s => spokenDigits(s) ?? s).join('');
    if (/^[A-Za-z]{2,3}(?=[A-Za-z0-9]*\d)[A-Za-z0-9]{4,5}$/.test(plate)) return plate.toUpperCase();
  }
  if (name === 'vin') {
    // Join dictated groups only for complete VINs. Never guess O/0 or I/1.
    const raw = text.replace(/^(?:numer\s+)?vin(?:\s*:\s*|\s+)/i,'');
    const vin = expandRepeatedDigits(raw).split(/\s+/).map(part => spokenDigits(part) ?? part).join('');
    return /^[A-HJ-NPR-Z0-9]{17}$/i.test(vin) ? vin.toUpperCase() : value;
  }
  if (name === 'przebieg w km') {
    const distance = text.replace(/^przebieg(?: wynosi)?\s*:?\s+/i, '').replace(/\s*(?:km|kilometr(?:y|ów)?)$/i, '');
    return amountDigits(distance) ?? value;
  }
  if (name === 'rok' || name === 'rok produkcji') {
    const raw = text.replace(/^(?:rok produkcji|rocznik)\s*:?\s+/i, '').replace(/\s+(?:rok|roku|r)$/i, '');
    const year = amountDigits(raw);
    if (!year && /^(?:dwa tysiace|dwutysieczn)/.test(norm(raw)) && /^[\p{L}\s]+$/u.test(raw)) {
      const date = parseSpokenDate('1 stycznia ' + raw);
      if (date) return date.slice(0,4);
    }
    return year && /^[12]\d{3}$/.test(year) ? year : value;
  }
  const phone = /^(tel|telefon|telefon komorkowy|telefon kontaktowy|numer telefonu|telefon e mail)$/.test(name);
  const mail = /^(?:adres )?e ?mail$/.test(name) || name === 'telefon e mail';
  if (phone || mail) return contactValue(text, phone, mail) ?? value;
  if (/^(pesel|nip|nip lub pesel|numer konta|numer rachunku)$/.test(name)) {
    const grouped = text.replace(/(\d)[-–](?=\d)/g, '$1');
    const prefix = /^(?:numer\s+)?(nip|pesel)(?:\s*:\s*|\s+)/i.exec(grouped);
    if (prefix) {
      const kind = prefix[1].toLowerCase();
      if (name !== kind && name !== 'nip lub pesel') return value;
      const number = identifierDigits(grouped.slice(prefix[0].length));
      return number && completeIdentifier(kind, number) ? number : value;
    }
    const digits = identifierDigits(grouped);
    if (/\brazy\b/i.test(text) && (!digits || !completeIdentifier(name, digits))) return value;
    if (grouped !== text && (!digits || !completeIdentifier(name, digits) || name.startsWith('numer '))) return value;
    return digits ?? value;
  }
  if (/^(?:kwota|cena)(?: brutto netto| brutto| netto)?$/.test(name)) {
    const money = text.replace(/^(?:kwota|cena)(?: wynosi)?\s*:?\s+/i, '')
      .replace(/^(?:PLN|zł)\s+/i, '')
      .replace(/(?:PLN|z[lł](?:otych|oty|ote|otego)?)(?=\s|\d|,|$)/gi, 'zł')
      .replace(/(\d)[\u00a0\u202f](?=\d)/g, '$1 ');
    const hundredths = /^(.+?)(?:\s*zł)?\s+(?:i\s+)?(\d{1,2})\s*\/\s*100(?:\s*zł)?$/i.exec(money);
    if (hundredths) {
      const whole = amountDigits(hundredths[1]);
      return whole ? whole + ',' + hundredths[2].padStart(2,'0') : value;
    }
    const half = /^(.+)\s+i\s+p[oó][łl](?:\s+zł)?$/i.exec(money);
    if (half) {
      const whole = amountDigits(half[1]);
      return whole ? whole + ',50' : value;
    }
    const small = /^(.+?)\s*(?:gr|grosz|grosze|groszy)$/i.exec(money);
    if (small) {
      const cents = amountDigits(small[1]);
      if (cents && cents.length <= 2) return '0,' + cents.padStart(2,'0');
    }
    const units = /^(.+?)\s*zł(?:\s*,?\s*(?:i\s+)?(.+?)(?:\s*(?:gr|grosz|grosze|groszy))?)?$/i.exec(money);
    if (units?.[2]) {
      const whole = amountDigits(units[1]), cents = amountDigits(units[2]);
      return whole && cents && cents.length <= 2 ? whole + ',' + cents.padStart(2, '0') : value;
    }
    const raw = (units?.[1] ?? money).trim();
    const whole = amountDigits(raw);
    if (whole) return whole;
    const decimal = /^(.+?)\s*(?:przecinek|[,.])\s*(.+)$/i.exec(raw);
    if (decimal) {
      const integer = amountDigits(decimal[1]), fraction = amountDigits(decimal[2]);
      if (integer && fraction && fraction.length <= 2) return integer + ',' + fraction.padEnd(2,'0');
    }
  }
  return value;
}

export const FIELD_RE = /\[wpisz(?=[:\s\]–—-])[^\[\]\r\n]{0,80}\]/gi;
interface Hit { from: number; to: number }

export function findFields(doc: PMNode): Hit[] {
  const hits: Hit[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    // Word and Writer may split a placeholder across runs with different formatting.
    // Keep offsets aligned with ProseMirror and never match across an inline object.
    let text = '';
    node.forEach(child => {
      // Deleted revisions remain in the document but cannot be editable
      // placeholders. Preserve positions and block matches across them.
      const current = child.isText && !child.marks.some(m=>m.type.name==='deletion');
      text += current ? child.text ?? '' : '\n'.repeat(child.nodeSize);
    });
    FIELD_RE.lastIndex = 0;
    for (let m = FIELD_RE.exec(text); m; m = FIELD_RE.exec(text)) {
      const from = pos + 1 + m.index;
      hits.push({ from, to: from + m[0].length });
    }
    return false;
  });
  return hits;
}

// Selection changes do not change field ranges in an immutable ProseMirror document.
const pk = new PluginKey<DecorationSet>('formfields');
function decorate(doc: PMNode) {
  return DecorationSet.create(doc, findFields(doc).map(h => Decoration.inline(h.from, h.to, { class: 'form-field' })));
}
export const FormFields = Extension.create({
  name: 'formFields',
  addProseMirrorPlugins() {
    return [new Plugin({
      key: pk,
      state: {
        init: (_, state) => decorate(state.doc),
        apply: (tr, previous) => tr.docChanged ? decorate(tr.doc) : previous,
      },
      props: { decorations: state => pk.getState(state) },
    })];
  },
  addKeyboardShortcuts() { return { F4: () => nextField(this.editor)>0, 'Shift-F4': () => nextField(this.editor,true)>0 }; },
});

/** Append at the document boundary, independently of any existing selection or unfinished form. */
export function appendTemplate(editor: Editor, html: string): Hit[] | null {
  if (editor.isDestroyed || !editor.isEditable) return null;
  const start = editor.isEmpty ? 0 : editor.state.doc.content.size;
  const inserted = start ? editor.commands.insertContentAt(start, html) : editor.commands.setContent(html);
  if (!inserted) return null;
  const hits = findFields(editor.state.doc).filter(hit => hit.from >= start);
  if (hits.length) selectFieldRange(editor, hits[0]);
  return hits;
}

function selectFieldRange(editor: Editor, h: Hit) {
  editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, h.from, h.to)).scrollIntoView());
  editor.view.focus();
}

/** Zaznacza następne pole za kursorem (po ostatnim wraca do pierwszego). Zwraca liczbę pól w dokumencie. */
export function nextField(editor: Editor, backwards = false): number {
  if(editor.isDestroyed)return 0;
  const hits = findFields(editor.state.doc);
  if (!hits.length) return 0;
  const {from,to,empty}=editor.state.selection;
  // A caret already within a placeholder should select that placeholder,
  // not jump to the next/previous one as if it had already been selected.
  const current=empty?hits.find(h=>h.from<from&&from<h.to):undefined;
  const h = current ?? (backwards
    ? [...hits].reverse().find(x=>x.to<=from) ?? hits[hits.length-1]
    : hits.find((x) => x.from >= to) ?? hits[0]);
  selectFieldRange(editor, h);
  return hits.length;
}

/** Keep the first run's appearance and whole-field annotations; an
 * annotation covering only a fragment of a placeholder has no automatic
 * equivalent in the replacement and must not silently disappear. */
export function fieldReplacementMarks(doc:PMNode,hit:Hit):readonly Mark[]|null {
  const identity=(mark:Mark)=>['bookmark','comment','insertion'].includes(mark.type.name);
  let first:readonly Mark[]|undefined, valid=true;
  doc.nodesBetween(hit.from,hit.to,node=>{
    if(!node.isInline)return true;
    if(!node.isText||node.marks.some(m=>m.type.name==='deletion')){valid=false;return false;}
    if(!first){first=node.marks;return false;}
    const remembered=first.filter(identity),current=node.marks.filter(identity);
    if(remembered.length!==current.length||remembered.some(m=>!current.some(c=>m.eq(c))))valid=false;
    return false;
  });
  return valid&&first?first:null;
}

/** Okno „Wypełnij pola”: lista wszystkich pól z miejscem na wpisanie; zatwierdzenie podmienia je w dokumencie. */
export function fillFieldsDialog(root: HTMLElement, editor: Editor, toast: (r: HTMLElement, t: string) => void, voice = false, hits = findFields(editor.state.doc)) {
  if (!hits.length) { toast(root, 'Brak pól do uzupełnienia.'); return; }
  const doc = editor.state.doc;
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const rows = hits.map((h, i) => {
    const label = doc.textBetween(h.from, h.to).replace(/^\[wpisz:?\s*/i, '').replace(/\]$/, '') || 'wartość';
    const pos = doc.resolve(h.from);
    let heading = '';
    for (let depth = pos.depth; depth > 0; depth--) {
      if (pos.node(depth).type.name !== 'tableRow') continue;
      // Child indices don't represent visual table columns when a cell
      // spans multiple columns or rows. Resolve both cells on the table grid.
      const table=pos.node(depth-1);
      try {
        const map=TableMap.get(table);
        const cell=pos.before(depth+1)-pos.start(depth-1);
        const column=map.findCell(cell).left;
        const header=table.nodeAt(map.map[column]);
        if (header?.type.name === 'tableHeader') heading = header.textContent.trim();
      } catch {
        // An incomplete/imported table must not block filling its fields.
      }
      break;
    }
    const prompt = heading ? heading + ' — ' + label : label;
    const shown = heading ? T(heading) + ' — ' + T(label) : T(label);
    const ctx = heading ? '' : doc.textBetween(Math.max(0, h.from - 28), h.from, ' ', ' ').trim();
    return `<label>${esc(shown)}<small>${ctx ? '…' + esc(ctx) : ''}</small><input data-i="${i}" data-prompt="${esc(prompt)}" data-label="${esc(label)}" placeholder="${esc(T(label))}"></label>`;
  }).join('');
  bg.innerHTML = `<form class="modal wide fillfields" role="dialog" aria-modal="true" aria-label="Wypełnij pola"><h3>Wypełnij pola (${hits.length})</h3><div class="ff-list">${rows}</div><p class="wiz-note">Pole zostawione puste pozostanie w dokumencie do późniejszego uzupełnienia.</p><div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><span class="spacer"></span><button class="btn primary">Wstaw do dokumentu</button></div></form>`;
  root.appendChild(bg);
  const inputs = Array.from(bg.querySelectorAll<HTMLInputElement>('input'));
  const note = bg.querySelector<HTMLElement>('.wiz-note')!;
  const hint = note.textContent! + (speechInSupported() ? ' Alt+M uruchamia lub zatrzymuje dyktowanie pól.' : '');
  note.textContent = hint;
  let index = 0, session = 0, listening = false, correcting = false, composing = false;
  const describeField = (field: HTMLInputElement, n: number) =>
    'Pole ' + (n + 1) + '. ' + (field.dataset.prompt || field.dataset.label) + '. ' + (field.value.trim() || 'Puste.');
  async function checkNumber(field: HTMLInputElement, n: number) {
    const warning = identifierWarning(field.dataset.label!, field.value);
    if (warning) await speak('Sprawdź pole numer ' + (n + 1) + '. ' + warning);
  }
  const summary = 'Powiedz odczytaj pola, odczytaj puste pola, uzupełnij puste pole, odczytaj pole numer dwa, popraw pole numer dwa, wyczyść pole numer dwa, wstecz, wstaw pola albo zatrzymaj.';
  const drafts = new Map<number, string[]>();
  function stop() {
    if (!listening) return;
    session++; listening = false;
    stopListening(); stopSpeaking(); note.textContent = hint;
  }
  let closed=false;
  const close = (restore=true) => {
    if(closed)return;closed=true;
    stop(); editor.off('destroy', destroy); window.removeEventListener('paker:leave',leave); bg.remove();
    if (restore&&!editor.isDestroyed) editor.commands.focus();
  };
  const destroy=()=>close(false),leave=()=>close(false);
  editor.once('destroy', destroy);
  window.addEventListener('paker:leave',leave,{once:true});
  const history: { field: HTMLInputElement; before: string; after: string }[] = [];
  function updateField(field: HTMLInputElement, after: string) {
    if (field.value === after) return;
    history.push({field, before: field.value, after});
    field.value = after;
  }
  async function dictateFields() {
    if (!speechInSupported() || listening) return;
    listening = true;
    const token = ++session;
    const alive = () => token === session && bg.isConnected && !editor.isDestroyed;
    try {
      while (alive()) {
        const input = inputs[index];
        input?.focus();
        const draft = drafts.get(index) ?? [];
        drafts.set(index, draft);
        const prompt = input
          ? 'Pole ' + (index + 1) + ' z ' + inputs.length + '. ' + (input.dataset.prompt || input.dataset.label) + '. Powiedz wartość i dalej lub pomiń.'
          : summary;
        let cmd = '', raw = '';
        const parts = await askUntilNext(prompt, {
          alive, draft, status: text => { if (alive()) note.textContent = text; },
          onSilence: () => { cmd = 'zatrzymaj'; },
          interrupt: said => {
            raw = splitNext(said).text;
            const ordinal = /^(odczytaj|popraw|zmień|zmien|wyczyść|wyczysc)\s+(\S+)\s+pole(?=\s|[.!?]?$)/i.exec(raw);
            if (ordinal) {
              const number = fieldOrdinals.indexOf(norm(ordinal[2])) + 1;
              if (number) raw = ordinal[1] + ' pole ' + number + raw.slice(ordinal[0].length);
            }
            const word = norm(raw);
            if (input && !/^(odczytaj|popraw|zmien|wyczysc) pole /.test(word) && !/^(cofnij zmiane|odczytaj odpowiedz|odczytaj pola|odczytaj dane|odczytaj puste pola|wstecz|powtorz pytanie|pomin|zatrzymaj|anuluj|cofnij fragment)$/.test(word)) return false;
            cmd = word; return true;
          },
        });
        if (!alive() || cmd === 'zatrzymaj' || cmd === 'anuluj') return;
        if (cmd === 'cofnij zmiane') {
          const last = history.pop();
          if (last && last.field.value === last.after) {
            last.field.value = last.before;
            await speak('Cofnięto zmianę pola numer ' + (inputs.indexOf(last.field) + 1));
          } else await speak('Brak zmiany do cofnięcia.');
          continue;
        }
        if (cmd === 'wstecz') { correcting = false; index = Math.max(0, index - 1); continue; }
        if (cmd === 'powtorz pytanie') continue;
        if (cmd === 'cofnij fragment') { draft.pop(); continue; }
        if (cmd === 'odczytaj odpowiedz' && input) {
          await speak(draft.join(' ') || input.value.trim() || 'Brak bieżącej odpowiedzi.');
          continue;
        }
        if (cmd === 'odczytaj pola' || cmd === 'odczytaj dane' || cmd === 'odczytaj puste pola') {
          let count = 0;
          for (const [n, field] of inputs.entries()) {
            if (!alive()) return;
            if (cmd === 'odczytaj puste pola' && field.value.trim()) continue;
            await speak(describeField(field, n));
            count++;
          }
          if (!count && alive()) await speak('Wszystkie pola są wypełnione.');
          continue;
        }
        if (!input || /^(odczytaj|popraw|zmien|wyczysc) pole /.test(cmd)) {
          if (!input && (cmd === 'uzupelnij puste pole' || cmd === 'pierwsze puste pole')) {
            const empty = inputs.findIndex(field => !field.value.trim());
            if (empty < 0) await speak('Wszystkie pola są wypełnione.');
            else { index = empty; correcting = true; }
            continue;
          }
          if (cmd === 'wstaw pola' || cmd === 'wstaw do dokumentu') { submit(); return; }
          const change = /^(odczytaj|popraw|zmień|zmien|wyczyść|wyczysc)\s+pole\s+(?:(?:numer|nr\.?)\s+)?(.+?)(?:\s+na\s+(.+))?$/i.exec(raw);
          if (!change) { await speak('Nie rozpoznano polecenia.'); continue; }
          const number = amountDigits(change[2].replace(/[.,!?]$/, ''));
          let target = Number(number) - 1;
          if (!number) {
            const key = norm(change[2]);
            const candidates = inputs.filter(field => {
              const label = norm(field.dataset.label!);
              return key === label || key === norm(field.dataset.prompt || '') ||
                (field.dataset.label === 'm²' && key === 'powierzchnia');
            });
            if (candidates.length > 1) {
              await speak('Kilka pól ma tę nazwę. Podaj numer pola: ' + candidates.map(field => inputs.indexOf(field)+1).join(', '));
              continue;
            }
            if (candidates.length === 1) target = inputs.indexOf(candidates[0]);
          }
          const field = inputs[target];
          if (!field) { await speak('Podaj numer pola od jeden do ' + inputs.length + '.'); continue; }
          if (norm(change[1]) === 'odczytaj') {
            if (change[3]) { await speak('Podaj tylko numer pola.'); continue; }
            await speak(describeField(field, target));
            continue;
          }
          if (input && !change[3] && norm(change[1]) !== 'wyczysc') {
            await speak('Powiedz na przykład zmień pole numer jeden na Kraków.');
            continue;
          }
          if (norm(change[1]) === 'wyczysc') {
            if (change[3]) { await speak('Aby skasować odpowiedź, podaj tylko numer pola.'); continue; }
            updateField(field, '');
          } else if (change[3]) {
            updateField(field, spokenField(field.dataset.label!, change[3]));
          } else {
            index = target;
            correcting = true;
            continue;
          }
          drafts.delete(target);
          await speak('Zaktualizowano pole numer ' + (target + 1) + '.');
          if (alive()) await checkNumber(field, target);
          continue;
        }
        if (parts.length) {
          updateField(input, spokenField(input.dataset.label!, parts.join(' ')));
          await checkNumber(input, index);
          if (!alive()) return;
        }
        drafts.delete(index);
        index = correcting ? inputs.length : index + 1;
        correcting = false;
      }
    } catch (e) { if (alive()) toast(root, (e as Error).message); }
    finally { if (token === session) stop(); }
  }
  bg.addEventListener('compositionstart',()=>{composing=true;stop();});
  bg.addEventListener('compositionend',()=>{composing=false;});
  bg.addEventListener('keydown', e => {
    // Enter/Escape and navigation keys during IME composition belong to
    // the input method, not to the document/dialog shortcut handlers.
    if(composing||e.isComposing||e.keyCode===229){e.stopPropagation();return;}
    if (e.altKey && e.code === 'KeyM') {
      e.preventDefault(); e.stopPropagation();
      if (e.repeat) return;
      if (listening) stop();
      else {
        if (index < inputs.length) selectField(e);
        void dictateFields();
      }
    } else if (e.key === 'Escape') {
      e.preventDefault(); e.stopPropagation();
      if (listening) stop(); else close();
    } else if (e.key === 'Tab') {
      stop();
      const controls = Array.from(bg.querySelectorAll<HTMLElement>('input:not([disabled]),button:not([disabled])'));
      const first=controls[0],last=controls[controls.length-1];
      if(e.shiftKey && document.activeElement===first && last){e.preventDefault();last.focus();}
      else if(!e.shiftKey && document.activeElement===last && first){e.preventDefault();first.focus();}
    }
  });
  function selectField(event: Event) {
    const selected = inputs.indexOf(event.target as HTMLInputElement);
    if (selected < 0) return;
    stop();
    if (selected !== index) correcting = index === inputs.length || correcting;
    index = selected;
    if (event.type === 'input') { drafts.delete(index); history.length = 0; }
  }
  bg.addEventListener('input', selectField);
  bg.addEventListener('focusin', event => { if (!listening) selectField(event); });
  bg.addEventListener('click', selectField);
  bg.addEventListener('pointerdown', stop);
  bg.querySelector('[data-x=cancel]')!.addEventListener('click', ()=>close());
  function submit() {
    if(composing)return;
    stop();
    if (editor.isDestroyed || !bg.isConnected) return;
    if (!editor.isEditable) {
      toast(root, 'Dokument jest tylko do odczytu. Nie wstawiono pól.');
      return;
    }
    if (!editor.state.doc.eq(doc)) {
      toast(root, 'Dokument się zmienił. Otwórz ponownie okno wypełniania pól.');
      return;
    }
    const vals = [...bg.querySelectorAll<HTMLInputElement>('input')].map((x) => x.value.trim());
    const changes:{hit:Hit;value:string;marks:readonly Mark[]}[]=[];
    for (let i=0;i<hits.length;i++) if(vals[i]){
      const marks=fieldReplacementMarks(doc,hits[i]);
      if(!marks){toast(root,'Pole zawiera częściową zakładkę, komentarz lub zmianę śledzoną. Nie wstawiono żadnego pola.');return;}
      changes.push({hit:hits[i],value:vals[i],marks});
    }
    const tr=editor.state.tr;
    for (const {hit,value,marks} of changes.reverse()) tr.replaceWith(hit.from,hit.to,editor.schema.text(value,marks));
    if(tr.docChanged)editor.view.dispatch(tr);
    close();
    toast(root, 'Pola wstawione.');
  }
  bg.querySelector('form')!.addEventListener('submit', e => { e.preventDefault(); submit(); });
  inputs[0].focus();
  if (voice) void dictateFields();
}


