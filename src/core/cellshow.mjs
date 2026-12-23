// cellshow.mjs — 엑셀 셀 값을 화면에 보이는 글로 (셀 서식 코드 적용). 날짜는 UTC 부분으로만 계산해 시간대의 영향을 받지 않는다.

const DAY_KO = ['일', '월', '화', '수', '목', '금', '토'];
const DAY_EN = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const DAY_EN_LONG = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const MONTH_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

// Excel(한국어)이 보여 주는 기본 제공 서식. exceljs에는 없거나 영어권 모양이라 직접 정한다
const WON = '"₩"#,##0;-"₩"#,##0';
export const BUILTIN_FORMATS = {
  1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: WON, 6: WON, 7: '"₩"#,##0.00;-"₩"#,##0.00', 8: '"₩"#,##0.00;-"₩"#,##0.00',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'yyyy-mm-dd', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy',
  18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy-mm-dd h:mm',
  27: 'yyyy"年" mm"月" dd"日"', 28: 'mm-dd', 29: 'mm-dd', 30: 'mm-dd-yy', 31: 'yyyy"년" mm"월" dd"일"', 32: 'h"시" mm"분"',
  33: 'h"시" mm"분" ss"초"', 34: 'yyyy-mm-dd', 35: 'yyyy-mm-dd', 36: 'yyyy"年" mm"月" dd"日"',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;(#,##0)', 39: '#,##0.00 ;(#,##0.00)', 40: '#,##0.00 ;(#,##0.00)',
  41: '#,##0;-#,##0;"-"', 42: '"₩"#,##0;-"₩"#,##0;"-"', 43: '#,##0.00;-#,##0.00;"-"', 44: '"₩"#,##0.00;-"₩"#,##0.00;"-"',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0',
  50: 'yyyy"年" mm"月" dd"日"', 51: 'mm-dd', 52: 'yyyy-mm-dd', 53: 'yyyy-mm-dd', 54: 'mm-dd', 55: 'yyyy-mm-dd', 56: 'yyyy-mm-dd',
  57: 'yyyy"年" mm"月" dd"日"', 58: 'mm-dd',
};

// 서식 코드 → 구획(양수;음수;0;글) → 토큰 [{ t, v }]
function parse(code) {
  const sections = [{ tokens: [], cond: null, locale: '' }];
  let s = sections[0];
  const push = (t, v) => s.tokens.push({ t, v });
  const re = /"([^"]*)"?|\\(.)|_(.)|\*(.)|\[([^\]]*)\]|(;)|(General)|(AM\/PM|A\/P|오전\/오후)|(y+|m+|d+|a{3,}|h+|s+)|(E[+-])|([0#?])|([.,%@/])|([\s\S])/giu;
  for (const m of String(code).matchAll(re)) {
    const [, quoted, escaped, space, fill, bracket, semi, general, ampm, date, sci, digit, mark, other] = m;
    if (quoted !== undefined) push('lit', quoted);
    else if (escaped !== undefined) push('lit', escaped);
    else if (space !== undefined) push('lit', ' ');
    else if (fill !== undefined) continue;
    else if (bracket !== undefined) {
      const cond = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(bracket);
      const money = /^\$([^-]*)(?:-(.*))?$/.exec(bracket);
      if (cond) s.cond = { op: cond[1], n: Number(cond[2]) };
      else if (/^(h+|m+|s+)$/i.test(bracket)) push('elapsed', bracket.toLowerCase());
      else if (money) { if (money[1]) push('lit', money[1]); s.locale = (money[2] ?? '').toUpperCase(); }
    } else if (semi) { s = { tokens: [], cond: null, locale: '' }; sections.push(s); }
    else if (general) push('general', '');
    else if (ampm) push('ampm', ampm);
    else if (date) push('date', date.toLowerCase());
    else if (sci) push('sci', sci);
    else if (digit) push('digit', digit);
    else if (mark) push('mark', mark);
    else push('lit', other);
  }
  return sections;
}

// 긴 정수는 엑셀 화면(지수 표기)과 달리 모두 보여 준다: 주민번호·전화번호가 숫자 칸에 든 명단이 있다
function general(n) {
  if (Number.isInteger(n) && Math.abs(n) < 1e16) return String(n);
  return String(Number(n.toPrecision(10))).replace(/e([+-])(\d+)$/, (_, sign, e) => `E${sign}${e.padStart(2, '0')}`);
}

const COMPARE = { '<': (a, b) => a < b, '<=': (a, b) => a <= b, '>': (a, b) => a > b, '>=': (a, b) => a >= b, '=': (a, b) => a === b, '<>': (a, b) => a !== b };

// 숫자에 쓸 구획과 음수 부호를 붙일지
function pick(sections, n) {
  const list = sections.slice(0, 3);
  if (list.some((s) => s.cond)) {
    const hit = list.find((s) => s.cond && COMPARE[s.cond.op](n, s.cond.n)) ?? list.find((s) => !s.cond) ?? list[list.length - 1];
    return { section: hit, minus: n < 0 && hit === list[0] };
  }
  if (n < 0 && list[1]) return { section: list[1], minus: false };
  if (n === 0 && list[2]) return { section: list[2], minus: false };
  return { section: list[0], minus: n < 0 };
}

function dateText(serial, { tokens, locale }, date1904) {
  if (locale === 'F800') tokens = parse('yyyy"년" m"월" d"일" aaaa')[0].tokens;
  if (locale === 'F400') tokens = parse('[$-412]AM/PM h:mm:ss')[0].tokens;
  const korean = /412$|^KO|^F[48]00$/.test(locale);
  const fraction = []; // 초 아래 자리 (ss.00)
  for (let i = 0; i < tokens.length; i++) {
    if (tokens[i].t === 'date' && tokens[i].v[0] === 's' && tokens[i + 1]?.v === '.') {
      let j = i + 2;
      while (tokens[j]?.v === '0') j++;
      if (j > i + 2) fraction.push({ at: i + 1, digits: j - i - 2 });
    }
  }
  const digits = fraction[0]?.digits ?? 0;
  const unit = 10 ** digits;
  const total = Math.round(serial * 86400 * unit) / unit;   // 엑셀처럼 보이는 마지막 자리에서 반올림
  let day = Math.floor(total / 86400);
  const secs = total - day * 86400;
  if (date1904) day += 1462;
  else if (day > 0 && day < 60) day += 1;                   // 엑셀에만 있는 1900-02-29
  const date = new Date(Date.UTC(1899, 11, 30) + day * 86400000);
  const y = date.getUTCFullYear(); const mo = date.getUTCMonth(); const d = date.getUTCDate(); const wd = date.getUTCDay();
  const H = Math.floor(secs / 3600); const M = Math.floor(secs / 60) % 60; const S = Math.floor(secs % 60);
  const half = tokens.some((t) => t.t === 'ampm');
  const pad = (v, len) => String(v).padStart(len, '0');
  const timeLike = tokens.filter((t) => t.t === 'date' || t.t === 'elapsed');
  let out = '';
  for (let i = 0; i < tokens.length; i++) {
    const { t, v } = tokens[i];
    if (fraction.some((f) => f.at === i)) { out += `.${pad(Math.round((secs % 1) * unit), digits)}`; i += digits; continue; }
    if (t === 'elapsed') {
      const n = v[0] === 'h' ? total / 3600 : v[0] === 'm' ? total / 60 : total;
      out += pad(Math.floor(n), v.length);
    } else if (t === 'ampm') {
      const pm = H >= 12;
      if (korean || v === '오전/오후') out += pm ? '오후' : '오전';
      else out += v.length === 3 ? (pm ? v[2] : v[0]) : pm ? 'PM' : 'AM';
    } else if (t !== 'date') out += v;
    else if (v[0] === 'y') out += v.length > 2 ? String(y) : pad(y % 100, 2);
    else if (v[0] === 'h') out += pad(half ? H % 12 || 12 : H, Math.min(v.length, 2));
    else if (v[0] === 's') out += pad(S, Math.min(v.length, 2));
    else if (v[0] === 'a') out += v.length === 3 ? DAY_KO[wd] : `${DAY_KO[wd]}요일`;
    else if (v[0] === 'd') {
      if (v.length <= 2) out += pad(d, v.length);
      else if (korean) out += v.length === 3 ? DAY_KO[wd] : `${DAY_KO[wd]}요일`;
      else out += v.length === 3 ? DAY_EN[wd] : DAY_EN_LONG[wd];
    } else {
      // m: 시 바로 뒤나 초 바로 앞이면 분
      const at = timeLike.indexOf(tokens[i]);
      const minute = v.length <= 2 && (timeLike[at - 1]?.v[0] === 'h' || timeLike[at + 1]?.v[0] === 's');
      if (minute) out += pad(M, v.length);
      else if (v.length <= 2) out += pad(mo + 1, v.length);
      else if (korean && v.length < 5) out += `${mo + 1}월`;
      else out += v.length === 3 ? MONTH_EN[mo].slice(0, 3) : v.length === 5 ? MONTH_EN[mo][0] : MONTH_EN[mo];
    }
  }
  return out;
}

// 소수점 아래 d자리 반올림. 엑셀처럼 유효 15자리로 정리한 값에서 (0.285×100 → 28.5, 1.005 → 1.01)
function fixed(n, d) {
  const [m, e] = Number(n.toPrecision(15)).toExponential().split('e');
  const r = Math.round(Number(`${m}e${Number(e) + d}`)) / 10 ** d;
  return (Number.isFinite(r) ? r : n).toFixed(d);
}

// 정수 자리: 오른쪽부터 한 자리씩 넣고, 남은 자리는 맨 앞 자리표시에 (000-0000-0000처럼 글자가 끼어도 된다)
function fillInteger(tokens, digits, group) {
  const slots = tokens.filter((t) => t.t === 'digit');
  const at = slots.findIndex((t) => t.v === '0');
  const zeros = at < 0 ? 0 : slots.length - at;   // 맨 왼쪽 0부터는 자리를 모두 채운다 (0##-####-#### → 010-…)
  let rest = digits.replace(/^0+/, '').padStart(zeros, '0');
  if (group) rest = rest.replace(/\B(?=(\d{3})+$)/g, ',');
  const out = tokens.map((t) => (t.t === 'digit' ? '' : t.v));
  let left = slots.length;
  for (let i = tokens.length - 1; i >= 0; i--) {
    if (tokens[i].t !== 'digit') continue;
    if (--left === 0) { out[i] = rest || (tokens[i].v === '?' ? ' ' : ''); rest = ''; continue; }
    const take = rest.at(-2) === ',' ? 2 : 1;
    out[i] = rest ? rest.slice(-take) : tokens[i].v === '?' ? ' ' : '';
    rest = rest.slice(0, -take);
  }
  return out.join('');
}

// 분모가 max 이하인 가장 가까운 분수: 엑셀처럼 연분수의 근사분수에서 고른다 (0.3 → 1/3)
function nearest(x, max) {
  let [p0, q0, num, den] = [0, 1, 1, 0];
  for (let rest = x, i = 0; i < 40; i++) {
    const a = Math.floor(rest + 1e-9); // 2.9999999999999973은 3
    if (a * den + q0 > max) break;
    [p0, q0, num, den] = [num, den, a * num + p0, a * den + q0];
    if (rest - a < 1e-9) break;
    rest = 1 / (rest - a);
  }
  return { num, den };
}

function fraction(n, tokens) {
  const slash = tokens.findIndex((t) => t.v === '/');
  const after = tokens.slice(slash + 1);
  const fixedDen = Number(after.map((t) => (/\d/.test(t.v) ? t.v : '')).join(''));
  const max = 10 ** after.filter((t) => t.t === 'digit').length - 1;
  const whole = tokens.slice(0, slash).some((t) => t.v === ' ');
  const base = whole ? Math.floor(n) : 0;
  const best = fixedDen ? { num: Math.round((n - base) * fixedDen), den: fixedDen } : nearest(n - base, max);
  const carry = whole && best.num === best.den;
  const w = base + (carry ? 1 : 0);
  if (!whole) return `${best.num}/${best.den}`;
  if (carry || !best.num) return String(w);
  return `${w ? `${w} ` : ''}${best.num}/${best.den}`;
}

function numberText(n, { tokens }) {
  if (tokens.some((t) => t.t === 'general')) return tokens.map((t) => (t.t === 'general' ? general(n) : t.v)).join('');
  const first = tokens.findIndex((t) => t.t === 'digit');
  if (first < 0) return tokens.map((t) => t.v).join('');
  if (tokens.some((t) => t.v === '/')) return fraction(n, tokens);
  n *= 100 ** tokens.filter((t) => t.v === '%').length;

  const sciAt = tokens.findIndex((t) => t.t === 'sci');
  let body = sciAt < 0 ? tokens : tokens.slice(0, sciAt);
  let exponent = '';
  if (sciAt >= 0) {
    const point = body.findIndex((t) => t.v === '.');
    const width = Math.max(1, body.slice(0, point < 0 ? body.length : point).filter((t) => t.t === 'digit').length);
    const e = n ? Math.floor(Math.floor(Math.log10(n)) / width) * width : 0;
    n /= 10 ** e;
    const len = tokens.slice(sciAt + 1).filter((t) => t.v === '0').length;
    exponent = `E${e < 0 ? '-' : tokens[sciAt].v[1] === '+' ? '+' : ''}${String(Math.abs(e)).padStart(len, '0')}`;
  }
  // 마지막 자리 뒤의 쉼표는 천 단위로 줄이기, 자리 사이의 쉼표는 천 단위 구분
  let last = body.findLastIndex((t) => t.t === 'digit' || t.v === '.');
  let scale = 0;
  while (body[last + 1 + scale]?.v === ',') scale++;
  body = [...body.slice(0, last + 1), ...body.slice(last + 1 + scale)];
  n /= 1000 ** scale;
  const from = body.findIndex((t) => t.t === 'digit');
  const to = body.findLastIndex((t) => t.t === 'digit');
  const group = body.some((t, i) => t.v === ',' && i > from && i < to);
  body = body.filter((t, i) => !(t.v === ',' && i > from && i < to));

  const dot = body.findIndex((t) => t.v === '.');
  const intPart = dot < 0 ? body : body.slice(0, dot);
  const fracPart = dot < 0 ? [] : body.slice(dot + 1);
  const places = fracPart.filter((t) => t.t === 'digit');
  const [int, frac = ''] = fixed(n, places.length).split('.');
  let out = intPart.some((t) => t.t === 'digit') ? fillInteger(intPart, int, group) : intPart.map((t) => t.v).join('');
  if (dot >= 0) {
    const shown = [...frac];
    for (let i = shown.length - 1; i >= 0 && shown[i] === '0' && places[i].v !== '0'; i--) shown[i] = places[i].v === '?' ? ' ' : '';
    let k = 0;
    out += `.${fracPart.map((t) => (t.t === 'digit' ? shown[k++] : t.v)).join('')}`;
  }
  return out + exponent;
}

/**
 * 셀 값(숫자·글·참거짓)을 서식 코드(numFmt)대로 화면에 보이는 글로.
 * 날짜·시각은 엑셀 일련번호 그대로 받는다 (date1904: 1904 날짜 체계).
 */
export function showValue(value, code, { date1904 = false } = {}) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  const plain = !code || /^(general|@)$/i.test(code);
  if (typeof value !== 'number') {
    if (plain) return String(value);
    const sections = parse(code);
    const s = sections[3] ?? (sections.length === 1 && sections[0].tokens.some((t) => t.v === '@') ? sections[0] : null);
    return s ? s.tokens.map((t) => (t.v === '@' ? String(value) : t.v)).join('').trim() : String(value);
  }
  if (plain) return general(value);
  const sections = parse(code);
  const { section, minus } = pick(sections, value);
  if (section.tokens.some((t) => t.t === 'date' || t.t === 'elapsed' || t.t === 'ampm') || /^F[48]00$/.test(section.locale)) {
    return value < 0 ? general(value) : dateText(value, section, date1904).trim();
  }
  const text = numberText(Math.abs(value), section);
  return `${minus && /[1-9]/.test(text) ? '-' : ''}${text}`.trim();
}
