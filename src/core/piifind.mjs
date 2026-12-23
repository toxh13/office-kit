// piifind.mjs — 고른 개인정보를 글에서 찾는 규칙 (가리기와 마지막 확인이 같이 쓴다).
//   같은 번호의 다른 꼴도 찾는다: 구분 기호가 다른 것, 붙여 쓴 것, 숫자로 저장돼 앞자리 0이 없는 것, 국가 번호, 링크 속 %40·%2D

/** 전각 글자는 반각으로, 여러 가지 하이픈은 '-'로, 여러 가지 빈칸은 ' '로. 글자 수는 그대로라 자리가 맞는다 */
export const plain = (text) => text
  .replace(/[\uFF01-\uFF5E]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
  .replace(/[\u2010-\u2015\u2212\uFE58\uFE63]/g, '-')
  .replace(/[\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]/g, ' ');
const digits = (s) => plain(s).replace(/\D/g, '');
const lower = (s) => { const x = s.toLowerCase(); return x.length === s.length ? x : s.replace(/[A-Z]/g, (c) => c.toLowerCase()); };

/** 가린 글에서 '*'인 자리들 (값의 글자 자리로). 가린 글의 길이가 다르면(짧은 메일 아이디) 같은 길이로 다시 가린다 */
function starsOf(value, masked) {
  if (masked.length !== value.length) {
    const id = value.indexOf('@'); const keep = Math.min(2, id - 1);
    masked = id < 0 ? '*'.repeat(value.length) : value.slice(0, keep) + '*'.repeat(id - keep) + value.slice(id);
  }
  return [...masked].flatMap((c, i) => (c === '*' ? [i] : []));
}
export const starText = (text, stars) => { const a = [...text]; for (const i of stars) a[i] = '*'; return a.join(''); };
/** 글자 수가 그대로인 가린 글 (hwp처럼 길이를 바꿀 수 없는 곳) */
export const sameLength = (value, masked) => (masked.length === value.length ? masked : starText(value, starsOf(value, masked)));

const MIN = 8; // 이보다 짧은 숫자는 다른 꼴로 찾지 않는다
// 구분 기호로 나뉜 숫자 한 덩이
const GROUPED = /\d(?:[-.\u2010-\u2015\u2212)]? ?\(?\d){7,}/g;

/**
 * pairs: [[값, 가린 글]] (또는 값) → find(글) → [{ value, at, length, stars, text(가린 글) }] 앞에서부터.
 * 앞뒤로 숫자·글자가 이어지는 것(더 긴 번호·주소의 일부)은 뺀다. 영문 대소문자는 가리지 않는다.
 * find.number(글): 숫자 하나뿐인 글(1012345678, 1.012345678E9)이 그 번호면 값
 */
export function makeFinder(pairs) {
  const known = new Map(); // 꼴 → { value, stars, text, before, after }
  const lengths = new Map(); // 앞 세 글자 → 그렇게 시작하는 꼴들의 길이 (긴 것부터)
  const numbers = new Map(); // 구분 기호 없는 숫자 → { value, stars(숫자 차례) }
  const put = (form, value, stars, text) => {
    const v = lower(form);
    if (v.length < 3 || known.has(v)) return;
    const word = /[a-z]/.test(v); const key = v.slice(0, 3);
    known.set(v, { value, stars, text, before: /^\d/.test(v) && !word ? /\d/ : /^\w/.test(v) ? /[\w.+-]/ : null, after: word ? /\w/ : /\d/ });
    if (!lengths.has(key)) lengths.set(key, new Set());
    lengths.get(key).add(v.length);
  };
  const list = pairs.map((p) => (Array.isArray(p) ? p : [p, p]));
  for (const [value, masked] of list) put(value, value, starsOf(value, masked), masked);
  for (const [value, masked] of list) {
    const stars = starsOf(value, masked);
    if (value.includes('@')) {
      const at = value.indexOf('@'); const form = value.replace('@', '%40');
      put(form, value, stars.map((i) => (i > at ? i + 2 : i)), masked.replace('@', '%40'));
      continue;
    }
    if (value.includes('-')) { let shift = 0; const to = [...value].map((c, i) => { const at = i + shift; if (c === '-') shift += 2; return at; }); put(value.replaceAll('-', '%2D'), value, stars.map((i) => to[i]), masked.replaceAll('-', '%2D')); }
    if (/[A-Za-z]/.test(plain(value))) continue;
    const d = digits(value); const bare = d.replace(/^0+/, ''); const cut = d.length - bare.length;
    if (bare.length < MIN) continue;
    const isDigit = [...plain(value)].map((c) => /\d/.test(c)); let n = 0;
    const order = isDigit.map((x) => (x ? n++ : -1)); // 글자 자리 → 몇 번째 숫자
    const nth = stars.map((i) => order[i]).filter((i) => i >= 0);
    const add = (form, s) => { put(form, value, s, starText(form, s)); if (!numbers.has(form)) numbers.set(form, { value, stars: s }); };
    add(d, nth); add(bare, nth.map((i) => i - cut).filter((i) => i >= 0));
    // 국가 번호를 붙이거나 뗀 꼴
    if (/^0(?!0)/.test(d) && d.length <= 11) add(`82${d.slice(1)}`, nth.map((i) => i + 1).filter((i) => i >= 2));
    if (/^82[1-9]\d{7,9}$/.test(d) && /^\(?\+|^82[-.\s]/.test(plain(value))) { const s = nth.map((i) => i - 1).filter((i) => i >= 1); add(`0${d.slice(2)}`, s); add(d.slice(2), s.map((i) => i - 1)); }
  }
  for (const [k, set] of lengths) lengths.set(k, [...set].sort((a, b) => b - a));

  const find = (text) => {
    const t = lower(text); const hits = [];
    for (let i = 0; i + 3 <= t.length; i++) {
      for (const n of lengths.get(t.substr(i, 3)) ?? []) {
        const x = i + n <= t.length && known.get(t.substr(i, n));
        if (!x || (x.before && i > 0 && x.before.test(t[i - 1])) || (x.after && i + n < t.length && x.after.test(t[i + n]))) continue;
        hits.push({ value: x.value, at: i, length: n, stars: x.stars, text: x.text }); i += n - 1;
        break;
      }
    }
    if (!numbers.size || !/\d/.test(t)) return hits;
    // 구분 기호만 다른 같은 번호 (010.1234-5678)
    const more = []; let k0 = 0; // 이미 찾은 것(앞에서부터) 가운데 볼 차례
    for (const m of t.matchAll(GROUPED)) {
      const end = m.index + m[0].length;
      while (k0 < hits.length && hits[k0].at + hits[k0].length <= m.index) k0++;
      if (k0 < hits.length && hits[k0].at < end) continue;
      const x = numbers.get(m[0].replace(/\D/g, ''));
      if (!x || /\d/.test(t[m.index - 1] ?? '') || /\d/.test(t[end] ?? '')) continue;
      let k = 0; const at = []; [...m[0]].forEach((c, i) => { if (/\d/.test(c)) { if (x.stars.includes(k)) at.push(i); k++; } });
      more.push({ value: x.value, at: m.index, length: m[0].length, stars: at, text: starText(text.slice(m.index, end), at) });
    }
    return more.length ? [...hits, ...more].sort((a, b) => a.at - b.at) : hits;
  };
  find.number = (s) => {
    if (!/^\s*-?\d[\d.]*(?:e\+?\d+)?\s*$/i.test(s)) return undefined;
    const n = Math.abs(Number(s));
    return numbers.get(Number.isSafeInteger(n) ? String(n) : s.trim())?.value;
  };
  /** 이진 파일(xls·xlsb)의 칸은 숫자를 8바이트 실수로 적는다 → [[바이트, 값]] */
  find.doubles = [...numbers].filter(([n]) => Number.isSafeInteger(Number(n))).map(([n, { value }]) => { const b = Buffer.alloc(8); b.writeDoubleLE(Number(n)); return [b, value]; });
  return find;
}
/** 글에 1.012345678E9 꼴로 적힌 숫자들 (Java 프로그램이 만든 엑셀) */
export const sciNumbers = (text) => [...text.matchAll(/(?<![\w.])\d\.\d+E\+?\d{1,2}(?![\w.])/gi)].map((m) => m[0]);
/** %40·%2D처럼 바꿔 적은 글자를 풀어서 */
export const unescapeUrl = (s) => { try { return decodeURIComponent(s); } catch { return s.replace(/%([2-7][0-9a-f])/gi, (_m, h) => String.fromCharCode(parseInt(h, 16))); } };
