// pii.mjs — 문서에서 개인정보(주민등록번호·전화번호·이메일·카드·계좌·여권·운전면허)를 찾아 가린 사본을 만든다.
//   인터넷·AI 없이 글자 규칙으로 찾는다. 원본은 바꾸지 않고 '<이름>_가림.<확장자>'에 쓴 뒤,
//   가린 사본을 다시 읽어 남은 곳과 열어 보지 못한 곳을 알린다. 본문에 보이지 않는 부품까지: docx·pptx·xlsx·hwpx는 ooxmlmask.mjs, hwp는 hwpmask.mjs.
//   찾기는 완벽하지 않다 (사진·그림 속 글자, 낯선 꼴로 적은 번호 등) — 화면·보고서에 그렇게 적는다.
import { existsSync, readFileSync, rmSync } from 'node:fs';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { readDocument, replaceText, extOf } from './index.mjs';
import { carryZone } from './atomic.mjs';
import { isCfb, readCfb } from './cfb.mjs';
import { decodeBytes, spliceText } from './csvtext.mjs';
import { isLockedHwp } from './hwpmask.mjs';
import { writeDocument } from './officefile.mjs';
import { PACKAGE_EXTS, checkFile, fitsLimits, maskFile, scanFile } from './ooxmlmask.mjs';
import { makeFinder, plain, sameLength } from './piifind.mjs';
import { tooBig } from './unpack.mjs';

/** 찾는 종류 (화면 순서) */
export const PII_TYPES = {
  rrn: '주민등록번호',
  frn: '외국인등록번호',
  mobile: '휴대전화',
  phone: '전화번호',
  email: '이메일',
  card: '카드번호',
  account: '계좌번호',
  passport: '여권번호',
  license: '운전면허번호',
};
export const PII_DEFAULT_TYPES = Object.keys(PII_TYPES);

const digits = (s) => s.replace(/\D/g, '');
/** 숫자만 *로 (구분 기호는 그대로) — 앞 keep자리와 뒤 tail자리 숫자는 남긴다 */
function maskDigits(s, keep, tail = 0) {
  const total = digits(s).length;
  let n = 0;
  return s.replace(/\d/g, (d) => { n++; return n <= keep || n > total - tail ? d : '*'; });
}

function luhn(num) {
  let sum = 0; let alt = false;
  for (let i = num.length - 1; i >= 0; i--) {
    let d = Number(num[i]);
    if (alt) { d *= 2; if (d > 9) d -= 9; }
    sum += d; alt = !alt;
  }
  return sum % 10 === 0;
}

// 주민등록번호 검증 숫자 (2020년 10월 이전 번호). 하이픈 없는 13자리 숫자를 다른 번호와 가르는 데만 쓴다
function rrnChecksum(d) {
  if (d.length !== 13) return false;
  const w = [2, 3, 4, 5, 6, 7, 8, 9, 2, 3, 4, 5];
  const sum = w.reduce((n, x, i) => n + x * Number(d[i]), 0);
  return (11 - (sum % 11)) % 10 === Number(d[12]);
}
/** 생년월일과 성별 자리가 말이 되는가: 실제로 있는 날짜, 1920년부터 오늘까지 */
function rrnBirth(d) {
  const year = (/[1256]/.test(d[6]) ? 1900 : 2000) + Number(d.slice(0, 2));
  const month = Number(d.slice(2, 4)); const day = Number(d.slice(4, 6));
  const date = new Date(year, month - 1, day);
  return year >= 1920 && date.getMonth() === month - 1 && date.getDate() === day && date <= new Date();
}
const RRN_WORDS = /주민|외국인|등록\s?번호/;
// 날짜로 시작하는 다른 번호: 주문번호 2612233123456
const ORDER_WORDS = /주문|송장|거래|접수|전표|문서|상품|승인|관리\s?번호|일련\s?번호|바코드|order|invoice|tracking|barcode/i;
/**
 * 하이픈 없이 적은 번호: 날짜가 맞아야 하고, 붙여 쓴 것은 바코드(88…)·시각(15~18로 시작하는 밀리초)·주문번호와 헷갈리지 않아야 한다.
 * 주문번호라고 적혀 있을 때만 뺀다 (2020년 10월 뒤의 주민번호는 검증 숫자가 없어 번호만으로는 가를 수 없다)
 */
function looseRrn(d, separated, text, index, inColumn) {
  if (!rrnBirth(d)) return false;
  if (separated || rrnChecksum(d) || inColumn(RRN_WORDS)) return true;
  if (inColumn(ORDER_WORDS)) return false;
  return near(text, index, RRN_WORDS) || !(/^(?:1[5-8]|88)/.test(d) || near(text, index, ORDER_WORDS));
}

const near = (text, index, re, span = 24) => re.test(text.slice(Math.max(0, index - span), index));
const ACCOUNT_WORDS = /(계좌|통장|은행|예금주|입금|송금|account)/i;
const ACCOUNT_JUST_BEFORE = /(계좌|통장|은행|뱅크|예금주|account)[^\d\n]{0,14}$/i;

const ACCOUNT_COLUMN = /계좌|통장|account/i;
/**
 * 표에서 이름줄에 word가 든 열의 칸들 → 자리(글자 위치) → 그 열의 칸인가.
 * 칸은 탭이나 ' | '로 나뉘고, 이름줄(숫자 없는 칸에 '계좌'·'통장' 등)이 위에 있는 열만 본다
 */
function columnCells(text, word) {
  const ranges = [];
  let cols = new Set(); let at = 0;
  for (const line of text.split('\n')) {
    const cells = line.split(/(\t| \| )/);
    if (cells.length < 3) cols = new Set();
    let pos = at;
    cells.forEach((cell, i) => {
      if (i % 2 === 0 && cell.trim()) {
        if (/\d/.test(cell)) { if (cols.has(i)) ranges.push([pos, pos + cell.length]); }
        else if (word.test(cell)) cols.add(i);
      }
      pos += cell.length;
    });
    at += line.length + 1;
  }
  return (index) => {
    let lo = 0; let hi = ranges.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (index < ranges[mid][0]) hi = mid - 1; else if (index >= ranges[mid][1]) lo = mid + 1; else return true;
    }
    return false;
  };
}

// 규칙은 plain()으로 고른 글에 건다: 전각 글자·여러 가지 하이픈·빈칸은 이미 보통 글자다.
// 앞뒤에 숫자가 이어지면(더 긴 번호의 일부) 찾지 않는다. 탭은 칸 사이라 번호 안의 빈칸으로 보지 않는다.
const W = '[^\\S\\t]';
const SEP = `(?:${W}?[-.]${W}?|${W})`;
const HEAD = '(?<!\\d|\\d-)';
/** 소수점 아래 숫자인가 (0.01012345678) */
const inDecimal = (m, text) => /^\d+$/.test(m[0]) && /\d\.$/.test(text.slice(Math.max(0, m.index - 2), m.index));
const TAIL = '(?!\\d|-\\d)';
const rx = (body, flags = 'g') => new RegExp(body, flags);
const AREA = '(?:2|[3-6][1-5]|70|50\\d)';
const REGIONS = /(?<![가-힣])(?:서울|부산|대구|인천|광주|대전|울산|세종|경기(?:남부|북부)?|강원|충북|충남|전북|전남|경북|경남|제주)/.source;

// 각 규칙: re(전역), type(값 → 종류|null), mask(값 → 가린 글)
const RULES = [
  { // 주민·외국인 등록번호: 생년월일 6자리 - 성별 1자리 + 6자리. 하이픈이 없으면(빈칸·점·붙여 쓰기) 날짜까지 따진다
    re: rx(`${HEAD}(\\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\\d|3[01])(${W}?-${W}?|[ .]|)([1-8])\\d{6}${TAIL}`),
    type: (m, text, inColumn) => (m[4].includes('-') || (!inDecimal(m, text) && looseRrn(digits(m[0]), !!m[4], text, m.index, (word) => inColumn(m.index, word))) ? (Number(m[5]) >= 5 ? 'frn' : 'rrn') : null),
    mask: (v) => maskDigits(v, 7),
  },
  { // 휴대전화 010-1234-5678 / 01012345678 / 010 1234 5678 / (010)1234-5678 / +82-10-1234-5678 / +82 (0)10…
    re: rx(`${HEAD}(?:\\(01[016789]\\)|01[016789]\\)?|(?:\\(?\\+82\\)?|82(?=[- ]))${SEP}?(?:\\(0\\)|0)?1[016789])${SEP}?\\d{3,4}${SEP}?\\d{4}${TAIL}`),
    type: (m, text) => (inDecimal(m, text) ? null : 'mobile'),
    mask: (v) => maskMiddleGroup(v),
  },
  { // 유선·인터넷·안심 번호 02-123-4567, 031)123-4567, 070-1234-5678, 0507-1234-5678 (구분 기호가 있을 때만)
    re: rx(`${HEAD}(?:\\(0${AREA}\\)${W}?|0${AREA}(?:\\)${W}?|${SEP})|(?:\\(?\\+82\\)?|82(?=-))${SEP}?(?:\\(0\\)|0)?${AREA}${SEP})\\d{3,4}${SEP}\\d{4}${TAIL}`),
    type: () => 'phone',
    mask: (v) => maskMiddleGroup(v),
  },
  { // 이메일
    re: /(?<![\w.+-])[A-Za-z0-9._%+-]{1,64}@[A-Za-z0-9가-힣.-]+\.(?:[A-Za-z]{2,}|한국|닷컴|닷넷)(?!\w)/g,
    type: () => 'email',
    mask: (v) => { const [id, host] = v.split('@'); return `${id.slice(0, Math.min(2, id.length - 1 || 1))}${'*'.repeat(Math.max(3, id.length - 2))}@${host}`; },
  },
  { // 카드번호 1234-5678-9012-3456, 3782-822463-10005 (첫 자리와 Luhn 검사)
    re: rx(`${HEAD}(?:(?:[3-69]\\d{3}|2[2-7]\\d{2})(?:([- ])\\d{4}\\1\\d{4}\\1\\d{4}|\\d{12})|3[47]\\d{2}([- ])\\d{6}\\2\\d{5})${TAIL}`),
    type: (m, text) => (!inDecimal(m, text) && luhn(digits(m[0])) ? 'card' : null),
    mask: (v) => maskDigits(v, 4, 4),
  },
  { // 여권번호 M12345678 / M123A4567
    re: /(?<![A-Za-z0-9])[MSRODG](?:\d{8}|\d{3}[A-Z]\d{4})(?![A-Za-z0-9])/g,
    type: () => 'passport',
    mask: maskPassport,
  },
  { // 소문자로 쓰거나 띄어 쓴 여권번호: 앞에 '여권'이 있을 때만
    re: /(?<![A-Za-z0-9])[MSRODG] ?(?:\d{4} ?\d{4}|\d{3} ?[A-Z] ?\d{4})(?![A-Za-z0-9])/gi,
    type: (m, text) => (near(text, m.index, /여권|passport/i) ? 'passport' : null),
    mask: maskPassport,
  },
  { // 운전면허 11-12-123456-12 / 서울 12-123456-12
    re: rx(`(?:${HEAD}(?:1[1-9]|2[0-8])-|${REGIONS}${W}?-?${W}?)\\d{2}-\\d{6}-\\d{2}${TAIL}`),
    type: () => 'license',
    mask: (v) => (/^\d/.test(v) ? maskDigits(v, 4, 2) : maskDigits(v, 2, 2)),
  },
  { // 계좌번호: 숫자 묶음 3~5개(하이픈), 합쳐 10~16자리, 앞에 '계좌·은행·입금' 같은 말이 있거나 표의 계좌 열일 때만
    re: rx(`${HEAD}\\d{2,6}(?:-\\d{2,7}){2,4}${TAIL}`),
    type: (m, text, inColumn) => { const n = digits(m[0]).length; return n >= 10 && n <= 16 && (near(text, m.index, ACCOUNT_WORDS, 30) || inColumn(m.index, ACCOUNT_COLUMN)) ? 'account' : null; },
    mask: (v) => maskDigits(v, 3, 3),
  },
  { // 붙여 쓴 계좌번호 10~14자리: 바로 앞에 '계좌·은행' 같은 말이 있거나 표의 계좌 열일 때만
    re: /(?<![\w.,-])\d{10,14}(?![\w-]|[.,]\d|\s?원)/g,
    type: (m, text, inColumn) => (near(text, m.index, ACCOUNT_JUST_BEFORE, 30) || inColumn(m.index, ACCOUNT_COLUMN) ? 'account' : null),
    mask: (v) => maskDigits(v, 3, 3),
  },
];

function maskPassport(v) {
  const total = v.replace(/[^A-Za-z0-9]/g, '').length;
  let n = 0;
  return v.replace(/[A-Za-z0-9]/g, (c) => { n++; return n === 1 || n > total - 2 ? c : '*'; });
}

/** 가운데 묶음만 가리기 (010-1234-5678 → 010-****-5678, 01012345678 → 010****5678) */
function maskMiddleGroup(v) {
  const parts = v.split(/([-.\s)]+)/);
  const groups = parts.filter((p, i) => i % 2 === 0 && /\d/.test(p));
  if (groups.length >= 3) {
    let gi = 0;
    return parts.map((p, i) => (i % 2 === 0 && /\d/.test(p) ? (gi++ === groups.length - 2 ? p.replace(/\d/g, '*') : p) : p)).join('');
  }
  return maskDigits(v, /^\(?(?:\+|82)/.test(v) ? 4 : 3, 4);
}

/**
 * 글에서 개인정보 찾기 → [{ type, label, value, masked, index }] (앞에서부터, 겹치면 먼저 찾은 규칙이 이긴다)
 * types: 찾을 종류 (기본: 모두)
 */
export function findPii(text, { types = PII_DEFAULT_TYPES } = {}) {
  text = String(text ?? '');
  const flat = plain(text);
  const want = new Set(types);
  const taken = new Uint8Array(text.length); // 이미 찾은 자리
  const out = [];
  const columns = new Map();
  const inColumn = (index, word) => { if (!columns.has(word)) columns.set(word, columnCells(flat, word)); return columns.get(word)(index); };
  for (const rule of RULES) {
    for (const m of flat.matchAll(rule.re)) {
      const type = rule.type(m, flat, inColumn);
      if (!type || !want.has(type)) continue;
      const s = m.index; const e = s + m[0].length;
      if (taken.subarray(s, e).includes(1)) continue;
      taken.fill(1, s, e);
      const value = text.slice(s, e);
      let masked = rule.mask(m[0]);
      // 가린 자리만 바꾸고 나머지는 적힌 글자 그대로 둔다
      if (masked.length === value.length) masked = [...masked].map((c, i) => (c === '*' ? c : value[i])).join('');
      out.push({ type, label: PII_TYPES[type], value, masked, index: s });
    }
  }
  return out.sort((a, b) => a.index - b.index);
}

/** 같은 값끼리 묶기 → [{ type, label, value, masked, count, context }] */
export function groupPii(found, text = '') {
  const map = new Map();
  for (const f of found) {
    const k = `${f.type}\u0000${f.value}`;
    const g = map.get(k);
    if (g) { g.count++; continue; }
    const s = Math.max(0, f.index - 12); const e = Math.min(text.length, f.index + f.value.length + 12);
    const context = text ? `${s > 0 ? '…' : ''}${text.slice(s, e).replace(/\s+/g, ' ')}${e < text.length ? '…' : ''}` : '';
    map.set(k, { type: f.type, label: f.label, value: f.value, masked: f.masked, count: 1, context });
  }
  return [...map.values()];
}

const CFB_HWP = new Set(['hwp', 'hwt']);

/** 문서의 글 → [{ where, text }]: 본문과 본문 밖의 글(머리말·꼬리말·각주·메모) */
async function documentSections(path) {
  const ext = extOf(path); let r;
  // 압축을 풀면 너무 큰 부품이 있으면 본문은 부품 읽기에만 맡긴다 (열지 못한 부품의 이름은 거기서 알린다)
  if ((ext === 'hwpx' || CFB_HWP.has(ext)) && !await fitsLimits(path)) return [];
  try { r = await readDocument(path); } catch (e) { if (e.code !== 'TOO_BIG') throw e; return []; }
  return [{ where: '본문', text: String(r.text ?? '') }, ...(r.aside ?? [])].filter((s) => s.text);
}

/**
 * 문서에서 찾기 → { items: groupPii 결과(보이지 않는 부품에서만 나온 것은 where: 부품 이름), total, chars: 본문 글자 수,
 *   uncheckedParts?: [열어 보지 못한 개체의 이름], bodyUnchecked?: 본문도 열지 못함 (BODY_NOTE를 먼저 말한다) }
 */
export async function scanDocument(path, { types } = {}) {
  path = resolve(path);
  const text = (await documentSections(path)).map((s) => s.text).join('\n\n');
  const found = findPii(text, { types });
  const items = groupPii(found, text);
  let total = found.length;
  const { texts, unread } = await insideOf(path);
  const seen = new Set(items.map((it) => it.value.toLowerCase()));
  const hidden = new Map();
  for (const { part, text: t, extra = '' } of texts) {
    const here = groupPii(findPii(t, { types }), t); const own = new Set(here.map((it) => it.value.toLowerCase()));
    for (const it of groupPii(findPii(extra, { types }), extra)) if (!own.has(it.value.toLowerCase())) here.push(it);
    for (const it of here) {
      const key = it.value.toLowerCase();
      if (seen.has(key)) continue;
      total += it.count;
      const was = hidden.get(key);
      if (was) { was.count += it.count; if (!was.where.split(', ').includes(part)) was.where += `, ${part}`; } else hidden.set(key, { ...it, where: part });
    }
  }
  for (const it of hidden.values()) items.push(it); // push(...)는 십만 개가 넘으면 멈춘다
  return { path, items, total, chars: text.length, ...(unread.length ? { uncheckedParts: unread } : {}), ...bodyShut(unread) };
}
/** 본문 읽기에 나오지 않는 글과 열지 못한 개체 */
async function insideOf(path) {
  const ext = extOf(path);
  if (ext === 'csv' || ext === 'pdf') return { texts: [], unread: [] };
  if (PACKAGE_EXTS.has(ext) || CFB_HWP.has(ext)) { const r = await scanFile(path); return { texts: r.texts, unread: [...r.unread] }; }
  return { texts: [], unread: (await checkFile(path, [])).unread };
}
/** 열어 보지 못한 개체를 알리는 말 */
export const uncheckedNote = (parts) => `열어 보지 못한 개체 ${parts.length}개는 확인하지 못했습니다: ${parts.slice(0, 5).join(', ')}${parts.length > 5 ? ' …' : ''}`;

// 본문이 든 부품: 이것을 열지 못했으면 '찾지 못했다'고 말하지 않는다
const BODY = /^(?:word\/document\d*\.xml|Contents\/section\d+\.xml|(?:BodyText|ViewText)\/Section\d+|xl\/(?:worksheets\/[^/]+|sharedStrings)\.xml|ppt\/slides\/[^/]+\.xml)$/i;
const bodyShut = (parts) => (parts?.some((p) => BODY.test(p)) ? { bodyUnchecked: true } : {});
export const BODY_NOTE = '본문을 확인하지 못했습니다. 압축을 풀면 너무 커서 열지 않았으니, 개인정보가 없다고 보지 말고 직접 확인하세요';

/** 표기만 다른 같은 번호인지 볼 때 쓰는 꼴 (+82 10-1234-5678 = 01012345678) */
const sameKey = (it) => `${it.type} ${it.type === 'email' ? it.value.toLowerCase() : digits(plain(it.value)).replace(/^82(?=1|2|[3-7])/, (m) => (/^(?:mobile|phone)$/.test(it.type) ? '0' : m))}`;

/** 가리기 요청이 찾을 때의 문서에 대한 것인지 확인한다 (다르거나 경로가 없으면 PII_DOC_CHANGED). 경로는 Windows 대소문자를 무시하고 비교한다. */
export function piiTargetCheck(argsPath, currentPath) {
  const key = (p) => resolve(String(p)).toLowerCase();
  if (typeof argsPath !== 'string' || !argsPath || typeof currentPath !== 'string' || key(argsPath) !== key(currentPath)) {
    throw Object.assign(new Error('문서가 바뀌었습니다. 개인정보 찾기를 다시 하세요.'), { expected: true, code: 'PII_DOC_CHANGED' });
  }
}

/** 가린 사본 기본 이름: <이름>_가림.<확장자> (있으면 _가림 (2) …) */
export function maskedPathFor(path) {
  const dir = dirname(path); const ext = extname(path); const stem = basename(path, ext);
  let out = join(dir, `${stem}_가림${ext}`);
  for (let i = 2; existsSync(out); i++) out = join(dir, `${stem}_가림 (${i})${ext}`);
  return out;
}

/** csv: 가릴 자리의 글자만 바꾼다. Excel을 거치면 앞자리 0·소수·인코딩이 바뀐다 → Map(값 → 바꾼 수) */
function maskCsv(path, pairs, output) {
  const buf = readFileSync(path); const counts = new Map();
  const { text, encoding } = decodeBytes(buf);
  if (encoding === 'unknown') throw new Error('글자 인코딩을 알 수 없는 csv 파일이라 가린 사본을 만들지 않았어요. Excel이나 메모장에서 UTF-8로 저장한 뒤 다시 하세요');
  const hits = makeFinder(pairs)(text);
  for (const { value } of hits) counts.set(value, (counts.get(value) ?? 0) + 1);
  writeDocument(spliceText(buf, hits.map((h) => ({ at: h.at, length: h.length, text: h.text }))), output);
  return counts;
}

/**
 * 가린 사본 만들기. values: 가릴 값 목록 (생략하면 types의 모든 것). output: 결과 경로 (원본과 달라야 함)
 * unchecked가 있으면 remaining이 비었어도 '남은 것이 없다'고 말하면 안 된다.
 * → { output, replaced, items: [{ value, masked, count }], remaining: [{ type, label, value, masked, where: '본문, xl/…' }], engine, notes: [안내], formulas?: 가린 글로 바꾼 수식 칸 수, unchecked?: 확인하지 못한 곳의 수(결과가 없는 수식 칸 + 열지 못한 개체), uncheckedParts?: [열지 못한 개체의 이름], bodyUnchecked? }
 */
export async function maskDocument(path, { output, types, values } = {}) {
  path = resolve(path);
  output = resolve(output ?? maskedPathFor(path));
  if (output.toLowerCase() === path.toLowerCase()) throw new Error('원본에 바로 덮어쓰지 않아요. 다른 이름으로 저장하세요');
  if (extOf(output) !== extOf(path)) throw new Error(`가린 사본은 원본과 같은 형식(.${extOf(path)})으로 저장해요`);
  if (extOf(path) === 'pdf') throw new Error('PDF는 글자를 바꿀 수 없어 가린 사본을 만들 수 없어요 (찾기만 됩니다). 원본 문서(한글·Word 등)에서 가린 뒤 PDF로 저장하세요');
  const scan = await scanDocument(path, { types });
  let pick = scan.items;
  if (values) {
    const chosen = pick.filter((it) => values.includes(it.value));
    const keys = new Set(chosen.map(sameKey));
    // 링크 주소처럼 보이지 않는 곳에 다르게 적힌 같은 번호도 함께 가린다
    pick = pick.filter((it) => chosen.includes(it) || (it.where && keys.has(sameKey(it))));
  }
  if (!pick.length && scan.bodyUnchecked) throw new Error(`본문을 확인하지 못했습니다. 압축을 풀면 너무 커서 열지 않은 부분: ${scan.uncheckedParts.slice(0, 5).join(', ')}`);
  if (!pick.length && scan.uncheckedParts) throw new Error(`가릴 개인정보를 찾지 못했지만, 열어 보지 못한 개체 ${scan.uncheckedParts.length}개는 확인하지 못했습니다: ${scan.uncheckedParts.slice(0, 5).join(', ')}`);
  if (!pick.length) throw new Error('가릴 개인정보가 없어요');
  const ext = extOf(path);
  if (CFB_HWP.has(ext)) pick = pick.map((it) => ({ ...it, masked: sameLength(it.value, it.masked) })); // 글자 수를 바꿀 수 없다
  // 긴 값부터 바꾼다 (짧은 값이 긴 값의 일부일 때 먼저 바뀌어 긴 값을 못 찾지 않게)
  const pairs = [...pick].sort((a, b) => b.value.length - a.value.length).map((it) => [it.value, it.masked]);
  let engine = 'file'; let replaced = 0;
  const counts = new Map(pairs.map(([v]) => [v, 0]));
  const notes = []; let formulas = 0; let unchecked = 0; const existed = existsSync(output);
  const add = (more) => { for (const [v, n] of more) { counts.set(v, (counts.get(v) ?? 0) + n); replaced += n; } };
  try {
    if (ext === 'csv') { add(maskCsv(path, pairs, output)); carryZone(path, output); }
    else if (PACKAGE_EXTS.has(ext) || CFB_HWP.has(ext)) {
      let from = path;
      if (CFB_HWP.has(ext)) {
        // 본문이 암호로 바뀐 것(배포용)과 옛 형식은 엔진으로 풀어 쓴 뒤에
        const buf = readFileSync(path);
        if (!isCfb(buf) || isLockedHwp(readCfb(buf))) {
          if (!await fitsLimits(path)) throw tooBig(basename(path));
          const r = await replaceText(path, pairs, { output, engine: 'file' }); engine = r.engine; add(pairs.map(([v], i) => [v, r.counts?.[i] ?? 0])); from = output; }
      }
      const r = await maskFile(from, pairs, output);
      add(r.counts); carryZone(path, output);
      formulas = r.formulas; unchecked = r.unknown;
      if (r.formulas) notes.push(`결과가 개인정보인 수식 ${r.formulas}칸은 가린 글로 바꿨습니다 (수식을 두면 다시 계산할 때 원래 번호가 나옵니다)`);
      if (r.unknown) notes.push(`저장된 결과가 없는 수식 ${r.unknown}칸은 확인하지 못했습니다. Excel에서 열어 저장한 뒤 다시 찾아보세요`);
    } else {
      const r = await replaceText(path, pairs, { output, engine: 'auto' });
      engine = r.engine; add(pairs.map(([v], i) => [v, r.counts?.[i] ?? 0]));
    }
  } catch (e) {
    if (!existed) rmSync(output, { force: true }); // 덜 가린 사본을 남기지 않는다
    throw e;
  }
  // 확인: 가린 사본을 다시 읽어 고른 값이 어디에 남았는지
  const left = new Map(pick.map((it) => [it.value, []]));
  const find = makeFinder(pairs);
  for (const s of await documentSections(output)) for (const v of new Set(find(s.text).map((h) => h.value))) left.get(v).push(s.where);
  const checked = await checkFile(output, pairs);
  for (const [v, parts] of checked.left) left.set(v, [...new Set([...left.get(v), ...parts])]);
  if (checked.unread.length) { unchecked += checked.unread.length; notes.push(uncheckedNote(checked.unread)); }
  const body = bodyShut(checked.unread); if (body.bodyUnchecked) notes.unshift(BODY_NOTE);
  const remaining = pick.filter((it) => left.get(it.value).length).map(({ type, label, value, masked }) => ({ type, label, value, masked, where: left.get(value).join(', ') }));
  return {
    output, engine, replaced,
    items: pick.map((it) => ({ type: it.type, label: it.label, value: it.value, masked: it.masked, count: counts.get(it.value) ?? 0 })),
    remaining, notes, ...(formulas ? { formulas } : {}), ...(unchecked ? { unchecked } : {}), ...(checked.unread.length ? { uncheckedParts: checked.unread } : {}), ...body,
  };
}
