// partkind.mjs — 문서 안에 든 부품의 정체를 이름이 아니라 내용으로 알아내고, 글이 든 것은 '보이는 글 ↔ 원래 자리'로 펼친다 (개인정보 가리기용)
import { decodeBytes, spliceText, utf16Text } from './csvtext.mjs';
import { isCfb } from './cfb.mjs';
import { unescapeUrl } from './piifind.mjs';

const MEDIA = /\.(?:png|jpe?g|jfif|gif|bmp|tiff?|webp|ico|wdp|hdp|jxr|pcx|pict?|pct|emf|wmf|emz|wmz|svgz|eps|ttf|ttc|otf|odttf|fntdata|woff2?|mp[34]|m4[av]|wav|wma|wmv|avi|mov|mpe?g|mid|midi|ogg|flac|aac|swf|glb|webm|mkv|heic|avif)$/i;
const PICTURE = /\.(?:png|jpe?g|jfif|gif|bmp|tiff?|webp|ico|wdp|hdp|jxr|pcx)$/i;
// 글이 들지 않는 이진 부품: 프린터 설정 등
const QUIET = /(?:^|\/)(?:printerSettings\d*|binaryIndex\d*|customProperty\d*)\.bin$/i;
const MAGIC = [[0, '89504e47'], [0, 'ffd8ff'], [0, '47494638'], [0, '424d'], [0, '49492a00'], [0, '4d4d002a'], [0, '4949bc'], [0, 'd7cdc69a'], [0, '010009000003'], [40, '20454d46'], [0, '4f54544f'], [0, '774f4646'], [0, '774f4632'], [0, '74746366'], [4, '66747970'], [0, '494433'], [0, '52494646']];
// gzip(1f8b)은 넣지 않는다: 그림(emz·wmz·svgz)은 이름으로 알아보고, 그 밖의 .gz는 열지 못한 것으로 알린다
const isZip = (b) => b.length > 4 && b.readUInt32LE(0) === 0x04034b50;

const CONTROL = /[\u0000-\u0008\u000e-\u001f\ufffe\uffff]/;
// 큰 그림을 끝까지 풀어 보지 않게 앞부분만 먼저 본다
function looksLikeText(buf) {
  const head = buf.subarray(0, Math.min(buf.length, 4096) & ~1 || 1);
  if (!head.some((b) => b < 9 || (b > 13 && b < 32))) return true;
  const r = head.includes(0) || head[0] >= 0xfe ? decodeBytes(head) : null;
  if (!r?.encoding.startsWith('utf16') || CONTROL.test(r.text)) return false;
  // BOM이 없으면 이진 내용이 우연히 글자로 읽힌 것일 수 있다: 첫 글자부터 대부분이 영문·한글이어야 한다
  return head[0] >= 0xfe || (/^[\t\r\n -~\u3131-\u318e\uac00-\ud7a3]{2}/.test(r.text) && r.text.length * 0.8 <= r.text.replace(/[^\t\r\n -~\u3131-\u318e\uac00-\ud7a3]/g, '').length);
}
/** XML·HTML·글 파일의 바이트 → { text, encoding, bom } | null(글이 아님). 적혀 있는 인코딩을 따른다 */
export function decodeText(buf) {
  if (!looksLikeText(buf)) return null;
  let r = null;
  const head = buf.subarray(0, 1024).toString('latin1');
  const bom = /^(?:\xef\xbb\xbf|\xff\xfe|\xfe\xff)/.test(head);
  const label = !bom && !head.includes('\0') && (/^\s*<\?xml[^>]*\sencoding=["']([\w-]+)/i.exec(head) ?? /charset\s*=\s*["']?([\w-]+)/i.exec(head))?.[1].toLowerCase();
  if (label && !/^(?:utf-?8|utf-?16.*|us-ascii)$/.test(label)) {
    try {
      const d = new TextDecoder(label === 'ks_c_5601-1987' || label === 'cp949' || label === 'ms949' ? 'euc-kr' : label, { fatal: true });
      if (d.encoding === 'euc-kr') r = { text: d.decode(buf), encoding: 'cp949' };
      else if (/^(?:windows|iso-8859|macintosh|ibm|koi8)/.test(d.encoding)) r = { text: d.decode(buf), encoding: 'single' };
      else if (/^\s*<\?xml/.test(head)) r = { text: d.decode(buf), encoding: 'other' }; // Shift_JIS·GBK 등: XML이면 UTF-8로 고쳐 적을 수 있다
    } catch { /* 적힌 것과 다르다 */ }
  }
  if (!r && buf[0] === 0x3c && buf[1] === 0) r = { text: utf16Text(buf), encoding: 'utf16le' };
  r ??= decodeBytes(buf);
  if (r.encoding === 'unknown') return null;
  return CONTROL.test(r.text) ? null : { ...r, bom };
}

/** 다른 인코딩에서 푼 XML의 선언을 UTF-8로 */
export const utf8Xml = (xml, { encoding }) => (encoding.startsWith('utf8') ? xml : xml.replace(/^(\s*<\?xml[^>]*\sencoding=)(["'])[^"']*\2/, '$1$2UTF-8$2'));

/**
 * 부품의 종류 → { kind: 'none' | 'zip' | 'cfb' | 'media' | 'quiet' | 'xml' | 'html' | 'rtf' | 'mime' | 'text' | 'binary', skip?: 앞에 붙은 바이트 수, text?, encoding? }
 */
export function kindOf(buf, name = '') {
  if (!buf.length) return { kind: 'none' };
  for (const skip of [0, 4]) { // 한글은 개체 앞에 길이 4바이트를 붙인다
    const b = buf.subarray(skip);
    if (isZip(b)) return { kind: 'zip', skip };
    if (isCfb(b)) return { kind: 'cfb', skip };
  }
  if (buf.length === 22 && buf.readUInt32LE(0) === 0x06054b50) return { kind: 'none' }; // 빈 zip
  const t = decodeText(buf);
  const media = !t && (MEDIA.test(name) || MAGIC.some(([at, hex]) => buf.subarray(at, at + 8).toString('hex').startsWith(hex)));
  if (!t) return { kind: media ? 'media' : QUIET.test(name) ? 'quiet' : 'binary' };
  const s = t.text.slice(0, 3000).trimStart();
  if (/^%PDF-/.test(s)) return { kind: 'binary' };
  if (/^\{\\rtf/.test(s)) return { kind: 'rtf', ...t };
  if (/^(?:[\w-]+:[^\n]*\r?\n(?:[ \t][^\n]*\r?\n)*)+/.test(s) && /^MIME-Version:|^Content-Type:/im.test(s)) return { kind: 'mime', ...t };
  if (t.encoding !== 'other' && (/\.(?:html?|xhtml)$/i.test(name) || /<!doctype html|<html[\s>]/i.test(s))) return { kind: 'html', ...t };
  if (/^<[?!\w]/.test(s)) return { kind: /^<\?xml/.test(s) || /\.(?:xml|vml|rels|hpf|rdf|svg|hml|psmdcp|xsl|xsd)$/i.test(name) || /<\/[\w:]+>\s*$/.test(t.text.slice(-200)) ? 'xml' : 'html', ...t };
  return { kind: 'text', ...t };
}

export const HEAD = 0x20000; // 그림은 앞부분에 적힌 정보(찍은 사람 등)만 본다
export const pictureName = (name) => PICTURE.test(name);
/** 앞부분만 봐도 그림인 것이 분명한가 (이름만 그림인 zip·글이 아니다) */
export const isPicture = (head, name) => pictureName(name) && !looksLikeText(head) && kindOf(head, name).kind === 'media';

/** 모르는 머리글 뒤에 zip·복합 파일이 그대로 붙어 있으면 그 부분 (볼 수는 있지만, 머리글을 모르니 고치지는 않는다) */
export function tailOf(buf) {
  const head = buf.subarray(0, 4096);
  const at = [head.indexOf('504b0304', 1, 'hex'), head.indexOf('d0cf11e0a1b11ae1', 1, 'hex')].filter((i) => i > 0).sort((a, b) => a - b)[0];
  return at ? buf.subarray(at) : null;
}

// ── 보이는 글로 펼치기 ──

/** 조각을 모아 글과 원래 자리를 잇는다 */
class View {
  constructor() { this.parts = []; this.segs = new Uint32Array(64); this.count = 0; this.length = 0; } // segs: 조각마다 [펼친 자리, 원래 자리, 길이, 원래 길이]
  add(text, at, raw = text.length) {
    if (!text) return;
    if (this.count * 4 === this.segs.length) { const more = new Uint32Array(this.segs.length * 2); more.set(this.segs); this.segs = more; }
    const i = this.count++ * 4; this.segs[i] = this.length; this.segs[i + 1] = at; this.segs[i + 2] = text.length; this.segs[i + 3] = raw;
    this.parts.push(text); this.length += text.length;
  }
  get text() { return this.parts.join(''); }
  /** 펼친 글의 i번째 글자 → 원래 글의 [자리, 길이] */
  at(i) {
    let lo = 0; let hi = this.count - 1;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (this.segs[mid * 4] <= i) lo = mid; else hi = mid - 1; }
    const [from, at, len, raw] = this.segs.subarray(lo * 4, lo * 4 + 4);
    return len === raw ? [at + i - from, 1] : [at, raw];
  }
}
const ENTITY = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', shy: '', ndash: '–', mdash: '—', hyphen: '‐', period: '.', commat: '@', colon: ':' };
const entity = (e) => { try { return e[0] === '#' ? String.fromCodePoint(/^#x/i.test(e) ? parseInt(e.slice(2), 16) : Number(e.slice(1))) : ENTITY[e.toLowerCase()] ?? ' '; } catch { return ' '; } };
const MARKUP = /<!--([\s\S]*?)-->|<!\[CDATA\[([\s\S]*?)\]\]>|<[?!][^>]*>|<(\/?)([^\s<>/!?]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>|&(#x?[0-9a-f]+|\w+);|[^<&]+|[<&]/gi;
// 글 중간에 끼어도 글이 이어지는 요소 (그 밖의 요소는 줄이 나뉜다)
const INLINE_HTML = /^(?:a|abbr|b|bdi|bdo|big|cite|code|del|em|font|i|ins|kbd|label|mark|nobr|q|s|samp|small|span|strike|strong|sub|sup|tt|u|var|wbr|o:p)$/;
const INLINE_XML = new Set(['r', 't', 'rPr', 'delText', 'hyperlink', 'smartTag', 'ins', 'del', 'moveFrom', 'moveTo', 'sdt', 'sdtContent', 'proofErr', 'bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'permStart', 'permEnd',
  'lastRenderedPageBreak', 'softHyphen', 'noBreakHyphen', 'fldSimple', 'run', 'markpenBegin', 'markpenEnd', 'titleMark', 'insertBegin', 'insertEnd', 'deleteBegin', 'deleteEnd', 'ctrl', 'fieldBegin', 'fieldEnd', 'bookmark', 'indexmark', 'hiddenComment', 'span', 'a', 's', 'b', 'i', 'u']);
const SPACE_XML = new Set(['fwSpace', 'nbSpace', 's']);

const PIECES = 200_000;
/** XML·HTML의 글: 서식 때문에 나뉜 글을 잇고, 설명(comment)·CDATA도 넣는다. 큰 것은 줄이 나뉘는 곳에서 끊어 여럿으로 (메모리) */
function* flattenMarkup(raw, html) {
  let v = new View(); const cut = () => { const out = v; v = new View(); return out; }; let props = 0; // 서식 묶음(rPr 등)과 수식 안: 글이 아니다
  for (const m of raw.matchAll(MARKUP)) {
    const [all, comment, cdata, close, tag, attrs, self, ent] = m;
    if (comment !== undefined || cdata !== undefined) { const at = m.index + (comment !== undefined ? 4 : 9); if (comment !== undefined) v.add('\n', m.index, 0); v.add(comment ?? cdata, at); if (comment !== undefined) v.add('\n', m.index, 0); continue; }
    if (tag) {
      if (html) { if (!INLINE_HTML.test(tag.toLowerCase())) { v.add('\n', m.index, all.length); if (v.count > PIECES) yield cut(); } continue; }
      const el = tag.slice(tag.indexOf(':') + 1);
      if (/^(?:[a-z]\w*Pr|f|fmla|formula\d?|definedName|\w+Formula)$/.test(el)) { if (!self) props = Math.max(0, props + (close ? -1 : 1)); continue; }
      if (props) continue;
      if (el === 'noBreakHyphen') v.add('-', m.index, all.length);
      else if (SPACE_XML.has(el) && !close) v.add(' ', m.index, all.length);
      else if (!INLINE_XML.has(el)) { v.add('\n', m.index, all.length); if (v.count > PIECES) yield cut(); }
      continue;
    }
    if (all[0] === '<' && all.length > 1) continue; // 선언
    if (props) continue;
    if (ent) v.add(entity(ent), m.index, all.length); else v.add(all, m.index);
  }
  yield v;
}
function flattenRtf(raw) {
  const v = new View();
  for (const m of raw.matchAll(/\\'([0-9a-f]{2})|\\u(-?\d+) ?(?:\\'[0-9a-f]{2}|[^\\{}])?|\\([a-z]+)(-?\d+)? ?|\\([^a-z])|[{}\r\n]|[^\\{}\r\n]+/gi)) {
    const [all, hex, uni, word, , sym] = m;
    if (hex) v.add(parseInt(hex, 16) < 128 ? String.fromCharCode(parseInt(hex, 16)) : '\ufffd', m.index, all.length);
    else if (uni) v.add(String.fromCharCode(Number(uni) & 0xffff), m.index, all.length);
    else if (word) { if (/^(?:par|pard|line|cell|row|tab|sect|page)$/.test(word)) v.add('\n', m.index, all.length); } else if (sym) { if (sym === '_') v.add('-', m.index, 2); else if (sym === '~') v.add(' ', m.index, 2); else if (/[\\{}]/.test(sym)) v.add(sym, m.index, 2); } else if (!/^[{}\r\n]$/.test(all)) v.add(all, m.index);
  }
  return v;
}
/** quoted-printable (웹 보관 파일 .mht) */
function flattenQp(raw) {
  const v = new View();
  for (const m of raw.matchAll(/=\r?\n|=([0-9a-f]{2})|[^=]+|=/gi)) if (m[1]) v.add(parseInt(m[1], 16) < 128 ? String.fromCharCode(parseInt(m[1], 16)) : '\ufffd', m.index, 3); else if (!/^=\r?\n$/.test(m[0])) v.add(m[0], m.index);
  return v;
}
function flattenUrl(raw) {
  const v = new View();
  for (const m of raw.matchAll(/%([2-7][0-9a-f])|[^%]+|%/gi)) if (m[1]) v.add(String.fromCharCode(parseInt(m[1], 16)), m.index, 3); else v.add(m[0], m.index);
  return v;
}
const compose = (outer, inner) => ({ text: inner.text, at: (i) => { const [a, n] = inner.at(i); const [s] = outer.at(a); const [e, m] = outer.at(a + n - 1); return [s, e + m - s]; } });
const same = (text) => ({ text, at: (i) => [i, 1] });

/** 종류마다 찾아볼 글들을 차례로: { text, at(i) → [원래 자리, 길이] } */
export function* viewsOf({ kind, text }) {
  if (kind === 'xml') yield* flattenMarkup(text, false);
  else {
    yield same(text);
    if (kind === 'html') yield* flattenMarkup(text, true);
    if (kind === 'rtf') yield flattenRtf(text);
    if (kind === 'mime') { const qp = flattenQp(text); yield qp; for (const v of flattenMarkup(qp.text, true)) yield compose(qp, v); }
  }
  if (kind !== 'xml' && /%[2-7][0-9a-f]/i.test(text)) yield flattenUrl(text);
}
/** 글로 다 읽을 수 없는 것이 섞였는가: 안에 그림 말고 다른 파일이 든 rtf·mht */
export const hasOpaque = ({ kind, text }) => (kind === 'rtf' && /\\objdata|\\bin\d/.test(text))
  || (kind === 'mime' && text.split(/\r?\n--/).some((p) => /content-transfer-encoding:\s*base64/i.test(p) && !/content-type:\s*(?:image|font)\//i.test(p)));

/** 찾은 자리의 글자를 '*'로 → [{ at, length, text }] (겹치지 않게, 앞에서부터) */
export function starEdits(views, find, onHit) {
  const edits = new Map(); const done = new Set();
  for (const v of views) {
    for (const h of find(v.text)) {
      const spots = h.stars.map((i) => v.at(h.at + i));
      const key = spots.map(([a]) => a).join();
      if (done.has(key)) continue;
      done.add(key); onHit(h.value);
      for (const [at, length] of spots) edits.set(at, { at, length, text: '*' });
    }
  }
  return [...edits.values()].sort((a, b) => a.at - b.at);
}
/** 글 파일(html·rtf·txt …)의 바이트에서 가린다 → 새 바이트 | null(바꿀 것 없음) */
export function starBytes(buf, k, find, onHit) {
  const edits = starEdits(viewsOf(k), find, onHit);
  return edits.length ? spliceText(buf, edits, k) : null;
}
/** 부품에서 볼 글 가운데 keep인 줄들 (찾기용): 링크 속 %40도 풀어서 */
export function linesOf(k, keep) {
  const out = [];
  for (const v of viewsOf(k)) for (const l of v.text.split(/\r?\n/)) if (keep(l)) { out.push(l); if (/%[2-7][0-9a-f]/i.test(l)) out.push(unescapeUrl(l)); }
  return out;
}
