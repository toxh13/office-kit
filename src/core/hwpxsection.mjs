// hwpxsection.mjs — HWPX 구역 XML을 그대로 들여다보고, 엔진이 잘못 쓴 누름틀 자리를 바로잡는다 (동기).
// rhwp 엔진이 알려 주지 않는 것: 본문 밖의 글(머리말·각주 …)이 어디까지 있는지, 변경 추적이 들어 있는지
import { crc32, deflateRawSync, inflateRawSync } from 'node:zlib';
import { guideOf } from './hwpfields.mjs';
import { markHints } from './hwprecords.mjs';

/** ZIP 바이트에서 이름이 맞는 파일들 [{ name, text }] — 암호·손상된 항목은 건너뛴다 */
function zipTexts(bytes, wanted) {
  const b = Buffer.from(bytes.buffer ?? bytes, bytes.byteOffset ?? 0, bytes.byteLength);
  let end = b.length - 22;
  while (end >= 0 && b.readUInt32LE(end) !== 0x06054b50) end--;
  if (end < 0) return [];
  const out = [];
  let at = b.readUInt32LE(end + 16);
  for (let i = b.readUInt16LE(end + 10); i > 0 && at + 46 <= b.length && b.readUInt32LE(at) === 0x02014b50; i--) {
    const name = b.toString('utf8', at + 46, at + 46 + b.readUInt16LE(at + 28));
    if (wanted.test(name)) {
      try {
        const local = b.readUInt32LE(at + 42);
        const from = local + 30 + b.readUInt16LE(local + 26) + b.readUInt16LE(local + 28);
        const data = b.subarray(from, from + b.readUInt32LE(at + 20));
        out.push({ name, text: (b.readUInt16LE(at + 10) ? inflateRawSync(data) : data).toString('utf8') });
      } catch { /* 읽을 수 없는 항목 */ }
    }
    at += 46 + b.readUInt16LE(at + 28) + b.readUInt16LE(at + 30) + b.readUInt16LE(at + 32);
  }
  return out;
}

const SECTION = /^Contents\/section\d+\.xml$/i;
const bySection = (a, b) => { const no = (f) => Number(/(\d+)\.xml$/.exec(f.name)?.[1]); return no(a) - no(b); };
/** ZIP 바이트에서 이름이 맞는 파일을 (구역 순서로) edit(글)로 고친 새 ZIP (바뀐 것이 없으면 그대로) */
function editZipTexts(bytes, wanted, edit) {
  const texts = new Map(zipTexts(bytes, wanted).sort(bySection).map((f) => [f.name, [f.text, edit(f.text)]]).filter(([, [a, b]]) => a !== b));
  if (!texts.size) return bytes;
  const b = Buffer.from(bytes.buffer ?? bytes, bytes.byteOffset ?? 0, bytes.byteLength);
  let end = b.length - 22;
  while (b.readUInt32LE(end) !== 0x06054b50) end--;
  const files = []; const list = []; let size = 0;
  for (let i = b.readUInt16LE(end + 10), at = b.readUInt32LE(end + 16); i > 0; i--) {
    const names = b.readUInt16LE(at + 28); const next = at + 46 + names + b.readUInt16LE(at + 30) + b.readUInt16LE(at + 32);
    const dir = Buffer.from(b.subarray(at, next)); const name = b.toString('utf8', at + 46, at + 46 + names);
    const local = b.readUInt32LE(at + 42);
    const from = local + 30 + b.readUInt16LE(local + 26) + b.readUInt16LE(local + 28);
    let data = b.subarray(from, from + b.readUInt32LE(at + 20));
    if (texts.has(name)) {
      const plain = Buffer.from(texts.get(name)[1], 'utf8'); data = deflateRawSync(plain);
      dir.writeUInt16LE(8, 10); dir.writeUInt32LE(crc32(plain), 16); dir.writeUInt32LE(data.length, 20); dir.writeUInt32LE(plain.length, 24);
    }
    dir.writeUInt16LE(dir.readUInt16LE(8) & ~8, 8); // 크기를 머리에 적으므로 '뒤에 적음' 표시를 끈다
    dir.writeUInt32LE(size, 42);
    // 파일 머리 = 목록 항목의 6~32바이트와 같은 순서
    const head = Buffer.alloc(30); head.writeUInt32LE(0x04034b50, 0); dir.copy(head, 4, 6, 30);
    const file = Buffer.concat([head, dir.subarray(46, 46 + names), data]);
    files.push(file); list.push(dir); size += file.length; at = next;
  }
  const dirs = Buffer.concat(list); const tail = Buffer.from(b.subarray(end));
  tail.writeUInt32LE(dirs.length, 12); tail.writeUInt32LE(size, 16);
  return new Uint8Array(Buffer.concat([...files, dirs, tail]));
}

const isZip = (bytes) => bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b;

/** HWPX 바이트 → 구역 XML들 (구역 순서) */
export function sectionXmls(bytes) {
  return zipTexts(bytes, SECTION).sort(bySection).map((f) => f.text);
}

// rhwp는 변경 추적 표시를 읽지 않아, 저장하면 표시가 사라지고 지운 글이 보통 글로 되살아난다
export const TRACKED_MESSAGE = '변경 추적(넣은 글·지운 글 표시)이 든 HWPX 문서라 저장하지 않았습니다. 그대로 저장하면 표시가 사라지고 지운 글이 되살아납니다 — 한글에서 변경 내용을 모두 적용하거나 취소한 뒤 다시 하세요';
/** 편집기에서 열 때 알림 띠 */
export const TRACKED_OPEN = '변경 추적(넣은 글·지운 글 표시)이 든 문서라 읽기 전용으로 열었습니다. 지운 글도 보통 글처럼 보입니다. 고치려면 한글에서 변경 내용을 모두 적용하거나 취소한 뒤 다시 여세요';
export const TRACKED_NOTE = '변경 추적이 든 문서라 지운 글도 보통 글처럼 섞여 있습니다';
/** HWPX 바이트에 변경 추적이 들었는지 */
export const isTrackedHwpx = (bytes) => isZip(bytes)
  && sectionXmls(bytes).some((x) => /<(?:[\w-]+:)?(?:insert|delete)Begin\b/.test(x));

const WHERE = { header: '머리말', footer: '꼬리말', footNote: '각주', endNote: '미주', hiddenComment: '숨은 설명', caption: '캡션' };
const ENTITY = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
const unescape = (s) => s.replace(/&(?:#x([\da-f]+)|#(\d+)|(\w+));/gi, (m, h, d, n) => {
  if (n) return ENTITY[n] ?? m;
  try { return String.fromCodePoint(h ? parseInt(h, 16) : Number(d)); } catch { return m; }
});
const escape = (s) => s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]);
const attr = (s, name) => { const m = new RegExp(`\\s${name}="([^"]*)"`).exec(s); return m ? unescape(m[1]) : ''; };

// 엔진의 글에서 자동 번호는 빈칸 한 글자로 보이고, 다른 개체는 자리를 차지하지 않는다
export const NUMBER = '\ufffc';
export const OBJECT = '\ufffb';

/**
 * 본문 밖의 글 [{ where, paras: [{ text, ok }], fields: [누름틀 이름] }]
 * ok = 엔진이 고칠 수 있는 자리. 머리말·각주 안의 표·글상자, 표 칸 안의 각주, 같은 종류의 두 번째 머리말, 캡션, 숨은 설명·메모는 고칠 수 없다.
 * 자동 번호(쪽 번호 등) 자리는 NUMBER, 그 밖의 개체 자리는 OBJECT로 둔다.
 */
export function scanSections(xmls) {
  const out = [];
  for (const xml of xmls) {
    const seen = new Set(); // 이 구역에서 이미 나온 머리말 종류
    const boxes = []; // 지금 들어와 있는 머리말·각주 … { part, depth, ok, tag }
    const paras = []; // 열린 문단 (바깥 → 안)
    let depth = 0; let inText = 0;
    for (const m of xml.matchAll(/<(\/?)(?:[\w-]+:)?([\w-]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>|([^<]+)/g)) {
      const [, close, tag, attrs, empty, chars] = m;
      const box = boxes.at(-1); const para = paras.at(-1);
      if (chars !== undefined) { if (inText && para) para.text += unescape(chars); continue; }
      const memo = tag === 'fieldBegin' && attr(attrs, 'type') === 'MEMO';
      if (WHERE[tag] || memo || (close && box?.tag === tag)) {
        if (close) { if (box?.tag === tag) boxes.pop(); continue; }
        if (empty) continue;
        const kind = `${tag}/${attr(attrs, 'applyPageType')}`;
        const first = !seen.has(kind);
        if (tag === 'header' || tag === 'footer') seen.add(kind);
        const ok = depth === 0 && !memo && tag !== 'hiddenComment' && tag !== 'caption' && (first || tag.endsWith('Note'));
        const part = { where: memo ? '메모' : WHERE[tag], paras: [], fields: [] };
        out.push(part); boxes.push({ part, depth, ok, tag });
      } else if (tag === 'subList') { if (!empty) depth += close ? -1 : 1; }
      else if (tag === 'p') {
        if (close) paras.pop();
        else if (!empty) {
          const np = { text: '', ok: !!box && box.ok && depth === box.depth + 1 };
          box?.part.paras.push(np); paras.push(np);
        }
      } else if (tag === 't') { if (!empty) inText += close ? -1 : 1; }
      else if (!para || close) continue;
      else if (inText) {
        if (tag === 'tab') para.text += '\t';
        else if (tag === 'lineBreak') para.text += '\n';
        else if (tag === 'nbSpace' || tag === 'fwSpace') para.text += ' ';
        else if (tag === 'hyphen') para.text += '-';
      } else if (tag === 'autoNum') para.text += NUMBER;
      else if (tag === 'ctrl' || tag === 'tbl' || tag === 'pic' || tag === 'equation') para.text += OBJECT;
      if (tag === 'fieldBegin' && box && attr(attrs, 'type') === 'CLICK_HERE') box.part.fields.push(attr(attrs, 'name'));
    }
  }
  return out;
}

// ── 문단을 조각으로 ──────────────────────────────────────

/**
 * 구역 XML들 → 문서 순서대로 모든 문단 [{ aside, far, toks }] (표 칸·글상자·각주 안 문단은 품은 문단 바로 뒤). aside = 본문 밖, far = 엔진이 닿지 않는 자리 (scanSections의 !ok)
 * toks: 글자 { c, s, x? } · 자동 번호 { c: NUMBER, sig, s } · 누름틀 표시 { mark: 'Begin' | 'End', no, name, type, sig, s } · 그 밖의 개체 { sig, tag, s }
 *   s = 글자 모양 번호, x = 글이 아니라 태그로 적힌 글자(탭·줄바꿈·묶음 빈칸), sig = 개체를 알아보는 값
 * (at·to·text·run은 arrange가 쓰는 XML 안의 자리)
 */
export const readParagraphs = (xmls) => xmls.flatMap((xml) => walk(xml));

const X_CHAR = { tab: '\t', lineBreak: '\n', nbSpace: ' ', fwSpace: ' ', hyphen: '-' };
function walk(xml) {
  const out = []; const stack = []; const paras = []; const boxes = []; const seen = new Set(); let depth = 0; let text = null;
  const TAG = /<(\/?)((?:[\w-]+:)?)([\w-]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>|([^<]+)/g;
  for (let m = TAG.exec(xml); m; m = TAG.exec(xml)) {
    const [all, close, ns, tag, attrs, empty, chars] = m; const para = paras.at(-1);
    if (chars !== undefined) {
      if (text) for (const c of chars.matchAll(/&[^;]+;|[\s\S]/gu)) para.toks.push({ c: c[0].length > 2 ? unescape(c[0]) : c[0], s: text.run.style, at: m.index + c.index, to: m.index + c.index + c[0].length, text, first: !text.used++ });
      continue;
    }
    const to = m.index + all.length;
    if (close) {
      const el = stack.pop();
      if (el?.box) boxes.pop();
      if (tag === 'subList') depth--;
      if (tag === 'p') { paras.pop(); if (el?.p) el.p.to = to; }
      else if (tag === 't' && text) { text.end = to; text = null; }
      else if (tag === 'run' && para?.run) para.run.end = m.index;
      if (el?.item) el.item.to = to;
      continue;
    }
    const parent = stack.at(-1);
    if (tag === 'stringParam' && attr(attrs, 'name') === 'Command' && !empty) { const f = stack.findLast((e) => e.tag === 'ctrl')?.item; if (f?.mark) f.guide = guideOf(unescape(xml.slice(to, xml.indexOf('<', to)))); }
    const el = { tag, box: false, item: null };
    if (tag === 'p') { const box = boxes.at(-1); const p = { aside: !!box, far: !!box && !(box.ok && depth === box.depth + 1), memo: boxes.some((b) => b.memo), toks: [], run: null, from: m.index, to }; el.p = p; out.push(p); if (!empty) paras.push(p); }
    else if (tag === 'run' && para) para.run = { from: m.index, open: all, close: `</${ns}run>`, style: attr(attrs, 'charPrIDRef'), end: to };
    else if (text) { if (X_CHAR[tag]) para.toks.push({ c: X_CHAR[tag], s: text.run.style, x: true, at: m.index, to, text, first: !text.used++ }); }
    else if (tag === 't') { if (!empty && para?.run) text = { from: m.index, open: all, close: `</${ns}t>`, end: 0, used: 0, run: para.run }; }
    else if (parent?.tag === 'run' && tag !== 'secPr' && para) {
      el.item = { sig: tag + attrs, tag, kind: kindOf(tag), s: para.run.style, from: m.index, to, run: para.run };
      if (tag !== 'ctrl') para.toks.push(el.item);
    } else if (parent?.tag === 'ctrl' && parent.item && !parent.used) {
      parent.used = true;
      Object.assign(parent.item, { sig: tag + attrs, tag, kind: kindOf(tag) });
      if (tag === 'autoNum') parent.item.c = NUMBER;
      if (tag === 'fieldBegin') Object.assign(parent.item, { mark: 'Begin', no: attr(attrs, 'id'), name: attr(attrs, 'name'), type: attr(attrs, 'type') });
      if (tag === 'fieldEnd') Object.assign(parent.item, { mark: 'End', no: attr(attrs, 'beginIDRef') });
      para.toks.push(parent.item);
    }
    if (empty) continue;
    if (tag === 'subList') depth++;
    const memo = tag === 'fieldBegin' && attr(attrs, 'type') === 'MEMO';
    if (WHERE[tag] || memo) {
      const kind = `${tag}/${attr(attrs, 'applyPageType')}`;
      el.box = true; boxes.push({ depth, memo, ok: depth === 0 && !memo && tag !== 'hiddenComment' && tag !== 'caption' && (tag.endsWith('Note') || !seen.has(kind)) }); seen.add(kind);
    }
    stack.push(el);
  }
  return out;
}

// XML의 개체 이름 → .hwp의 종류 (hwprecords.mjs의 kind와 같게)
const KIND = {
  tbl: 'tbl', equation: 'eqed', footNote: 'fn', endNote: 'en', header: 'head', footer: 'foot', autoNum: 'atno', newNum: 'nwno', pageNum: 'pgnp', pageHiding: 'pghd', pageNumCtrl: 'pgct',
  bookmark: 'bokm', colPr: 'cold', indexmark: 'idxm', compose: 'tcps', dutmal: 'tdut', hiddenComment: 'tcmt', edit: 'form', btn: 'form', radioBtn: 'form', checkBtn: 'form', comboBox: 'form', listBox: 'form', scrollBar: 'form',
};
const kindOf = (tag) => KIND[tag] ?? 'gso';

const keyOf = (t, loose) => (t.mark ? `${t.mark}/${loose ? `${t.type ?? ''}/${t.name ?? ''}` : t.no}` : loose ? t.kind : t.sig);
// 견줄 글자: 빈칸 종류는 가리지 않는다. 한글의 전용 문자(①② 네모 숫자 등)는 HWPX와 .hwp의 번호가 다르다
export const plainChar = (c) => (/\s/.test(c) ? ' ' : c.codePointAt(0) >= 0xf0000 ? String.fromCodePoint(c.codePointAt(0) - 0xe6000) : c);
/** 두 문단의 조각이 같은지: 글자, 그리고 개체·표시의 종류와 차례와 자리 (번호·식별자는 다시 열면 바뀔 수 있어 둘 다 그대로일 때만 견준다) */
export function sameParagraph(a, b) {
  if (a.length !== b.length) return false;
  const ids = (toks) => toks.filter((t) => t.sig && !t.mark).map((t) => t.sig).sort().join('\n');
  const loose = ids(a) !== ids(b);
  return a.every((t, i) => (t.sig ? !!b[i].sig && keyOf(t, loose || !!t.mark) === keyOf(b[i], loose || !!t.mark) : !b[i].sig && plainChar(t.c) === plainChar(b[i].c)));
}

/**
 * 엔진이 쓴 HWPX에서 개체·누름틀 표시가 어긋난 문단을 바로잡는다. want: 문단 차례(readParagraphs) → 있어야 할 toks
 * → { bytes, failed: [바로잡지 못한 문단] }. 글을 넣으면 엔진은 그 문단의 표시와 개체를 앞이나 뒤로 몰아 쓴다 (글은 맞다)
 */
export function arrange(bytes, want) {
  const failed = []; let base = 0;
  const out = editZipTexts(bytes, SECTION, (xml) => {
    let count = 0;
    for (let pass = 0; ; pass++) {
      const paras = walk(xml); count = paras.length;
      const wrong = paras.map((p, i) => ({ p, i: base + i, toks: want.get(base + i) })).filter((x) => x.toks && !sameParagraph(x.toks, x.p.toks));
      // 안쪽 문단부터: 표를 옮기며 그 칸의 고침을 덮지 않게, 서로 품은 것은 다음 번에
      const edits = []; const done = [];
      for (const { p, toks } of wrong.reverse()) {
        if (done.some((q) => q.from >= p.from && q.to <= p.to)) continue;
        const e = rearranged(xml, p, toks);
        if (e) { edits.push(...e); done.push(p); }
      }
      if (!edits.length || pass > 9) { failed.push(...wrong.map((x) => x.i)); break; }
      xml = splice(xml, edits);
    }
    base += count;
    return xml;
  });
  return { bytes: out, failed };
}

// 앞에서부터 한 번에 이어 붙인다. 같은 자리면 넣기가 먼저, 지우기가 나중
function splice(xml, edits) {
  edits.sort((a, b) => a.from - b.from || a.to - b.to);
  let s = ''; let at = 0;
  for (const e of edits) { s += xml.slice(at, e.from) + e.put; at = Math.max(at, e.to); }
  return s + xml.slice(at);
}

/**
 * 있어야 할 글자들(wanted, 번호 포함) ↔ 엔진이 쓴 글자들 → { chars: 남길 글자들, blanks: 지울 빈칸들, gone: 다시 써 넣을 안내문과 빈칸 }. 글이 다르면 null
 * 엔진은 번호를 밀어내면서 제자리에 빈칸을 남기기도 하고, 글을 고친 문단의 안내문을 빠뜨리기도 한다
 */
function matched(wanted, chars) {
  const same = (t, i, k) => k < chars.length && plainChar(chars[k].c) === plainChar(t.c);
  const forks = []; const picks = new Map(); let i = 0; let k = 0;
  for (;;) {
    const t = wanted[i]; let ok = true; let n = 1;
    if (!t) ok = k === chars.length;
    else if (t.sig) { // 번호: 남은 빈칸이 없다고 보고, 틀리면 있다고
      if (picks.get(i) === true) k++; else if (chars[k]?.c === ' ') forks.push({ i, k });
    } else if (t.hint) {
      while (wanted[i + n]?.hint) n++;
      if (picks.get(i) === true) { /* 빠진 안내문 */ } else if (wanted.slice(i, i + n).every((x, j) => same(x, i + j, k + j))) { forks.push({ i, k }); k += n; } else picks.set(i, true);
    } else if (same(t, i, k)) k++; else if (t.c === ' ') picks.set(i, true); else ok = false; // 밀려난 번호가 뒤의 빈칸을 먹기도 한다
    if (ok && !t) break;
    if (ok) { i += n; continue; }
    const back = forks.pop();
    if (!back) return null;
    ({ i, k } = back); for (const x of picks.keys()) if (x > i) picks.delete(x);
    picks.set(i, true);
  }
  const out = { chars: [], blanks: [], gone: new Set() }; k = 0;
  for (i = 0; i < wanted.length; i++) {
    const t = wanted[i]; const picked = picks.get(i) === true;
    if (t.sig) { if (picked) out.blanks.push(chars[k++]); } else if (!t.hint && picked) out.gone.add(t); else if (t.hint && picked) { for (; wanted[i]?.hint; i++) out.gone.add(wanted[i]); i--; } else if (t.hint) { for (; wanted[i]?.hint; i++) out.chars.push(chars[k++]); i--; } else out.chars.push(chars[k++]);
  }
  return out;
}

// 문단 하나의 고침들 [{ from, to, put }]: 개체·표시를 모두 들어낸 뒤 제자리에 다시 넣는다. 글이 다르거나 없는 개체가 있으면 null
function rearranged(xml, p, want) {
  const toks = markHints(want.map((t) => ({ ...t }))); // 엔진이 글로 센 안내문도 쓸 때는 빠뜨릴 수 있다
  const items = p.toks.filter((t) => t.sig); const cuts = items.map((t) => ({ from: t.from, to: t.to, put: '' }));
  const plan = matched(toks.filter((t) => t.c !== undefined), p.toks.filter((t) => !t.sig));
  if (!plan) return null;
  const { chars, gone } = plan;
  for (const t of plan.blanks) cuts.push({ from: t.at, to: t.to, put: '' });
  const pool = new Map();
  const exact = toks.every((t) => !t.sig || t.mark || items.some((x) => x.sig === t.sig)); // want가 .hwp에서 읽은 것이면 개체는 종류와 차례로
  const key = (t) => keyOf(t, !exact && !t.mark);
  for (const t of items) { const k = key(t); if (pool.has(k)) pool.get(k).push(t); else pool.set(k, [t]); }
  const gaps = new Map(); let g = 0; let used = 0;
  for (const t of toks) {
    if (gone.has(t)) {
      const list = gaps.get(g) ?? []; const last = list.at(-1);
      if (last?.text !== undefined && last.s === t.s) last.text += t.c; else list.push({ text: t.c, s: t.s });
      gaps.set(g, list); continue;
    }
    if (!t.sig) { g++; continue; }
    const item = pool.get(key(t))?.shift();
    if (!item) return null;
    used++;
    const list = gaps.get(g) ?? []; list.push({ item, s: t.s }); gaps.set(g, list);
  }
  if (used !== items.length) return null;
  const ns = /<\/([\w-]*:?)run>/.exec((p.run ?? items[0].run).close)[1];
  const puts = [...gaps].map(([k, list]) => {
    const next = chars[k]; const last = chars.at(-1);
    const run = next ? next.text.run : last ? last.text.run : items[0].run;
    const inside = !!next && !next.first;
    const at = next ? (inside ? next.at : next.text.from) : last ? last.text.end : run.end;
    // 개체는 제 글자 모양을 지킨다
    const put = list.map(({ item, s, text }) => { const part = item ? xml.slice(item.from, item.to) : `<${ns}t>${escape(text)}</${ns}t>`; return s === run.style ? part : `${run.close}${run.open.replace(/(\scharPrIDRef=")[^"]*/, (_, a) => a + s)}${part}${run.close}${run.open}`; }).join('');
    return { from: at, to: at, put: inside ? `${next.text.close}${put}${next.text.open}` : put };
  });
  return [...puts, ...cuts];
}
