// hwp.mjs — 한컴오피스 없이 HWP/HWPX를 읽고 쓰는 래퍼.
// HOP(golbin/hop)이 내부에서 쓰는 rhwp 엔진(@rhwp/core, WASM)을 Node에서 직접 호출한다.
//
// 번호 규칙 (inspect·편집 공통, 모두 1부터):
//   문단 n — 모든 구역의 본문 문단을 문서 순서대로 이어 센 번호 (구역 1의 문단 다음에 구역 2의 문단).
//           표 칸·머리말·꼬리말·각주 안 문단은 세지 않는다. 표가 든 문단도 문단 하나로 센다.
//   표 n   — 본문에 놓인 표를 문서 순서대로 센 번호 (표 안의 표는 제외). 행·열도 1부터, 병합 칸은 왼쪽 위 칸 번호로.
import { readFileSync } from 'node:fs';
import { extname } from 'node:path';
import { createRequire } from 'node:module';
import { initSync, HwpDocument, version as engineVersion } from '@rhwp/core';
import { carryZone, copyFileAtomic, sameFile, writeFileAtomic } from './atomic.mjs';
import { charsOf, fieldsOf, fillHow, fillToks, guideOf, insertSpot, lead, openFields, piled, replaceToks } from './hwpfields.mjs';
import { hwpParagraphs, markHints } from './hwprecords.mjs';
import { arrange, isTrackedHwpx, NUMBER, plainChar, readParagraphs, sameParagraph, scanSections, sectionXmls, TRACKED_MESSAGE } from './hwpxsection.mjs';
import { planPairs } from './pairs.mjs';
import { cleanText } from './text.mjs';

const require = createRequire(import.meta.url);
initSync({ module: readFileSync(require.resolve('@rhwp/core/rhwp_bg.wasm')) });

export { engineVersion, HwpDocument };

// rhwp는 대부분 JSON 문자열을 돌려주고, 실패하면 {"ok":false,...}나 예외를 낸다.
function call(result, what) {
  if (typeof result !== 'string') return result;
  let parsed;
  try { parsed = JSON.parse(result); } catch { return result; }
  if (parsed && parsed.ok === false) throw new Error(`${what} 실패: ${parsed.error ?? result}`);
  return parsed;
}

// 엔진 예외(문자열·JsValue)도 한국어 작업 이름을 붙여 Error로
function engine(fn, what) {
  try { return call(fn(), what); } catch (e) {
    if (e instanceof Error && e.message.startsWith(`${what} 실패`)) throw e;
    throw new Error(`${what} 실패: ${e?.message ?? e}`);
  }
}

// 엔진 JSON: 각주 글의 탭·줄바꿈이 이스케이프되지 않은 채 온다
const looseJson = (s) => JSON.parse(s.replace(/[\x00-\x1f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, '0')}`));

// 묶음 빈칸·고정폭 빈칸도 보통 빈칸으로, 탭·줄바꿈은 그대로 (엔진과 XML의 글을 견줄 때, 길이는 그대로)
const plainSpaces = (s) => s.replace(/[^\S\t\n]/g, ' ');
/** 글에서 찾은 자리들 (겹친 것도, 글자 단위) */
function positions(text, find) {
  const out = []; let last = 0; let n = 0;
  for (let k = text.indexOf(find); k >= 0; k = text.indexOf(find, k + 1)) { n += [...text.slice(last, k)].length; last = k; out.push(n); }
  return out;
}
/** 누름틀이 든 문단의 자리 { sec, para, path } (_paragraphAt의 인자). 모르면 null */
function fieldPlace(f) {
  const at = f.location;
  if (!at || f.startCharIdx === undefined) return null;
  return { sec: at.sectionIndex, para: at.paraIndex, path: at.path?.map((c) => ({ controlIndex: c.controlIndex, cellIndex: c.cellIndex ?? 0, cellParaIndex: c.paraIndex ?? 0 })) ?? null };
}
const keyAt = (sec, para, path) => [sec, para, ...(path ?? []).flatMap((c) => [c.controlIndex, c.cellIndex, c.cellParaIndex])].join();
function placeOf(key) {
  const [sec, para, ...at] = key.split(',').map(Number); const path = [];
  for (let i = 0; i < at.length; i += 3) path.push({ controlIndex: at[i], cellIndex: at[i + 1], cellParaIndex: at[i + 2] });
  return [sec, para, path.length ? path : null];
}
/**
 * 문서의 모든 문단: .hwp로 내보낸 것에서 읽는다 (엔진이 HWPX로 내보내면 안내문이 든 누름틀 뒤의 표시·개체가 밀린다).
 * 엔진이 값으로 보는 안내문(글상자 안의 것 등)은 글로 친다
 */
function structure(doc) {
  const list = hwpParagraphs(doc.exportHwp()); const at = new Map(list.map((q) => [q.key, q]));
  for (const f of call(doc.getFieldList(), '필드 목록')) {
    const place = f.endCharIdx > f.startCharIdx && fieldPlace(f); const q = place && at.get(keyAt(place.sec, place.para, place.path));
    if (!q) continue;
    let on = false;
    for (const t of q.toks) { if (t.no === String(f.fieldId)) on = t.mark === 'Begin'; else if (on) delete t.hint; }
  }
  return list;
}
/** 문서의 문단들과 HWPX의 문단들을 짝짓는다 → 문단마다 HWPX의 차례 (없으면 -1). 메모는 .hwp에, 바탕쪽은 HWPX의 구역에 없다 */
function xmlOrder(list, xs) {
  const out = new Map(); const memo = (q) => q.memo ?? q.key.includes('memo');
  // 엔진은 HWPX의 메모를 .hwp에 옮길 때 구역 끝에 빈 문단을 지어 거기 단다
  const body = list.filter((q) => !q.aside && !q.master).length - xs.filter((x) => !x.aside).length;
  const made = body > 0 ? list.filter((q) => !q.aside && !q.toks.length && list.some((m) => m.key.startsWith(`${q.key},memo`))) : [];
  const same = (f) => {
    const a = list.filter((q) => f(q) && !(body === made.length && made.includes(q))); const b = xs.map((x, i) => ({ x, i })).filter(({ x }) => f(x));
    if (a.length === b.length) a.forEach((q, i) => out.set(q, b[i].i));
  };
  same((q) => !q.aside && !q.master); same((q) => q.aside && !q.far && !q.master); same((q) => q.far && !q.master && !memo(q)); same((q) => !q.master && memo(q));
  return (q) => out.get(q) ?? -1;
}
/** HWPX의 조각들에, 엔진이 안내문으로 본 누름틀(from의 hint)의 글을 안내문으로 표시한다 */
function withHints(toks, from) {
  const empty = new Set(); from.forEach((t, i) => { if (t.mark === 'Begin' && from[i + 1]?.hint) empty.add(t.no); });
  let on = false;
  return toks.map((t) => { if (t.mark) on = t.mark === 'Begin' && empty.has(t.no); return on && t.c !== undefined && !t.sig ? { ...t, hint: true } : t; });
}
/** 같은 일을 하되 엔진에서 보이는 글(q)과 맞게: 누름틀을 놓친 문단에서는 안내문도 글로 센다 */
function asSeen(toks, q) {
  const seen = shown(q); const plainly = withHints(toks, q.toks);
  if (shown({ toks: plainly }) === seen) return plainly;
  const ids = markHints(toks.map((t) => ({ ...t }))).flatMap((t, i, all) => (t.hint && !all[i - 1].hint ? [i] : []));
  for (let pick = 0; pick < 1 << Math.min(ids.length, 8); pick++) {
    const marked = markHints(toks.map((t) => ({ ...t }))); let group = -1;
    marked.forEach((t, i) => { if (ids.includes(i)) group++; if (t.hint && !(pick >> group & 1)) delete t.hint; });
    if (shown({ toks: marked }) === seen) return marked;
  }
  return markHints(toks.map((t) => ({ ...t }))); // 엔진이 안내문이나 빈칸을 빠뜨린 문단: 파일에 적힌 대로
}
/** .hwp에 없는 것(메모 표시)을 HWPX에서 본 자리에 보탠다 */
function withExtras(toks, xs) {
  const have = new Map(); const id = (t) => (t.mark ? `${t.mark}/${t.no}` : t.kind);
  for (const t of toks) if (t.sig) have.set(id(t), (have.get(id(t)) ?? 0) + 1);
  const extra = new Map(); let n = 0;
  for (const t of xs) {
    if (t.sig && !(have.get(id(t)) > 0)) { if (extra.has(n)) extra.get(n).push(t); else extra.set(n, [t]); } else if (t.sig) have.set(id(t), have.get(id(t)) - 1);
    if (t.c !== undefined) n++;
  }
  if (!extra.size) return toks;
  const out = [...(extra.get(0) ?? [])]; n = 0;
  for (const t of toks) { out.push(t); if (t.c !== undefined) out.push(...(extra.get(++n) ?? [])); }
  return out;
}
/** 문단에 누름틀 말고 자리를 지켜야 하는 것이 있는지, 아니면 누름틀이라도 */
const special = (q) => q.toks.some((t) => t.sig);
/** 찾아보기 표시는 문단 안에서 자리를 옮겨도 달라지는 것이 없다 (쪽만 가리킨다): 견줄 때는 맨 뒤로 */
const steady = (toks) => (toks.some((t) => t.kind === 'idxm') ? [...toks.filter((t) => t.kind !== 'idxm'), ...toks.filter((t) => t.kind === 'idxm')] : toks);
const byOrder = (a, b) => { const i = a.order.findIndex((v, k) => v !== b.order[k]); return i < 0 ? a.order.length - b.order.length : a.order[i] - (b.order[i] ?? -1); };
/** 두 누름틀 목록에서 이름·차례·자리·값이 다른 누름틀의 이름들 */
function fieldDiff(a, b) {
  const key = (f) => JSON.stringify([f.name, f.value, f.startCharIdx, f.endCharIdx, fieldPlace(f)]);
  const out = new Set();
  for (let i = 0; i < Math.max(a.length, b.length); i++) if (!a[i] || !b[i] || key(a[i]) !== key(b[i])) out.add((a[i] ?? b[i]).name);
  return out;
}
/** 문서를 한 번 건드렸다 되돌린 뒤 써서 다시 연 것 (손대지 않은 문서를 엔진은 읽은 그대로 내보내기도 한다) */
function rewritten(doc, format) {
  for (let s = 0; s < doc.getSectionCount(); s++) { const n = doc.getParagraphCount(s); call(doc.insertParagraph(s, n), '문단 추가'); call(doc.deleteParagraph(s, n), '문단 지우기'); }
  return new HwpDocument(format === 'hwpx' ? doc.exportHwpx() : doc.exportHwp());
}
// 엔진에서 보이는 글 (번호는 빈칸으로)
const shown = (q) => plainSpaces(charsOf(q.toks).join('').replaceAll(NUMBER, ' '));
/** 본문 밖의 문단 q를 겉보기에 따라 넣는다 (엔진이 닿지 않는 문단은 빼고). 글을 고친 뒤면 옮겨 넣는다 (문서 순서로) */
function look(map, q) {
  if (q.far) return;
  const text = shown(q);
  if (q.look === text) return;
  if (q.look !== undefined) map.set(q.look, map.get(q.look).filter((x) => x !== q));
  q.look = text;
  const list = map.get(text);
  if (!list) map.set(text, [q]);
  else if (list.length && list.at(-1).i > q.i) map.set(text, [...list, q].sort((a, b) => a.i - b.i)); else list.push(q);
}
/** 바꿀 자리가 아주 많은 문단: 사이에 글자 모양·개체·탭이 바뀌지 않는 이웃끼리 한 번에 바꾸도록 묶는다 (고칠 때마다 문단을 다시 짜서 느리다) */
function merged(jobs, toks) {
  const chars = []; const cut = []; // cut[i] = i번째 글자와 그 앞 글자 사이에서 끊기는지
  const hard = (t) => t.sig || t.x;
  let gap = false;
  for (const t of toks) {
    if (t.c === undefined) { gap = true; continue; }
    const prev = chars.at(-1);
    cut.push(gap || hard(t) || (prev && (hard(prev) || prev.s !== t.s)));
    chars.push(t); gap = false;
  }
  const breaks = [0]; chars.forEach((_, i) => breaks.push(breaks[i] + (cut[i] ? 1 : 0)));
  const out = [];
  for (const j of jobs) {
    const a = out.at(-1);
    // a의 첫 글자 다음부터 j의 끝까지 끊긴 곳이 없으면
    if (a && breaks[j.k + j.len] === breaks[a.k + 1]) {
      a.put += chars.slice(a.k + a.len, j.k).map((t) => t.c).join('') + j.put; a.len = j.k + j.len - a.k; a.count++;
    } else out.push({ ...j });
  }
  return out;
}
/** 고치지 않고 남긴 까닭 → 사람에게 보일 말 (n: 칸 이름이나 찾을 글) */
const WHY = {
  number: (n) => `${n} (고치면 같은 문단의 자동 번호가 밀려남)`, object: (n) => `${n} (고치면 같은 문단의 그림·표·각주가 밀려남)`,
  joined: (n) => `${n} (다른 빈 누름틀과 맞붙어 있음)`, nested: (n) => `${n} (겹친 다른 누름틀의 값으로 바뀜)`, wide: (n) => `${n} (여러 문단에 걸친 누름틀)`,
  unsure: (n) => `${n} (자동 번호 자리와 빈칸을 가를 수 없음)`, other: (n) => `${n} (누름틀 자리를 지킬 수 없음)`,
};
/** 양식에서 못 채우는 칸(label)이 닿지 않는 자리여서가 아니라 위 까닭 때문인지 */
export const isRefusal = (label) => Object.values(WHY).some((f) => label.endsWith(f('')));
const whyOf = (q) => { if (piled(fieldsOf(q.toks))) return 'joined'; const t = q.toks.filter((x) => x.sig && !x.mark); return t.some((x) => x.c) ? 'number' : t.length ? 'object' : 'other'; };
const MANY = 20;
const FIELD_LOST = '저장하면 누름틀이나 자동 번호의 자리가 어긋나게 되어 저장하지 않았습니다. 한글에서 직접 고치거나, 다른 형식(.hwpx ↔ .hwp)으로 저장해 보세요';

const countIn = (text, find) => text.split(find).length - 1;

/** 엔진이 고칠 수 없는 자리에 남은 글이 있을 때 결과에 붙이는 안내 (없으면 '') */
export const unreachedNote = (n) => (n > 0 ? `${n}곳은 고칠 수 없는 자리(표·그림 캡션, 머리말·각주 안의 표, 표 칸 안의 각주, 숨은 설명·메모 등)라 그대로 있습니다 — 한글에서 직접 고치세요` : '');

/** 채우기·바꾸기 결과에 붙이는 안내들: 고치지 않고 남긴 것(refused)은 저마다의 까닭으로, 닿지 않는 자리(unreached)는 수로 */
export const leftNotes = ({ refused = [], unreached = 0 }) => [
  ...(refused.length ? [`고치지 않고 그대로 둔 것: ${refused.map((r) => (r.count > 1 ? `${r.label} ×${r.count}` : r.label)).join(', ')} — 한글에서 직접 고치세요`] : []),
  ...(unreached ? [unreachedNote(unreached)] : []),
];

const ALIGN = { left: 'left', center: 'center', right: 'right', justify: 'justify', distribute: 'distribute' };
const ALIGN_KO = { left: '왼쪽', center: '가운데', right: '오른쪽', justify: '양쪽', distribute: '배분' };
const BASE_CHAR = { bold: false, italic: false, underline: false, strikethrough: false, fontSize: 1000, textColor: '#000000' };

// 단위: HWPUNIT = 1/7200인치. 문단 여백·들여쓰기·문단 간격은 rhwp에 HWPUNIT의 2배 값으로 넘긴다 (1pt = 200)
const HU_PER_MM = 7200 / 25.4;
const HU_PER_PX = 7200 / 96; // 엔진이 돌려주는 문단 간격 값(px, 96dpi) → HWPUNIT
const CELL_PAD_TB = Math.round(HU_PER_MM); // 새 표 칸 안 위·아래 여백 1mm
const PARA_PER_MM = HU_PER_MM * 2;
const PARA_PER_PT = 200;
const mmOf = (hu) => Math.round((hu / HU_PER_MM) * 10) / 10;
const pxToMm = (px) => Math.round(((px * 25.4) / 96) * 10) / 10;

export const PAPERS = { A3: [297, 420], A4: [210, 297], A5: [148, 210], B4: [257, 364], B5: [182, 257], Letter: [215.9, 279.4], Legal: [215.9, 355.6] };

// 구역 첫 문단에 있어도 되는(지우면 안 되는) 구조 개체 — 구역·단 정의, 머리말·꼬리말, 쪽 번호 위치 등
const STRUCTURAL = new Set(['secd', 'cold', 'head', 'foot', 'pgnp', 'pghd', 'nwno', 'pgct', 'bokm', 'atno', 'tcps']);
const CONTROL_KO = { tbl: '표', gso: '그림·도형', fn: '각주', en: '미주', eqed: '수식', '': '누름틀·필드' };
// 구조 개체 가운데 문단과 함께 사라지면 알려야 하는 것
const STRUCTURAL_KO = { head: '머리말', foot: '꼬리말', bokm: '책갈피', pgnp: '쪽 번호', nwno: '새 쪽 번호' };

// 사용자 친화 스타일 {bold, italic, underline, size(pt), color, font} → rhwp 글자 속성 (기본값 위에 덮어씀)
function charProps(style = {}) {
  const p = { ...BASE_CHAR };
  for (const k of ['bold', 'italic', 'underline', 'strikethrough']) if (style[k] !== undefined) p[k] = !!style[k];
  if (style.size) p.fontSize = Math.round(style.size * 100);
  if (style.color) p.textColor = style.color;
  return p;
}

function color(c, what = '글자색') {
  const m = /^#?([0-9a-f]{6})$/i.exec(String(c ?? '').trim());
  if (!m) throw new Error(`${what}은 '#rrggbb' 형식이어야 합니다: ${c}`);
  return `#${m[1].toLowerCase()}`;
}

const posInt = (v, what) => {
  if (!Number.isInteger(v) || v < 1) throw new Error(`${what}는 1 이상의 정수여야 합니다: ${v}`);
  return v;
};

/** 그림 바이트에서 형식·픽셀 크기 읽기 (png·jpg·gif·bmp) */
export function imageInfo(buf) {
  const b = Buffer.from(buf);
  if (b.length > 24 && b.readUInt32BE(0) === 0x89504e47) return { ext: 'png', width: b.readUInt32BE(16), height: b.readUInt32BE(20) };
  if (b.length > 10 && b.toString('latin1', 0, 4) === 'GIF8') return { ext: 'gif', width: b.readUInt16LE(6), height: b.readUInt16LE(8) };
  if (b.length > 26 && b.toString('latin1', 0, 2) === 'BM') return { ext: 'bmp', width: Math.abs(b.readInt32LE(18)), height: Math.abs(b.readInt32LE(22)) };
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
    let i = 2;
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) { i++; continue; }
      const marker = b[i + 1];
      if (marker === 0xff) { i++; continue; }
      const len = b.readUInt16BE(i + 2);
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
        return { ext: 'jpg', width: b.readUInt16BE(i + 7), height: b.readUInt16BE(i + 5) };
      }
      i += 2 + len;
    }
  }
  throw new Error('그림 형식을 알 수 없습니다 (png·jpg·jpeg·gif·bmp만 넣을 수 있습니다)');
}

export class Hwp {
  // _kept: 마지막 바꾸기·채우기에서 고치지 않고 남긴 것 [{ what: 찾을 글이나 칸 이름, why }], _held: 그대로 둔 문단마다 찾았던 글자들
  constructor(doc) { this.doc = doc; this._kept = []; this._held = new Map(); }

  /** 빈 문서 만들기 */
  static create() {
    const doc = HwpDocument.createEmpty();
    call(doc.createBlankDocument(), '빈 문서 생성');
    const h = new Hwp(doc);
    h._fresh = true; // 첫 빈 문단을 재사용하기 위한 표시
    return h;
  }

  /** 파일 열기 (.hwp / .hwpx / .hml). 암호 문서는 { password } */
  static open(path, { password } = {}) {
    const bytes = readFileSync(path);
    const h = new Hwp(password ? HwpDocument.openWithPassword(bytes, password) : new HwpDocument(bytes));
    h.tracked = isTrackedHwpx(bytes);
    if (!password) h._source = bytes;
    return h;
  }

  /**
   * 화면(그림)용으로 열기. 줄 배치 정보(lineseg)가 빈 hwpx(rhwp가 만든 hwpx 등)는
   * 표 다음 문단이 겹쳐 그려지므로 hwp로 한 번 거쳐 다시 연다. 표 다음 문단은 표의 바깥 아래 여백만큼 띄운다 (_gapAfterTables).
   * 파일은 바꾸지 않는다.
   */
  static openForView(path, opts) {
    let h = Hwp.open(path, opts);
    if (extname(path).toLowerCase() !== '.hwpx') { h._gapAfterTables(); return h; }
    let empty = 0;
    try { empty = JSON.parse(h.doc.getValidationWarnings()).count ?? 0; } catch {}
    if (empty) {
      try {
        const v = new Hwp(new HwpDocument(h.toBytes('hwp')));
        v.tracked = h.tracked;
        h.close();
        h = v;
      } catch {}
    }
    h._relayoutObjects();
    h._gapAfterTables();
    return h;
  }

  // 표 다음 문단: 한글은 표의 바깥 아래 여백(기본 1mm)만큼 띄우는데 rhwp 0.8.7은 그 여백을 무시하고 표 바로 밑에 붙여 그린다
  // (다음 문단 글자가 표 아래 테두리에 닿거나 겹침). 화면용 사본에서만 다음 문단의 '문단 위 간격'에 그 여백을 더한다.
  // rhwp는 문단 위 간격을 절반으로 그리므로(값 1000 → 6.7px = 500 HWPUNIT) 두 배를 더한다. 파일은 바꾸지 않는다.
  _gapAfterTables() {
    let list = [];
    try { list = this.tables(); } catch { return; }
    if (!list.length) return;
    this._batch(() => {
      for (const t of list) {
        try {
          const tp = JSON.parse(this.doc.getTableProperties(t.section, t.paraIndex, t.controlIndex));
          const gap = Number(tp.outerBottom) || 0;
          if (tp.treatAsChar || tp.textWrap !== 'TopAndBottom' || gap <= 0) continue;
          const next = t.paraIndex + 1;
          if (next >= this.doc.getParagraphCount(t.section)) continue;
          const pp = JSON.parse(this.doc.getParaPropertiesAt(t.section, next, 0));
          const before = Math.round((Number(pp.spacingBefore) || 0) * HU_PER_PX);
          this.doc.applyParaFormat(t.section, next, JSON.stringify({ spacingBefore: before + 2 * gap }));
        } catch {}
      }
    });
  }

  // 글 없이 그림·수식만 든 문단은 줄 정보가 비어 있으면 그려지지 않는다 → 화면용 사본에서 한 글자 넣었다 지워 다시 배치
  _relayoutObjects() {
    const targets = [...this._controlMap()].filter(([, list]) => list.some((c) => c.id === 'gso' || c.id === 'eqed')).map(([g]) => g);
    if (!targets.length) return;
    this._batch(() => {
      for (const g of targets) {
        try {
          const { sec, para } = this.locate(g + 1);
          call(this.doc.insertText(sec, para, 0, ' '), '배치');
          call(this.doc.deleteText(sec, para, 0, 1), '배치');
        } catch {}
      }
    });
  }

  /** 엔진 원본 객체 — 래퍼에 없는 기능(약 400개 메서드)은 여기서 직접 호출 */
  get raw() { return this.doc; }

  info() { return call(this.doc.getDocumentInfo(), '문서 정보'); }
  get pageCount() { return this.doc.pageCount(); }
  get format() { return this.doc.getSourceFormat(); }

  /** 전체 텍스트 (표 셀 포함, 문서 순서대로) */
  text() {
    return call(this.doc.getScanItems(), '텍스트 추출')
      .map((it) => it.text ?? '')
      .join('')
      .replace(/\r\n/g, '\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  _paraText(s, p) {
    const len = this.doc.getParagraphLength(s, p);
    const raw = len ? this.doc.getTextRange(s, p, 0, len) : '';
    try { const j = JSON.parse(raw); return typeof j === 'string' ? j : (j.text ?? raw); } catch { return raw; }
  }

  /** 본문 문단 목록 [{section, index, n, text}] (표 셀 제외). n = 1부터 센 문서 전체 문단 번호 */
  paragraphs() {
    const out = [];
    let n = 0;
    for (let s = 0; s < this.doc.getSectionCount(); s++) {
      for (let p = 0; p < this.doc.getParagraphCount(s); p++) out.push({ section: s, index: p, n: ++n, text: this._paraText(s, p) });
    }
    return out;
  }

  /** 페이지 하나의 텍스트 */
  pageText(page) {
    const t = this.doc.getPageText(page);
    try { return JSON.parse(t); } catch { return t; }
  }

  /** 검색: [{sec, para, charOffset, length, cellContext?}] */
  search(query, { caseSensitive = false, includeCells = true } = {}) {
    return call(this.doc.searchAllText(query, caseSensitive, includeCells), '검색');
  }

  /** 모두 바꾸기 → 바꾼 개수. 영문 대소문자를 구분한다 (Word·Excel·PowerPoint와 같게) */
  replace(find, replacement, { caseSensitive = true } = {}) {
    find = String(find); replacement = cleanText(replacement);
    const all = find && caseSensitive ? this.guarded(() => this._replace(find, replacement)) : call(this.doc.replaceAll(find, replacement, caseSensitive), '바꾸기').count ?? 0;
    if (all) this.dirty = true;
    return all;
  }

  /** 여러 쌍을 차례로 바꾸기 → 쌍마다 바꾼 수. 앞에서 넣은 글은 뒤 쌍이 다시 바꾸지 않는다 */
  replaceAll(pairs) {
    const plan = planPairs(pairs);
    return this.guarded(() => plan.counts(plan.pairs.map(([f, r]) => this.replace(f, r))));
  }

  /**
   * 바꾸기·채우기(fn)를 한 묶음으로 하고, 그 결과를 파일로 써서 다시 열어 본다 (_settle). 누름틀·번호·개체가 자리를 지키지 못한 문단은
   * 처음으로 되돌려 그 문단만 빼고 다시 한다 — 뺀 것은 _kept에 까닭과 함께 남는다
   */
  guarded(fn) {
    if (this._plan) return fn();
    const skip = new Set(); const { dirty } = this;
    let whole = null; // .hwp: 이번에는 바꾸기를 엔진의 replaceAll로, 여기 든 문단의 누름틀은 setFieldValue로
    for (let turn = 0; ; turn++) {
      this._kept = []; this._held = new Map();
      const id = this.doc.saveSnapshot();
      this._plan = { skip: whole ? new Set() : skip, edited: new Set(), whole };
      let ok = false; let bad;
      try {
        const out = this._batch(fn);
        bad = this._settle(id);
        ok = !bad.length;
        if (ok) return out;
      } catch (e) { if (!whole) throw e; } finally {
        this._plan = null;
        if (!ok) { this.doc.restoreSnapshot(id); this.dirty = dirty; }
        try { this.doc.discardSnapshot(id); } catch {}
      }
      if (whole) { whole = null; continue; }
      if (bad.some((i) => skip.has(i))) throw new Error(FIELD_LOST);
      for (const i of bad) skip.add(i);
      if (!turn && String(this.format).toLowerCase() !== 'hwpx') whole = new Set(bad);
    }
  }

  // 문서의 모든 문단 { list, at: 엔진의 자리 → 문단, aside: 겉보기 → 본문 밖 문단들 } (한 묶음 안에서 한 번만 훑고, 고칠 때마다 toks도 같이 고친다)
  _paragraphs() {
    if (this._plan.paras) return this._plan.paras;
    const list = this._memory();
    if (this._isHwpx) {
      const xs = readParagraphs(sectionXmls(this.doc.exportHwpx())); const order = xmlOrder(list, xs);
      for (const q of list) { q.x = order(q); q.before = xs[q.x]?.toks; if (q.before) q.toks = withExtras(q.toks, q.before); }
    }
    list.forEach((q, i) => { q.i = i; });
    const aside = new Map(); for (const q of list) if (q.aside) look(aside, q);
    this._plan.paras = { list, at: new Map(list.filter((q) => !q.aside).map((q) => [q.key, q])), aside };
    // 누름틀의 짝은 고치기 전에 지어 둔다 (글을 넣은 뒤 엔진이 말하는 자리는 믿을 수 없다)
    this._plan.targets = this._fieldTargets(this._plan.paras);
    return this._plan.paras;
  }

  get _isHwpx() { return String(this.format).toLowerCase() === 'hwpx'; }

  /**
   * 메모리의 모든 문단. HWPX에서 엔진이 잘못 읽어 들인 문단(숨은 설명·맞붙은 빈 누름틀 뒤 등)은 파일에 적힌 짜임새로 바로잡는다:
   * 연(또는 _settle이 만든) 파일을 읽은 것과 다르면 그 문단은 파일이 맞다
   */
  _memory() {
    const list = structure(this.doc); const clean = this._isHwpx && (this._settled?.bytes ?? this._source);
    if (!clean) return list;
    const xs = readParagraphs(sectionXmls(clean));
    const match = (a) => { const order = xmlOrder(a, xs); return (q) => xs[order(q)]; };
    const text = (toks) => charsOf(toks.map((t) => ({ ...t, hint: false }))).map((c) => (c === NUMBER ? ' ' : plainChar(c))).join('');
    const truth = (q, x) => (x && (special(q) || special(x)) && !sameParagraph(q.toks, x.toks) ? asSeen(x.toks, q) : null);
    const file = match(list);
    if (list.every((q) => q.master || q.key.includes('memo') || (file(q) && text(q.toks) === text(file(q).toks)))) {
      for (const q of list) q.toks = truth(q, file(q)) ?? q.toks;
      return list;
    }
    // 연 뒤에 다른 것을 고쳤다: 파일을 다시 열어, 그때 잘못 읽힌 모양 그대로인 문단만
    const again = new HwpDocument(clean); let old;
    try { old = structure(again); } finally { again.free(); }
    const sig = (q) => JSON.stringify([q.aside, q.toks.map((t) => t.c ?? (t.mark ? `${t.mark}/${t.no}` : `/${t.kind}`))]);
    const from = match(old); const fixes = new Map();
    for (const q of old) { const toks = from(q) && truth(q, from(q)); const k = sig(q); fixes.set(k, fixes.has(k) && !toks !== !fixes.get(k) ? null : toks); }
    for (const q of list) q.toks = fixes.get(sig(q)) ?? q.toks;
    return list;
  }

  /**
   * 고친 문단을 셈한 것과 견준다: 저장할 형식으로 쓴 것의 글·누름틀·번호·개체의 차례와 자리가 같은지. → 어긋난 문단 번호들
   * 다 맞으면 그것을 다시 연 문서로 갈아 끼운다 (글을 넣은 뒤 엔진 안의 자리는 믿을 수 없다). 고친 문단에 글뿐이면 볼 것이 없다
   */
  _settle(snapshot) {
    const { edited, paras } = this._plan;
    const mine = [...edited].filter(special);
    if (!mine.length) return [];
    const own = this._isHwpx ? 'hwpx' : 'hwp'; let bytes = this.toBytes(own);
    if (own === 'hwpx') {
      const read = () => { const xs = readParagraphs(sectionXmls(bytes)); return (q) => xs[q.x]?.toks; };
      const first = read(); const off = (at) => (q) => q.x >= 0 && special(q) && !(at(q) && sameParagraph(q.toks, at(q)));
      const wrong = paras.list.filter(off(first)); // 손대지 않은 문단도 엔진이 어긋나게 썼으면 바로잡는다
      if (wrong.length) ({ bytes } = arrange(bytes, new Map(wrong.map((q) => [q.x, q.toks]))));
      const now = read(); const lost = paras.list.filter(off(now));
      const bad = mine.filter((q) => q.x < 0 || lost.includes(q));
      if (bad.length) return bad.map((q) => q.i);
      if (lost.some((q) => !(now(q) && sameParagraph(q.before, now(q))))) throw new Error(FIELD_LOST);
    }
    const next = new HwpDocument(bytes);
    let keep = false;
    try {
      const list = own === 'hwpx' ? structure(next) : hwpParagraphs(bytes); const memo = (q) => q.key.includes('memo');
      // 엔진은 글을 고친 .hwp에 메모 내용을 쓰지 못한다 (저장은 하고 lossNote로 알린다)
      if (own === 'hwp' && !list.some(memo)) { const lost = paras.list.filter(memo); if (lost.length) { this._memosLost = lost.length; list.push(...lost); } }
      if (list.length !== paras.list.length) throw new Error(FIELD_LOST);
      // .hwpx의 차례는 위에서 보았다. 바르게 쓴 것을 엔진이 다시 밀어 읽기도 하므로(_memory가 바로잡는다) 글자가 다 있는지만
      const letters = (q) => q.toks.filter((t) => t.c !== undefined && !t.sig && /\S/.test(t.c)).map((t) => plainChar(t.c)).join('');
      const off = (q) => (own === 'hwpx' ? letters(list[q.i]) !== letters(q) : !sameParagraph(steady(list[q.i].toks), steady(q.toks)));
      const bad = mine.filter(off);
      if (bad.length) return bad.map((q) => q.i);
      const others = paras.list.filter((q) => !edited.has(q) && special(q) && off(q));
      if (own === 'hwp' && others.length && !this._oddBefore(snapshot, others, list)) throw new Error(FIELD_LOST);
      keep = true;
      this.doc.free(); this.doc = next;
      this._settled = { bytes, probe: this.toBytes(own), own };
      return [];
    } finally { if (!keep) next.free(); }
  }

  // 고치지 않은 문단이 어긋났을 때: 우리가 손대지 않아도 엔진이 이 문서를 쓰면 똑같이 어긋나는지 (그런 문서는 막지 않는다)
  _oddBefore(snapshot, others, now) {
    this.doc.restoreSnapshot(snapshot);
    const again = rewritten(this.doc, 'hwp');
    try {
      const plain = hwpParagraphs(again.exportHwp());
      return others.every((q) => plain[q.i] && sameParagraph(plain[q.i].toks, now[q.i].toks));
    } finally { again.free(); }
  }

  // HWPX로 쓴 것의 표시와 개체를 메모리의 자리대로 바로잡는다 (엔진은 안내문이 든 누름틀 뒤의 것을 밀어 쓴다)
  _arranged(bytes) {
    const list = this._memory(); const xs = readParagraphs(sectionXmls(bytes)); const order = xmlOrder(list, xs); const want = new Map();
    for (const q of list) {
      const x = xs[order(q)]; if (!x || !special(q)) continue;
      const toks = withExtras(q.toks, x.toks);
      if (!sameParagraph(toks, x.toks)) want.set(order(q), toks);
    }
    return want.size ? arrange(bytes, want).bytes : bytes;
  }

  // 엔진의 replaceAll 대신 찾은 자리마다 고친다. 엔진 것은 자동 번호 자리를 빈칸으로 알고 지우고, 누름틀 곁의 새 글을 엉뚱한 쪽에 넣고,
  // 찾은 자리끼리 겹치면('aaa'의 'aa') 남길 글까지 지우고, 찾은 글 앞의 번호·각주·표를 새 글 뒤로 밀어내고, 앞 글자의 모양을 입힌다
  // 다만 .hwp에서 개체가 든 문단은 엔진 것이 자리를 지킬 때가 있어, 어긋난 문단이 있으면 한 번은 그것으로 해 본다 (_plan.whole)
  _replace(find, replacement) {
    const body = this._matchedParagraphs(find); const asides = this._asideParagraphs().filter((x) => x.text.includes(find));
    const paras = this._paragraphs(); const len = [...find].length;
    this._pairBody(body, paras); this._pairAside(asides, paras.aside);
    // 엔진이 잘못 읽은 문단에서는 엔진이 찾은 수가 아니라 파일에 적힌 글로 센다 (못 찾은 것도 알린다)
    const mine = new Map(body.map((x) => [x.key, x]));
    for (const q of paras.at.values()) {
      const x = mine.get(q.key); if (x?.q) continue;
      const hits = countIn(charsOf(q.toks).join(''), find);
      if (x) x.found = []; else if (!hits || !this._reaches(q.key)) continue;
      for (let i = hits; i; i--) this._keep(find, 'other');
    }
    if (!body.length && !asides.length) return 0;
    let n = 0;
    if (this._plan.whole && body.length) {
      call(this.doc.replaceAll(find, replacement, true), '바꾸기');
      for (const x of body) x.insert = x.remove = () => {};
    }
    for (const x of [...body, ...asides]) {
      const at = []; let next = 0; let left = 0;
      const held = x.why && (this._held.get(x.q?.i ?? x) ?? this._held.set(x.q?.i ?? x, new Set()).get(x.q?.i ?? x));
      const chars = x.q && charsOf(x.q.toks);
      for (const k of x.found ?? positions(x.text, find)) {
        if (k < next || chars?.slice(k, k + len).includes(NUMBER)) continue; // 번호 자리는 글이 아니다
        next = k + len;
        if (!x.why) { at.push(k); continue; }
        const own = Array.from({ length: len }, (_, j) => k + j);
        if (!own.some((j) => held.has(j))) left++; // 앞 쌍이 바꿨을 글이면 뒤 쌍의 몫이 아니다
        for (const j of own) held.add(j);
      }
      for (; left; left--) this._keep(find, x.why);
      n += this._edit(x, at, len, replacement, find);
    }
    return n;
  }

  _keep(what, why) { this._kept.push({ what, why }); }

  // 문단 x에서 at 자리들(앞에서부터)의 len글자를 바꾼다 → 바꾼 수
  _edit(x, at, len, replacement, find) {
    let n = 0;
    const jobs = at.map((k) => ({ k, len, put: replacement, count: 1 }));
    for (const job of (x.q && at.length > MANY ? merged(jobs, x.q.toks) : jobs).reverse()) {
      const toks = x.q && replaceToks(x.q.toks, job.k, job.len, job.put);
      if (!this._put(x, job.k, job.len, job.put, toks)) { for (let i = job.count; i; i--) this._keep(find, 'joined'); continue; }
      n += job.count;
    }
    return n;
  }

  /**
   * 문단 x의 글자 [k, k+len)을 put으로 바꾼다 (len 0이면 빈 누름틀 자리에 넣기) → 바꿨는지. toks = 바꾼 뒤의 문단
   * 새 글을 찾은 글 안(첫 글자 바로 뒤)에 넣고 나머지를 지운다: 첫 글자의 모양과 누름틀을 물려받는다.
   * .hwpx는 표시의 자리를 나중에 바로잡지만(arrange), .hwp는 엔진이 새 글을 누름틀 안팎 어디에 넣는지에 기대야 한다
   */
  _put(x, k, len, put, toks, field = null) {
    const run = (fn) => engine(fn, '바꾸기'); const size = [...put].length;
    const fields = x.q ? fieldsOf(x.q.toks) : [];
    const strict = fields.length > 0 && String(this.format).toLowerCase() !== 'hwpx';
    if (strict && piled(fieldsOf(toks)) > piled(fields)) return false;
    if (field && this._plan.whole?.has(x.q.i)) {
      // 문단 맨 앞의 빈 누름틀은 처음 채울 때 뒤의 개체가 앞으로 밀리고, 한 번 더 채우면 제자리로 간다
      this._setField(x, field, fields, put);
      if (size) this._setField(x, { ...field, end: k + size }, fieldsOf(toks), put);
    } else if (!len) run(() => x.insert(k, put));
    else if (!size) run(() => x.remove(k, len));
    else {
      const spot = strict ? insertSpot(k, len, fields) : { at: lead(k, len, fields) + 1 };
      if (!spot) return false;
      if (spot.field) {
        const { start, end } = spot.field;
        this._setField(x, spot.field, fields, put);
        if (k + len > end) run(() => x.remove(start + size, k + len - end));
        if (start > k) run(() => x.remove(k, start - k));
      } else {
        run(() => x.insert(spot.at, put));
        if (k + len > spot.at) run(() => x.remove(spot.at + size, k + len - spot.at));
        if (spot.at > k) run(() => x.remove(k, spot.at - k));
      }
    }
    if (x.q) { x.q.toks = toks; this._plan.edited.add(x.q); if (x.q.aside) look(this._plan.paras.aside, x.q); }
    return true;
  }

  // 한 글자짜리 누름틀 값을 바꾼다 (.hwp). 다른 누름틀과 맞붙었으면 사이를 잠시 벌린다 (엔진이 새 글을 둘 다에 넣는다)
  _setField(x, field, fields, value) {
    const size = [...value].length; const { start, end } = field;
    const gap = (hit) => (fields.some((f) => f.end > f.start && hit(f)) ? 1 : 0);
    const left = gap((f) => f.end === start); const right = gap((f) => f.start === end);
    const run = (fn) => engine(fn, '누름틀 채우기');
    if (right) run(() => x.insert(end, '-'));
    if (left) run(() => x.insert(start, '-'));
    call(this.doc.setFieldValue(Number(field.no), value), '누름틀 채우기');
    if (right) run(() => x.remove(left + start + size, 1));
    if (left) run(() => x.remove(start, 1));
  }

  // 본문의 문단에 훑은 문단(q)을 붙인다. 글이 다르면 고치지 않는다 (엔진이 자리를 다르게 센 것이다)
  _pairBody(xs, { at }) {
    for (const x of xs) {
      const q = at.get(x.key); x.text ??= x.read();
      x.q = q && plainSpaces(x.text) === shown(q) ? q : null;
      x.why = x.q ? this._stuck(q) : 'other';
    }
  }

  // 본문 밖의 문단은 겉보기로 짝짓는다. 겉보기가 같은 문단은 문서 순서로. 짝지을 수 없거나 고치면 안 되면 까닭을 why에
  _pairAside(xs, map) {
    const by = new Map();
    for (const x of xs) {
      const text = plainSpaces(x.text);
      if (by.has(text)) by.get(text).push(x); else by.set(text, [x]);
    }
    // 엔진이 번호 자리를 다르게 센 문단 (맞붙은 번호 둘을 하나로 보기도 한다)
    const squeeze = (s) => s.replace(/[\s\ufffc]/g, '');
    for (const [text, list] of by) {
      const all = map.get(text) ?? []; const paired = all.length === list.length && all.every((q) => sameParagraph(q.toks, all[0].toks));
      const near = all.length ? all : [...map.values()].flat().filter((q) => q.toks.some((t) => t.sig && t.c) && squeeze(charsOf(q.toks).join('')) === squeeze(text));
      list.forEach((x, i) => { x.q = paired ? all[i] : null; x.why = x.q ? this._stuck(x.q) : near.length && !near.some(special) ? null : 'unsure'; });
    }
  }

  // 이 문단을 고치면 안 되는 까닭 (없으면 null)
  _stuck(q) {
    return this._plan.skip.has(q.i) ? whyOf(q) : null;
  }

  // ── 본문 밖의 글 (머리말·꼬리말·각주·미주 …) ─────────────

  // 머리말·꼬리말·각주·미주의 문단들: [{ text, insert(위치, 글), remove(위치, 길이) }] — 위치는 글자(코드 포인트) 단위
  _asideParagraphs() {
    const d = this.doc; const out = [];
    for (let s = 0; s < d.getSectionCount(); s++) {
      for (const isH of [true, false]) for (const a of [0, 1, 2]) {
        const info = (i) => looseJson(d.getHeaderFooterParaInfo(s, isH, a, i));
        try { if (!looseJson(d.getHeaderFooter(s, isH, a)).exists) continue; } catch { continue; }
        for (let i = 0, n = info(0).paraCount; i < n; i++) {
          out.push({ text: info(i).text, insert: (k, x) => d.insertTextInHeaderFooter(s, isH, a, i, k, x), remove: (k, len) => d.deleteTextInHeaderFooter(s, isH, a, i, k, len) });
        }
      }
    }
    for (const [g, list] of this._controlMap()) for (const c of list) {
      if (c.id !== 'fn' && c.id !== 'en') continue;
      const { sec, para } = this.locate(g + 1);
      looseJson(d.getFootnoteInfo(sec, para, c.index)).texts.forEach((text, i) => {
        out.push({ text, insert: (k, x) => d.insertTextInFootnote(sec, para, c.index, i, k, x), remove: (k, len) => d.deleteTextInFootnote(sec, para, c.index, i, k, len) });
      });
    }
    return out;
  }

  // 찾은 글이 든 본문·표 칸·글상자 문단들 (문서 순서). found = 찾은 자리들(겹친 것도), 나머지는 _asideParagraphs와 같은 모양
  _matchedParagraphs(find) {
    const out = new Map();
    for (const m of this._matches(find)) {
      const c = m.cellContext;
      const path = m.cellPath ?? (c ? [{ controlIndex: c.ctrlIdx, cellIndex: c.cellIdx, cellParaIndex: c.cellPara }] : null);
      const x = this._paragraphAt(m.sec, c?.parentPara ?? m.para, path);
      if (out.has(x.key)) out.get(x.key).found.push(m.charOffset); else out.set(x.key, { ...x, found: [m.charOffset] });
    }
    const list = [...out.values()];
    for (const x of list) x.found.sort((a, b) => a - b);
    return list.sort(byOrder);
  }

  _paragraphAt(sec, para, path) {
    const d = this.doc; const json = path && JSON.stringify(path);
    const order = [sec, para, ...(path ?? []).flatMap((c) => [c.controlIndex, c.cellIndex, c.cellParaIndex])];
    return path ? {
      key: order.join(), order, read: () => d.getTextInCellByPath(sec, para, json, 0, d.getCellParagraphLengthByPath(sec, para, json)),
      insert: (k, x) => d.insertTextInCellByPath(sec, para, json, k, x), remove: (k, len) => d.deleteTextInCellByPath(sec, para, json, k, len),
    } : { key: order.join(), order, read: () => this._paraText(sec, para), insert: (k, x) => d.insertText(sec, para, k, x), remove: (k, len) => d.deleteText(sec, para, k, len) };
  }

  /** 본문 밖의 글 전부 (고칠 수 없는 자리 포함) → hwpxsection.mjs의 scanSections() */
  aside() {
    let list = [];
    try { list = JSON.parse(this.doc.getControls()); } catch {}
    // 구역·단 정의 말고 개체가 하나라도 있으면 (표·그림에도 캡션이 있을 수 있다)
    if (!list.some((c) => !['secd', 'cold'].includes(String(c.ctrlId ?? '').trim()))) return [];
    return scanSections(sectionXmls(this.toBytes('hwpx')));
  }

  /** 본문 밖의 글을 종류별로 [{ where, text }] (빈 것은 뺀다) */
  asideTexts() {
    const by = new Map();
    for (const a of this.aside()) {
      const text = a.paras.map((q) => q.text.replace(/[\ufffb\ufffc]/g, '')).join('\n').trim();
      if (text) by.set(a.where, by.has(a.where) ? `${by.get(a.where)}\n${text}` : text);
    }
    return [...by].map(([where, text]) => ({ where, text }));
  }

  // 일부러 남긴 것들 가운데 finds·names에 드는 것
  _keptOf(finds, names) {
    const nameOf = (f) => f.replace(/^\{\{\s*|\s*\}\}$/g, '');
    return this._kept.filter((k) => finds.includes(k.what) || names.includes(k.what) || names.includes(nameOf(k.what))).map((k) => ({ name: finds.includes(k.what) ? k.what : nameOf(k.what), why: k.why }));
  }

  /** 누름틀·번호·개체의 자리를 지키려고 고치지 않은 것 [{ name: 찾을 글이나 칸 이름, label: 이름 (까닭), count: 곳 수 }] */
  refused(finds, names = []) {
    const out = new Map();
    for (const { name, why } of this._keptOf(finds, names)) {
      const label = WHY[why](name);
      if (out.has(label)) out.get(label).count++; else out.set(label, { name, label, count: 1 });
    }
    return [...out.values()];
  }

  _reaches(key) {
    try { this._paragraphAt(...placeOf(key)).read(); return true; } catch { return false; }
  }

  /** 엔진이 닿지 않는 자리라 남은 곳 수. finds: 찾을 글들, names: 칸 이름들 ({{이름}}, 머리말 안 누름틀) */
  unreached(finds, names = []) {
    let n = 0;
    for (const q of structure(this.doc)) { // 본문이라도 묶인 도형 안의 글은 엔진이 닿지 않는다
      if (q.aside) continue;
      const text = shown(q); const hits = finds.reduce((s, f) => s + (f ? countIn(text, f) : 0), 0) + fieldsOf(q.toks).filter((f) => names.includes(f.name)).length
        + (names.length ? [...text.matchAll(/\{\{\s*([^{}]+?)\s*\}\}/g)].filter((m) => names.includes(m[1])).length : 0);
      if (hits && !this._reaches(q.key)) n += hits;
    }
    for (const a of this.aside()) {
      n += a.fields.filter((f) => names.includes(f)).length;
      for (const q of a.paras) if (!q.ok) {
        for (const f of finds) if (f) n += countIn(q.text, f);
        if (names.length) n += [...q.text.matchAll(/\{\{\s*([^{}]+?)\s*\}\}/g)].filter((m) => names.includes(m[1])).length;
      }
    }
    return n;
  }

  /** {{이름}}을 찾을 글: 본문 + 본문 밖 */
  searchText() { return [this.text(), ...this.asideTexts().map((a) => a.text)].join('\n'); }

  // ── 번호 ↔ 위치 ─────────────────────────────────────────

  _counts() {
    const out = [];
    for (let s = 0; s < this.doc.getSectionCount(); s++) out.push(this.doc.getParagraphCount(s));
    return out;
  }

  /** 문서 전체 본문 문단 수 */
  get paragraphCount() { return this._counts().reduce((a, b) => a + b, 0); }

  /** 문단 번호(1부터) → { sec, para } */
  locate(n) {
    const counts = this._counts();
    const total = counts.reduce((a, b) => a + b, 0);
    if (!Number.isInteger(n) || n < 1 || n > total) throw new Error(`문단 번호가 범위를 벗어났습니다: ${n} (전체 ${total}개, 1부터)`);
    let k = n - 1;
    for (let s = 0; s < counts.length; s++) {
      if (k < counts[s]) return { sec: s, para: k };
      k -= counts[s];
    }
    throw new Error(`문단 ${n}을 찾지 못했습니다`);
  }

  /** { sec, para } → 문단 번호(1부터) */
  numberOf(sec, para) {
    const counts = this._counts();
    let n = para + 1;
    for (let s = 0; s < sec; s++) n += counts[s];
    return n;
  }

  // 본문 개체 목록을 문단별로 { 전체 문단 index(0부터): [{id, desc, index}] }
  _controlMap() {
    const map = new Map();
    let list = [];
    try { list = JSON.parse(this.doc.getControls()); } catch {}
    for (const c of list) {
      if (c.list !== 0) continue;
      if (!map.has(c.para)) map.set(c.para, []);
      map.get(c.para).push({ id: String(c.ctrlId ?? '').trim(), desc: c.userDesc || '', index: c.controlIndex });
    }
    return map;
  }

  // 문단 안의 '내용' 개체 (표·그림·누름틀·각주 등). 구조 개체(구역 정의·머리말 등)는 뺀다
  _visibleControls(sec, para, map = this._controlMap()) {
    return (map.get(this.numberOf(sec, para) - 1) ?? []).filter((c) => !STRUCTURAL.has(c.id));
  }

  static _describe(controls) {
    const n = new Map();
    for (const c of controls) { const k = c.id === 'gso' ? (c.desc || '그림·도형') : (CONTROL_KO[c.id] ?? STRUCTURAL_KO[c.id] ?? (c.desc || c.id)); n.set(k, (n.get(k) ?? 0) + 1); }
    return [...n].map(([k, v]) => (v > 1 ? `${k} ${v}개` : k)).join(', ');
  }

  // 찾을 글 → 일치 목록 (대소문자 구분). cells=false면 본문 문단만
  _matches(find, { cells = true } = {}) {
    if (typeof find !== 'string' || !find) throw new Error('찾을 글(find)이 비어 있습니다');
    const all = call(this.doc.searchAllText(find, true, true), '검색') ?? [];
    return cells ? all : all.filter((m) => !m.cellContext);
  }

  _firstMatch(find, { cells = true } = {}) {
    const ms = this._matches(find, { cells });
    if (ms.length) return ms[0];
    if (!cells && this._matches(find).length) throw new Error(`'${find}'은(는) 표 안에만 있습니다 — 본문 글을 지정하세요`);
    throw new Error(`'${find}'을(를) 찾지 못했습니다 (대소문자 구분)`);
  }

  /** 글이 든 첫 본문 문단 번호 */
  findParagraph(find) {
    const m = this._firstMatch(find, { cells: false });
    return this.numberOf(m.sec, m.para);
  }

  // ── 스타일 ───────────────────────────────────────────────

  /** 문서 스타일 목록 [{id, name, englishName, type(0 문단, 1 글자), paraShapeId, charShapeId}] */
  styles() { return call(this.doc.getStyleList(), '스타일 목록'); }

  /** 스타일 찾기: 문서 스타일 이름(예: '본문', '개요 1') 또는 영문 이름('Body', 'Outline 1') */
  findStyle(name) {
    const list = this.styles();
    const key = String(name ?? '').trim();
    const norm = (s) => String(s ?? '').replace(/\s+/g, '').toLowerCase();
    const hit = list.find((s) => s.name === key) ?? list.find((s) => s.englishName === key)
      ?? list.find((s) => norm(s.name) === norm(key) || norm(s.englishName) === norm(key));
    if (!hit) throw new Error(`스타일 '${key}'이(가) 문서에 없습니다 (있는 스타일: ${list.map((s) => s.name).join(', ')})`);
    return hit;
  }

  // 새 문단 모양: 스타일(기본 '바탕글') 또는 본보기 문단(like)의 문단 모양·글자 모양
  _look({ style, like } = {}) {
    if (style !== undefined && style !== null && style !== '') {
      const st = this.findStyle(style);
      if (st.type === 1) { const base = this.styles()[0]; return { styleId: base.id, psid: base.paraShapeId, csid: st.charShapeId }; }
      return { styleId: st.id, psid: st.paraShapeId, csid: st.charShapeId };
    }
    if (like !== undefined && like !== null) {
      const { sec, para } = this.locate(like);
      return {
        styleId: call(this.doc.getStyleAt(sec, para), '스타일 조회').id,
        psid: call(this.doc.getParaPropertiesAt(sec, para), '문단 모양 조회').paraShapeId,
        csid: call(this.doc.getCharPropertiesAt(sec, para, 0), '글자 모양 조회').charShapeId,
      };
    }
    const base = this.styles()[0];
    return { styleId: base.id, psid: base.paraShapeId, csid: base.charShapeId };
  }

  _applyLook(sec, para, look) {
    // applyStyle은 줄 배치 정보를 지우므로(hwpx 저장 시 그림 문단이 안 보임) 스타일이 다를 때만 부른다
    let cur;
    try { cur = JSON.parse(this.doc.getStyleAt(sec, para)).id; } catch {}
    if (cur !== look.styleId) engine(() => this.doc.applyStyle(sec, para, look.styleId), '스타일 적용');
    engine(() => this.doc.setParaShapeId(sec, para, look.psid), '문단 모양');
    const len = this.doc.getParagraphLength(sec, para);
    engine(() => this.doc.setCharShapeId(sec, para, 0, Math.max(len, 1), look.csid), '글자 모양');
  }

  // ── 글자·문단 서식 ───────────────────────────────────────

  /**
   * 바꿀 글자 서식만 담은 rhwp 속성.
   * f: { bold, italic, underline, strike, size(pt), color('#rrggbb'), font, highlight('#rrggbb'), superscript, subscript }
   */
  charMods(f = {}) {
    const p = {};
    for (const k of ['bold', 'italic', 'underline', 'superscript', 'subscript']) if (f[k] !== undefined && f[k] !== null) p[k] = !!f[k];
    if (f.strike !== undefined && f.strike !== null) p.strikethrough = !!f.strike;
    if (f.size !== undefined && f.size !== null) {
      if (!(Number(f.size) > 0 && Number(f.size) <= 4096)) throw new Error(`글자 크기(pt)가 올바르지 않습니다: ${f.size}`);
      p.fontSize = Math.round(Number(f.size) * 100);
    }
    if (f.color) p.textColor = color(f.color);
    if (f.highlight) p.shadeColor = color(f.highlight, '형광펜 색');
    if (f.font) {
      const id = this.doc.findOrCreateFontId(String(f.font));
      if (id < 0) throw new Error(`글꼴을 등록하지 못했습니다: ${f.font}`);
      p.fontId = id;
    }
    if (!Object.keys(p).length) throw new Error('바꿀 글자 서식이 없습니다 (bold, italic, underline, strike, size, color, font, highlight 중 하나 이상)');
    return p;
  }

  /** 글자 서식: find와 같은 글(본문·표 칸)에 적용 → 적용한 곳 수. all=false면 첫 번째만 */
  formatText(find, format, { all = false } = {}) {
    const json = JSON.stringify(this.charMods(format));
    const ms = this._matches(find);
    if (!ms.length) throw new Error(`'${find}'을(를) 찾지 못했습니다 (대소문자 구분)`);
    const targets = all ? ms : ms.slice(0, 1);
    this._batch(() => {
      for (const m of targets) {
        const end = m.charOffset + m.length;
        if (m.cellContext) {
          const c = m.cellContext;
          engine(() => this.doc.applyCharFormatInCell(m.sec, c.parentPara, c.ctrlIdx, c.cellIdx, c.cellPara, m.charOffset, end, json), '글자 서식');
        } else {
          engine(() => this.doc.applyCharFormat(m.sec, m.para, m.charOffset, end, json), '글자 서식');
        }
      }
    });
    return targets.length;
  }

  /**
   * 문단 서식 속성. f: { align, line_spacing(배수 1.6 또는 '160%'), left_indent_mm, right_indent_mm,
   * first_line_indent_mm(+ 들여쓰기 / - 내어쓰기), space_before(pt), space_after(pt), keep_with_next, page_break_before }
   */
  paraMods(f = {}) {
    const p = {};
    if (f.align) {
      if (!ALIGN[f.align]) throw new Error(`정렬은 left·center·right·justify·distribute 중 하나여야 합니다: ${f.align}`);
      p.alignment = ALIGN[f.align];
    }
    if (f.line_spacing !== undefined && f.line_spacing !== null) {
      const s = String(f.line_spacing).trim();
      const pct = s.endsWith('%') ? Number(s.slice(0, -1)) : Number(s) * 100;
      if (!(pct >= 50 && pct <= 500)) throw new Error(`줄 간격이 올바르지 않습니다: ${f.line_spacing} (배수 0.5~5 또는 '160%')`);
      p.lineSpacing = Math.round(pct);
      p.lineSpacingType = 'Percent';
    }
    const mm = (v, what) => {
      const n = Number(v);
      if (!Number.isFinite(n) || Math.abs(n) > 500) throw new Error(`${what}(mm)이 올바르지 않습니다: ${v}`);
      return Math.round(n * PARA_PER_MM);
    };
    if (f.left_indent_mm !== undefined && f.left_indent_mm !== null) p.marginLeft = mm(f.left_indent_mm, '왼쪽 여백');
    if (f.right_indent_mm !== undefined && f.right_indent_mm !== null) p.marginRight = mm(f.right_indent_mm, '오른쪽 여백');
    if (f.first_line_indent_mm !== undefined && f.first_line_indent_mm !== null) p.indent = mm(f.first_line_indent_mm, '첫 줄 들여쓰기');
    const pt = (v, what) => {
      const n = Number(v);
      if (!(n >= 0 && n <= 1000)) throw new Error(`${what}(pt)이 올바르지 않습니다: ${v}`);
      return Math.round(n * PARA_PER_PT);
    };
    if (f.space_before !== undefined && f.space_before !== null) p.spacingBefore = pt(f.space_before, '문단 위 간격');
    if (f.space_after !== undefined && f.space_after !== null) p.spacingAfter = pt(f.space_after, '문단 아래 간격');
    if (f.keep_with_next !== undefined && f.keep_with_next !== null) p.keepWithNext = !!f.keep_with_next;
    if (f.page_break_before !== undefined && f.page_break_before !== null) p.pageBreakBefore = !!f.page_break_before;
    if (!Object.keys(p).length) throw new Error('바꿀 문단 서식이 없습니다 (align, line_spacing, left_indent_mm, first_line_indent_mm 등 하나 이상)');
    return p;
  }

  // 여러 번 고칠 때 매번 쪽을 다시 나누지 않도록 묶는다 (끝나면 한 번에 다시 나눔)
  _batch(fn) {
    if (this._inBatch) return fn();
    let started = false;
    try { call(this.doc.beginBatch(), '일괄 편집'); started = true; } catch {}
    this._inBatch = started;
    try { return fn(); } finally {
      if (started) { this._inBatch = false; try { this.doc.endBatch(); } catch {} }
    }
  }

  _range(from, to = from) {
    posInt(from, '문단 번호'); posInt(to, '문단 번호');
    if (to < from) throw new Error(`문단 범위가 거꾸로입니다: ${from}~${to}`);
    this.locate(to);
    return Array.from({ length: to - from + 1 }, (_, i) => this.locate(from + i));
  }

  /** 문단 서식: 문단 from~to (1부터) → 바꾼 문단 수 */
  formatParagraphs(from, to, format) {
    const json = JSON.stringify(this.paraMods(format));
    const targets = this._range(from, to);
    this._batch(() => { for (const { sec, para } of targets) engine(() => this.doc.applyParaFormat(sec, para, json), '문단 서식'); });
    return targets.length;
  }

  /** 스타일 적용: 문단 from~to에 문서 스타일을 입힌다 (문단 모양·글자 모양을 스타일 것으로 바꿈) → 스타일 이름 */
  applyStyle(from, to, style) {
    const st = this.findStyle(style);
    const targets = this._range(from, to);
    this._batch(() => {
      for (const { sec, para } of targets) {
        if (st.type === 1) {
          const len = this.doc.getParagraphLength(sec, para);
          if (len) engine(() => this.doc.setCharShapeId(sec, para, 0, len, st.charShapeId), '글자 스타일');
        } else {
          this._applyLook(sec, para, { styleId: st.id, psid: st.paraShapeId, csid: st.charShapeId });
        }
      }
    });
    return st.name;
  }

  // ── 문단 넣기·고치기·지우기 ─────────────────────────────

  // 구역 sec의 문단 para 앞에 빈 문단을 만든다
  _newBefore(sec, para) {
    if (para > 0) {
      engine(() => this.doc.insertParagraph(sec, para), '문단 넣기');
      return { sec, para };
    }
    // 구역 첫 문단에는 구역 정의·머리말 개체가 있어야 한다 → 첫 문단을 맨 앞에서 갈라 원래 글을 다음 문단으로 보낸다
    const vis = this._visibleControls(sec, 0);
    if (vis.length) {
      throw new Error(`${sec ? `구역 ${sec + 1}의 ` : ''}첫 문단에 ${Hwp._describe(vis)}이(가) 있어 그 앞에는 문단을 넣을 수 없습니다 — after_paragraph로 다른 위치를 지정하세요`);
    }
    engine(() => this.doc.splitParagraph(sec, 0, 0), '문단 넣기');
    return { sec, para: 0 };
  }

  // 구역 sec의 문단 para 뒤에 빈 문단을 만든다
  _newAfter(sec, para) {
    engine(() => this.doc.insertParagraph(sec, para + 1), '문단 넣기');
    return { sec, para: para + 1 };
  }

  // ── 문서 끝 빈 문단 재사용 ──────────────────────────────
  // add_table·add_page_break·add_field는 끝에 빈 문단을 남기고 _fresh로 표시한다 → 다음 '끝에 붙이기'가 그 문단을 쓴다.
  // 다른 작업은 그 문단(마지막 문단)을 건드렸을 때만 표시를 지운다.

  _isLast(sec, para) {
    const last = this.doc.getSectionCount() - 1;
    return sec === last && para === this.doc.getParagraphCount(last) - 1;
  }

  // 표시된 끝 빈 문단을 쓸 수 있으면 그 위치, 아니면 null (표시는 지움)
  _takeFresh() {
    if (!this._fresh) return null;
    this._fresh = false;
    const sec = this.doc.getSectionCount() - 1;
    const para = this.doc.getParagraphCount(sec) - 1;
    // 혹시 글·개체가 들어갔으면 덮어쓰지 않는다
    if (this.doc.getParagraphLength(sec, para) !== 0 || this._visibleControls(sec, para).length) return null;
    return { sec, para };
  }

  /**
   * 빈 문단을 만들고 위치를 돌려준다.
   * at: 'end'(기본) | 'start' | {after_paragraph:n} | {before_paragraph:n} | {after_text:'글'} (표 칸 안 글이면 그 표 뒤)
   */
  newParagraphAt(at = 'end') {
    if (at === undefined || at === null || at === 'end') {
      const reuse = this._takeFresh();
      if (reuse) return reuse;
      const sec = this.doc.getSectionCount() - 1;
      const count = this.doc.getParagraphCount(sec);
      engine(() => this.doc.insertParagraph(sec, count), '문단 넣기');
      return { sec, para: count };
    }
    let pos;
    if (at === 'start') pos = this._newBefore(0, 0);
    else if (typeof at === 'object' && at.after_paragraph !== undefined) { const l = this.locate(at.after_paragraph); pos = this._newAfter(l.sec, l.para); }
    else if (typeof at === 'object' && at.before_paragraph !== undefined) { const l = this.locate(at.before_paragraph); pos = this._newBefore(l.sec, l.para); }
    else if (typeof at === 'object' && at.after_text !== undefined) { const m = this._firstMatch(at.after_text); pos = this._newAfter(m.sec, m.para); }
    else throw new Error(`위치(at)를 알 수 없습니다: ${JSON.stringify(at)} ('end', 'start', {after_paragraph:n}, {before_paragraph:n}, {after_text:'글'})`);
    // 새 문단이 맨 끝이면 표시된 빈 문단은 더는 끝이 아니다
    if (this._isLast(pos.sec, pos.para)) this._fresh = false;
    return pos;
  }

  /**
   * 원하는 위치에 문단 넣기. 줄바꿈(\n)마다 문단을 하나씩 만든다.
   * opts: { at, style(문서 스타일 이름, 기본 '바탕글'), like(모양을 따라 할 문단 번호), format(글자 서식), align }
   * → { paragraph: 첫 새 문단 번호, count }
   */
  insertParagraph(text = '', { at, style, like, format, align } = {}) {
    const lines = cleanText(text).split('\n');
    const look = this._look({ style, like });
    const mods = format && Object.keys(format).length ? JSON.stringify(this.charMods(format)) : null;
    const paraJson = align ? JSON.stringify(this.paraMods({ align })) : null;
    const first = this.newParagraphAt(at);
    let { sec, para } = first;
    lines.forEach((line, i) => {
      if (i > 0) para = this._newAfter(sec, para).para;
      if (line) engine(() => this.doc.insertText(sec, para, 0, line), '글 넣기');
      this._applyLook(sec, para, look);
      const len = this.doc.getParagraphLength(sec, para);
      if (mods && len) engine(() => this.doc.applyCharFormat(sec, para, 0, len, mods), '글자 서식');
      if (paraJson) engine(() => this.doc.applyParaFormat(sec, para, paraJson), '문단 서식');
    });
    return { paragraph: this.numberOf(first.sec, first.para), count: lines.length };
  }

  /** 문단 글 바꾸기 (문단·글자 모양 유지). 줄바꿈(\n)이 있으면 같은 모양의 문단을 뒤에 잇는다 → 만든 문단 수 */
  setParagraphText(n, text) {
    const { sec, para } = this.locate(n);
    const wasLast = this._isLast(sec, para);
    const vis = this._visibleControls(sec, para);
    if (vis.length) {
      throw new Error(`문단 ${n}에는 ${Hwp._describe(vis)}이(가) 있어 글 전체를 바꿀 수 없습니다 — 일부만 고치려면 replace, 누름틀은 fill, 표 칸은 table_set_cell을 쓰세요`);
    }
    const lines = cleanText(text).split('\n');
    // 글을 다 지우면 글자 모양이 기본으로 돌아가므로 첫 글자 모양을 기억해 두었다가 새 글에 입힌다
    const csid = call(this.doc.getCharPropertiesAt(sec, para, 0), '글자 모양 조회').charShapeId;
    const len = this.doc.getParagraphLength(sec, para);
    if (len) engine(() => this.doc.deleteText(sec, para, 0, len), '글 지우기');
    if (lines[0]) {
      engine(() => this.doc.insertText(sec, para, 0, lines[0]), '글 넣기');
      if (csid !== undefined) engine(() => this.doc.setCharShapeId(sec, para, 0, this.doc.getParagraphLength(sec, para), csid), '글자 모양');
    }
    if (lines.length > 1) {
      const look = this._look({ like: n });
      let cur = para;
      for (const line of lines.slice(1)) {
        cur = this._newAfter(sec, cur).para;
        if (line) engine(() => this.doc.insertText(sec, cur, 0, line), '글 넣기');
        this._applyLook(sec, cur, look);
      }
    }
    if (wasLast) this._fresh = false;
    return lines.length;
  }

  /** 문단 지우기 (표·그림·머리말·책갈피가 든 문단이면 함께 지움) → 함께 지운 개체 설명 ('' = 없음) */
  deleteParagraph(n) {
    const { sec, para } = this.locate(n);
    const count = this.doc.getParagraphCount(sec);
    if (count === 1) throw new Error(`구역 ${sec + 1}의 하나뿐인 문단은 지울 수 없습니다 — 글을 비우려면 set_paragraph_text로 빈 글을 넣으세요`);
    const vis = this._visibleControls(sec, para);
    if (this._isLast(sec, para)) this._fresh = false;
    if (para > 0) {
      const all = this._controlMap().get(this.numberOf(sec, para) - 1) ?? [];
      vis.push(...all.filter((c) => STRUCTURAL_KO[c.id]));
      engine(() => this.doc.deleteParagraph(sec, para), '문단 지우기');
    } else {
      // 구역 첫 문단을 통째로 지우면 구역 정의·머리말·꼬리말이 함께 사라진다
      // → 글과 내용 개체만 지우고 다음 문단을 끌어올린다
      const bad = vis.filter((c) => !['tbl', 'gso', 'fn', 'en', 'eqed'].includes(c.id));
      if (bad.length) throw new Error(`문단 ${n}(구역 첫 문단)에 ${Hwp._describe(bad)}이(가) 있어 지울 수 없습니다 — replace로 글을 고치세요`);
      for (const c of [...vis].sort((a, b) => b.index - a.index)) {
        if (c.id === 'tbl') engine(() => this.doc.deleteTableControl(sec, 0, c.index), '표 지우기');
        else if (c.id === 'fn' || c.id === 'en') engine(() => this.doc.deleteFootnote(sec, 0, c.index), '각주 지우기');
        else if (c.id === 'eqed') engine(() => this.doc.deleteEquationControl(sec, 0, c.index), '수식 지우기');
        else {
          try { call(this.doc.deletePictureControl(sec, 0, c.index), '그림 지우기'); } catch {
            engine(() => this.doc.deleteShapeControl(sec, 0, c.index), '도형 지우기');
          }
        }
      }
      const len = this.doc.getParagraphLength(sec, 0);
      if (len) engine(() => this.doc.deleteText(sec, 0, 0, len), '글 지우기');
      const look = this._look({ like: this.numberOf(sec, 1) });
      const nextLen = this.doc.getParagraphLength(sec, 1);
      const runs = nextLen ? this.doc.getCharShapeRuns(sec, 1, 0, nextLen) : null;
      engine(() => this.doc.mergeParagraph(sec, 1), '문단 지우기');
      engine(() => this.doc.applyStyle(sec, 0, look.styleId), '스타일 적용');
      engine(() => this.doc.setParaShapeId(sec, 0, look.psid), '문단 모양');
      if (runs) engine(() => this.doc.setCharShapeRuns(sec, 0, 0, nextLen, runs), '글자 모양');
    }
    return Hwp._describe(vis);
  }

  // ── 쓰기 (문서 끝에 붙이기) ──────────────────────────────

  // 마지막 구역 끝에 새 빈 문단을 만들고 그 위치를 돌려준다.
  _newParagraph() {
    const reuse = this._takeFresh();
    if (reuse) return reuse;
    const sec = this.doc.getSectionCount() - 1;
    const last = this.doc.getParagraphCount(sec) - 1;
    const end = this.doc.getParagraphLength(sec, last);
    // 누름틀로 끝나는 문단을 나누면 누름틀이 새 문단까지 이어진다
    const at = (f) => { const x = fieldPlace(f); return x && !x.path && x.sec === sec && x.para === last && f.endCharIdx === end; };
    if (this.fields().some(at)) { call(this.doc.insertParagraph(sec, last + 1), '문단 추가'); return { sec, para: last + 1 }; }
    const r = call(this.doc.splitParagraph(sec, last, end), '문단 추가');
    return { sec, para: r.paraIdx };
  }

  // charProps + 글꼴(font) — 글꼴은 문서 글꼴 목록에 등록한 번호로 건다
  _charProps(style = {}) {
    const p = charProps(style);
    if (style.font) {
      const id = this.doc.findOrCreateFontId(String(style.font));
      if (id >= 0) p.fontId = id;
    }
    return p;
  }

  /**
   * 문단 추가.
   * style: { bold, italic, underline, size(pt), color('#rrggbb'), font, align('left'|'center'|'right'|'justify') }
   */
  addParagraph(text = '', style = {}) {
    text = cleanText(text);
    const { sec, para } = this._newParagraph();
    if (text) call(this.doc.insertText(sec, para, 0, text), '텍스트 삽입');
    const len = this.doc.getParagraphLength(sec, para);
    if (len) call(this.doc.applyCharFormat(sec, para, 0, len, JSON.stringify(this._charProps(style))), '글자 서식');
    call(this.doc.applyParaFormat(sec, para, JSON.stringify({ alignment: ALIGN[style.align] ?? 'justify' })), '문단 서식');
    return { section: sec, index: para };
  }

  /** 제목 (level 1~3 → 18/15/13pt 굵게) */
  addHeading(text, level = 1, style = {}) {
    const size = { 1: 18, 2: 15, 3: 13 }[level] ?? 12;
    return this.addParagraph(text, { bold: true, size, ...style });
  }

  /**
   * 표 추가. rows = [['이름','나이'], ['홍길동','30']]
   * options: { headerBold: true }
   */
  addTable(rows, { headerBold = true } = {}) {
    const rowCount = rows.length;
    const colCount = Math.max(...rows.map((r) => r.length));
    const { sec, para } = this._newParagraph();
    // 앞 문단이 가운데 정렬이면 표 칸까지 물려받으므로 기본 정렬로 되돌린다
    call(this.doc.applyParaFormat(sec, para, JSON.stringify({ alignment: 'justify' })), '문단 서식');
    const t = call(this.doc.createTable(sec, para, 0, rowCount, colCount), '표 만들기');
    // 칸 안 위·아래 여백: 엔진 기본(0.5mm)은 글자가 테두리에 붙어 보인다 → 1mm (왼쪽·오른쪽 1.8mm는 그대로)
    try { this.doc.setTableProperties(sec, t.paraIdx, t.controlIdx, JSON.stringify({ paddingTop: CELL_PAD_TB, paddingBottom: CELL_PAD_TB })); } catch {}
    rows.forEach((row, r) => row.forEach((value, c) => {
      const text = cleanText(value);
      if (!text) return;
      const cell = r * colCount + c;
      call(this.doc.insertTextInCell(sec, t.paraIdx, t.controlIdx, cell, 0, 0, text), '셀 입력');
      // 셀은 앞 문단의 글자 모양을 물려받으므로 기본 서식으로 덮어쓴다
      call(this.doc.applyCharFormatInCell(sec, t.paraIdx, t.controlIdx, cell, 0, 0, text.length,
        JSON.stringify(charProps({ bold: headerBold && r === 0 }))), '셀 서식');
    }));
    // 표 다음 문단은 엔진이 만들어 둔 빈 문단을 재사용
    this._fresh = this.doc.getParagraphLength(sec, this.doc.getParagraphCount(sec) - 1) === 0;
    return { section: sec, paraIndex: t.paraIdx, controlIndex: t.controlIdx };
  }

  /** 쪽 나누기 */
  addPageBreak() {
    const sec = this.doc.getSectionCount() - 1;
    const last = this.doc.getParagraphCount(sec) - 1;
    call(this.doc.insertPageBreak(sec, last, this.doc.getParagraphLength(sec, last)), '쪽 나누기');
    this._fresh = this.doc.getParagraphLength(sec, this.doc.getParagraphCount(sec) - 1) === 0;
  }

  // ── 표 ──────────────────────────────────────────────────

  // 표의 칸 배치: grid[행][열] = 칸 번호(병합 칸은 덮는 자리마다 같은 번호), cells[칸] = {row, col, rowSpan, colSpan}
  _grid({ section, paraIndex, controlIndex }) {
    const dim = call(this.doc.getTableDimensions(section, paraIndex, controlIndex), '표 크기');
    const grid = Array.from({ length: dim.rowCount }, () => Array(dim.colCount).fill(undefined));
    const cells = [];
    for (let i = 0; i < dim.cellCount; i++) {
      let info;
      try { info = JSON.parse(this.doc.getCellInfo(section, paraIndex, controlIndex, i)); } catch { info = null; }
      if (!info || info.row === undefined) {
        info = { row: Math.floor(i / dim.colCount), col: i % dim.colCount, rowSpan: 1, colSpan: 1 };
      }
      cells[i] = info;
      for (let r = info.row; r < Math.min(dim.rowCount, info.row + (info.rowSpan || 1)); r++) {
        for (let c = info.col; c < Math.min(dim.colCount, info.col + (info.colSpan || 1)); c++) grid[r][c] ??= i;
      }
    }
    return { rows: dim.rowCount, cols: dim.colCount, grid, cells };
  }

  _cellText({ section, paraIndex, controlIndex }, cell) {
    const n = this.doc.getCellParagraphCount(section, paraIndex, controlIndex, cell);
    const parts = [];
    for (let p = 0; p < n; p++) {
      const len = this.doc.getCellParagraphLength(section, paraIndex, controlIndex, cell, p);
      let t = len ? this.doc.getTextInCell(section, paraIndex, controlIndex, cell, p, 0, len) : '';
      try { const j = JSON.parse(t); t = typeof j === 'string' ? j : (j.text ?? t); } catch {}
      parts.push(t);
    }
    return parts.join('\n');
  }

  /** 표 읽기 → 2차원 배열 (병합 칸은 왼쪽 위 자리에만 글, 덮인 자리는 ''). 위치는 addTable 반환값 또는 tables() 결과 */
  readTable(t) {
    const g = this._grid(t);
    return g.grid.map((row, r) => row.map((cell, c) => {
      if (cell === undefined) return '';
      const info = g.cells[cell];
      return info.row === r && info.col === c ? this._cellText(t, cell) : '';
    }));
  }

  // 첫 행 글 (살펴보기용): 앞 maxCells칸, 칸마다 maxChars자까지. 병합으로 덮인 자리는 ''
  _firstRow(t, { maxCells = 10, maxChars = 60 } = {}) {
    try {
      const g = this._grid(t);
      return (g.grid[0] ?? []).slice(0, maxCells).map((cell, c) => {
        if (cell === undefined || g.cells[cell].row !== 0 || g.cells[cell].col !== c) return '';
        const s = this._cellText(t, cell);
        return s.length > maxChars ? `${s.slice(0, maxChars)}…` : s;
      });
    } catch { return []; }
  }

  /** 문서 안의 본문 표 위치 [{section, paraIndex, controlIndex, rows, cols, paragraph}] (문서 순서, 표 안 표 제외) */
  tables() {
    const found = [];
    const counts = this._counts();
    const starts = counts.map((_, s) => counts.slice(0, s).reduce((a, b) => a + b, 0));
    let list = [];
    try { list = JSON.parse(this.doc.getControls()); } catch {}
    for (const c of list) {
      if (c.list !== 0 || String(c.ctrlId ?? '').trim() !== 'tbl') continue;
      let s = counts.length - 1;
      while (s > 0 && c.para < starts[s]) s--;
      const p = c.para - starts[s];
      let dim;
      try { dim = JSON.parse(this.doc.getTableDimensions(s, p, c.controlIndex)); } catch { continue; }
      if (!dim || dim.ok === false || dim.rowCount === undefined) continue;
      found.push({ section: s, paraIndex: p, controlIndex: c.controlIndex, rows: dim.rowCount, cols: dim.colCount, paragraph: c.para + 1 });
    }
    return found;
  }

  _table(n) {
    const ts = this.tables();
    if (!Number.isInteger(n) || n < 1 || n > ts.length) throw new Error(`표 번호가 범위를 벗어났습니다: ${n} (표 ${ts.length}개, 1부터)`);
    return ts[n - 1];
  }

  _setCellText(t, cell, text) {
    const { section: s, paraIndex: p, controlIndex: c } = t;
    const n = this.doc.getCellParagraphCount(s, p, c, cell);
    if (n > 1) {
      const lastLen = this.doc.getCellParagraphLength(s, p, c, cell, n - 1);
      engine(() => this.doc.deleteRangeInCell(s, p, c, cell, 0, 0, n - 1, lastLen), '칸 비우기');
    }
    const len = this.doc.getCellParagraphLength(s, p, c, cell, 0);
    if (len) engine(() => this.doc.deleteTextInCell(s, p, c, cell, 0, 0, len), '칸 비우기');
    cleanText(text).split('\n').forEach((line, i) => {
      if (i > 0) engine(() => this.doc.splitParagraphInCell(s, p, c, cell, i - 1, this.doc.getCellParagraphLength(s, p, c, cell, i - 1)), '칸 줄 나누기');
      if (line) engine(() => this.doc.insertTextInCell(s, p, c, cell, i, 0, line), '칸 입력');
    });
  }

  /** 표 n의 (행, 열) 칸 글 바꾸기 (모두 1부터, 칸 모양 유지) */
  setCell(n, row, col, text) {
    const t = this._table(n);
    const g = this._grid(t);
    if (!Number.isInteger(row) || row < 1 || row > g.rows) throw new Error(`표 ${n}의 행 번호가 범위를 벗어났습니다: ${row} (전체 ${g.rows}행)`);
    if (!Number.isInteger(col) || col < 1 || col > g.cols) throw new Error(`표 ${n}의 열 번호가 범위를 벗어났습니다: ${col} (전체 ${g.cols}열)`);
    const cell = g.grid[row - 1][col - 1];
    if (cell === undefined) throw new Error(`표 ${n}의 ${row}행 ${col}열 칸을 찾지 못했습니다`);
    this._setCellText(t, cell, text);
  }

  /**
   * 표 n에 행 추가. afterRow: 0이면 맨 위, 생략하면 맨 아래. values: 왼쪽부터 칸 글
   * → { row: 새 행 번호, merged: 위아래 병합 칸에 덮여 새 칸이 없는 열 번호들 }
   * 병합에 덮인 열에 값을 주면 표를 바꾸기 전에 거절한다 (값이 조용히 사라지지 않게).
   */
  addTableRow(n, { afterRow, values = [] } = {}) {
    const t = this._table(n);
    const { section: s, paraIndex: p, controlIndex: c } = t;
    const before = this._grid(t);
    const after = afterRow ?? before.rows;
    if (!Number.isInteger(after) || after < 0 || after > before.rows) throw new Error(`after_row가 범위를 벗어났습니다: ${after} (0~${before.rows})`);
    if (values.length > before.cols) throw new Error(`값이 ${values.length}개인데 표 ${n}은 ${before.cols}열입니다`);
    // 위아래로 병합된 칸 사이에 넣으면 그 병합이 새 행까지 늘어나 새 행의 그 열에는 칸이 없다
    const spanned = (j) => after > 0 && after < before.rows && before.grid[after - 1][j] !== undefined && before.grid[after - 1][j] === before.grid[after][j];
    const merged = Array.from({ length: before.cols }, (_, j) => j).filter(spanned);
    const blocked = (cols) => cols.filter((j) => String(values[j] ?? '') !== '');
    const refuse = (cols) => {
      throw new Error(`표 ${n}의 새 ${after + 1}행에서 ${cols.map((j) => `${j + 1}열`).join('·')}은 위 칸과 세로로 병합된 자리라 값을 넣을 수 없습니다: `
        + `${cols.map((j) => `'${values[j]}'`).join(', ')} — 그 자리 값을 ''로 비우거나 병합이 끝난 행 뒤(after_row)에 넣으세요`);
    };
    if (blocked(merged).length) refuse(blocked(merged));
    if (after === 0) engine(() => this.doc.insertTableRow(s, p, c, 0, false), '행 추가');
    else engine(() => this.doc.insertTableRow(s, p, c, after - 1, true), '행 추가');
    const g = this._grid(t);
    const r0 = after; // 새 행 (0부터)
    const own = (j) => { const cell = g.grid[r0]?.[j]; return cell !== undefined && g.cells[cell].row === r0 && g.cells[cell].col === j; };
    // 엔진이 예상과 다르게 병합을 늘렸으면 (문서는 아직 저장 전) 값을 버리지 않고 거절
    const lost = blocked(values.map((_, j) => j).filter((j) => !own(j)));
    if (lost.length) refuse(lost);
    // 모양 본보기: 바로 아래 행(새 행에 밀려난 행), 맨 끝에 붙였으면 바로 위 행
    const ref = r0 + 1 < g.rows ? r0 + 1 : r0 - 1;
    values.forEach((v, j) => {
      const cell = g.grid[r0]?.[j];
      if (!own(j)) return;
      const text = String(v ?? '');
      this._setCellText(t, cell, text);
      const refCell = g.grid[ref]?.[j];
      if (refCell === undefined || refCell === cell) return;
      try {
        const csid = JSON.parse(this.doc.getCellCharPropertiesAt(s, p, c, refCell, 0, 0)).charShapeId;
        const psid = JSON.parse(this.doc.getCellParaPropertiesAt(s, p, c, refCell, 0)).paraShapeId;
        const paras = this.doc.getCellParagraphCount(s, p, c, cell);
        for (let k = 0; k < paras; k++) {
          if (psid !== undefined) call(this.doc.setCellParaShapeId(s, p, c, cell, k, psid), '칸 문단 모양');
          const len = this.doc.getCellParagraphLength(s, p, c, cell, k);
          if (csid !== undefined && len) call(this.doc.setCharShapeIdInCell(s, p, c, cell, k, 0, len, csid), '칸 글자 모양');
        }
      } catch {}
    });
    return { row: r0 + 1, merged: Array.from({ length: g.cols }, (_, j) => j).filter((j) => !own(j)).map((j) => j + 1) };
  }

  /** 표 n의 행 지우기 (1부터) */
  deleteTableRow(n, row) {
    const t = this._table(n);
    const dim = call(this.doc.getTableDimensions(t.section, t.paraIndex, t.controlIndex), '표 크기');
    if (!Number.isInteger(row) || row < 1 || row > dim.rowCount) throw new Error(`표 ${n}의 행 번호가 범위를 벗어났습니다: ${row} (전체 ${dim.rowCount}행)`);
    if (dim.rowCount === 1) throw new Error(`표 ${n}의 하나뿐인 행은 지울 수 없습니다 — 표를 지우려면 delete_paragraph로 표가 든 문단(${t.paragraph})을 지우세요`);
    engine(() => this.doc.deleteTableRow(t.section, t.paraIndex, t.controlIndex, row - 1), '행 지우기');
  }

  // ── 머리말·꼬리말 ───────────────────────────────────────

  /** 머리말/꼬리말 글: [{section, applyTo('양쪽'|'짝수쪽'|'홀수쪽'), text}] ({쪽}·{전체쪽}은 쪽 번호 자리) */
  headerFooter(kind) {
    const isH = kind === 'header';
    const out = [];
    for (let s = 0; s < this.doc.getSectionCount(); s++) {
      for (const applyTo of [0, 1, 2]) {
        let r;
        try { r = JSON.parse(this.doc.getHeaderFooter(s, isH, applyTo)); } catch { continue; }
        if (!r?.exists) continue;
        const text = String(r.text ?? '').replace(/\u0015/g, '{쪽}').replace(/\u0016/g, '{전체쪽}').replace(/\u0017/g, '{파일 이름}');
        out.push({ section: s, applyTo: r.label ?? ['양쪽', '짝수쪽', '홀수쪽'][applyTo], text });
      }
    }
    return out;
  }

  // 머리말/꼬리말 글을 모두 비운다 (모양은 첫 글자 것 유지). 못 비우면 false
  _clearHeaderFooter(s, isH) {
    try {
      const info = () => JSON.parse(this.doc.getHeaderFooter(s, isH, 0));
      for (let i = info().paraCount - 1; i > 0; i--) call(this.doc.mergeParagraphInHeaderFooter(s, isH, 0, i), '머리말 비우기');
      for (let k = 0; k < 3; k++) {
        const len = JSON.parse(this.doc.getHeaderFooterParaInfo(s, isH, 0, 0)).charCount ?? 0;
        if (!len) return info().paraCount === 1;
        call(this.doc.deleteTextInHeaderFooter(s, isH, 0, 0, 0, len), '머리말 비우기');
      }
    } catch {}
    return false;
  }

  /**
   * 머리말(kind='header')/꼬리말('footer') 정하기 — 모든 구역에 같은 글 (홀수·짝수쪽 따로 있던 것은 지움).
   * text 안의 {page}는 쪽 번호, {pages}는 전체 쪽 수. pageNumbers=true면 글 끝에 쪽 번호(글이 없으면 '- 1 -' 모양).
   * text가 비고 pageNumbers도 없으면 머리말/꼬리말을 지운다. → 'set' | 'removed'
   */
  setHeaderFooter(kind, text = '', { pageNumbers = false, align } = {}) {
    const isH = kind === 'header';
    let body = cleanText(text);
    if (pageNumbers && !/\{pages?\}/.test(body)) body = body ? `${body} {page}` : '- {page} -';
    const sections = this.doc.getSectionCount();
    const exists = (s, a) => { try { return JSON.parse(this.doc.getHeaderFooter(s, isH, a)).exists; } catch { return false; } };
    if (!body) {
      for (let s = 0; s < sections; s++) for (const a of [0, 1, 2]) if (exists(s, a)) engine(() => this.doc.deleteHeaderFooter(s, isH, a), '머리말 지우기');
      return 'removed';
    }
    // 쪽 번호만 있는 머리말/꼬리말은 따로 정하지 않으면 가운데
    if (!align && !body.replace(/\{pages?\}/g, '').replace(/[\s\-–—/|·.()[\]]/g, '')) align = 'center';
    const paraJson = align ? JSON.stringify(this.paraMods({ align })) : null;
    for (let s = 0; s < sections; s++) {
      for (const a of [1, 2]) if (exists(s, a)) engine(() => this.doc.deleteHeaderFooter(s, isH, a), '머리말 지우기');
      if (exists(s, 0) && !this._clearHeaderFooter(s, isH)) engine(() => this.doc.deleteHeaderFooter(s, isH, 0), '머리말 지우기');
      if (!exists(s, 0)) engine(() => this.doc.createHeaderFooter(s, isH, 0), isH ? '머리말 만들기' : '꼬리말 만들기');
      body.split('\n').forEach((line, i) => {
        let off = 0;
        if (i > 0) engine(() => this.doc.splitParagraphInHeaderFooter(s, isH, 0, i - 1, JSON.parse(this.doc.getHeaderFooterParaInfo(s, isH, 0, i - 1)).charCount), '머리말 줄 나누기');
        for (const part of line.split(/(\{pages?\})/)) {
          if (!part) continue;
          if (part === '{page}' || part === '{pages}') {
            off = engine(() => this.doc.insertFieldInHf(s, isH, 0, i, off, part === '{page}' ? 1 : 2), '쪽 번호 넣기').charOffset;
          } else {
            off = engine(() => this.doc.insertTextInHeaderFooter(s, isH, 0, i, off, part), '머리말 글 넣기').charOffset;
          }
        }
        if (paraJson) engine(() => this.doc.applyParaFormatInHf(s, isH, 0, i, paraJson), '머리말 정렬');
      });
    }
    return 'set';
  }

  // ── 각주·그림·쪽 설정 ───────────────────────────────────

  /** 각주: find(본문 글, 첫 번째) 바로 뒤에 각주를 달고 내용을 넣는다 → { number, paragraph } */
  addFootnote(find, text) {
    const m = this._firstMatch(find, { cells: false });
    const r = engine(() => this.doc.insertFootnote(m.sec, m.para, m.charOffset + m.length), '각주 넣기');
    const para = r.paraIdx ?? m.para;
    const info = engine(() => this.doc.getFootnoteInfo(m.sec, para, r.controlIdx), '각주 조회');
    const body = cleanText(text).replace(/\n/g, ' ');
    if (body) engine(() => this.doc.insertTextInFootnote(m.sec, para, r.controlIdx, 0, info.totalTextLen ?? 0, body), '각주 글 넣기');
    return { number: r.footnoteNumber ?? info.number, paragraph: this.numberOf(m.sec, para) };
  }

  // 구역 본문 크기(mm) { width, height } — 한컴 방식: 본문 높이 = 쪽 높이 - 위·아래 여백 - 머리말·꼬리말 자리
  _bodySizeMm(sec) {
    const pd = call(this.doc.getPageDef(sec), '쪽 설정 조회');
    const [w, h] = pd.landscape ? [pd.height, pd.width] : [pd.width, pd.height];
    return {
      width: (w - pd.marginLeft - pd.marginRight - (pd.marginGutter ?? 0)) / HU_PER_MM,
      height: (h - pd.marginTop - pd.marginBottom - pd.marginHeader - pd.marginFooter) / HU_PER_MM,
    };
  }

  /**
   * 그림 넣기 (글자처럼 취급하는 그림 하나만 든 새 문단).
   * src: 파일 경로 또는 Buffer. opts: { at, widthMm, heightMm, align(기본 'center'), description }
   * 크기를 안 주면 96dpi 원래 크기. 본문보다 넓거나 높으면 본문 안에 들어가게 줄인다 (가로세로 비율 유지)
   * → { paragraph, widthMm, heightMm, shrunk, fit('width'|'height'|null: 무엇에 맞춰 줄였는지) }
   */
  insertImage(src, { at, widthMm, heightMm, align = 'center', description = '' } = {}) {
    const bytes = Buffer.isBuffer(src) || src instanceof Uint8Array ? Buffer.from(src) : readFileSync(src);
    const img = imageInfo(bytes);
    if (!img.width || !img.height) throw new Error('그림의 가로·세로 크기를 읽지 못했습니다');
    const ratio = img.height / img.width;
    let w; let h;
    if (widthMm && heightMm) { w = widthMm; h = heightMm; } else if (widthMm) { w = widthMm; h = widthMm * ratio; } else if (heightMm) { h = heightMm; w = heightMm / ratio; } else { w = (img.width * 25.4) / 96; h = w * ratio; }
    if (!(w > 0 && h > 0) || w > 2000 || h > 2000) throw new Error(`그림 크기(mm)가 올바르지 않습니다: ${w}×${h}`);
    const paraJson = JSON.stringify(this.paraMods({ align }));
    const pos = this.newParagraphAt(at);
    let fit = null;
    const body = this._bodySizeMm(pos.sec);
    // 높이는 줄 간격 여유를 조금 남긴다 (꽉 채우면 문단이 본문보다 길어져 다음 쪽으로 밀림)
    const maxW = body.width; const maxH = body.height - 2;
    if (maxW > 10 && w > maxW) { h *= maxW / w; w = maxW; fit = 'width'; }
    if (maxH > 10 && h > maxH) { w *= maxH / h; h = maxH; fit = 'height'; }
    this._applyLook(pos.sec, pos.para, this._look({}));
    engine(() => this.doc.applyParaFormat(pos.sec, pos.para, paraJson), '문단 서식');
    const r = engine(() => this.doc.insertPicture(pos.sec, pos.para, 0, '', bytes, Math.round(w * HU_PER_MM), Math.round(h * HU_PER_MM),
      img.width, img.height, img.ext, String(description ?? '')), '그림 넣기');
    engine(() => this.doc.setPictureProperties(pos.sec, r.paraIdx ?? pos.para, r.controlIdx ?? 0, JSON.stringify({ treatAsChar: true })), '그림 배치');
    return { paragraph: this.numberOf(pos.sec, r.paraIdx ?? pos.para), widthMm: Math.round(w * 10) / 10, heightMm: Math.round(h * 10) / 10, shrunk: !!fit, fit };
  }

  /** 구역 쪽 설정 [{section, paper, orientation, widthMm, heightMm, margins: {top,bottom,left,right,header,footer,gutter}}] (mm) */
  pageSetups() {
    const out = [];
    for (let s = 0; s < this.doc.getSectionCount(); s++) {
      const pd = call(this.doc.getPageDef(s), '쪽 설정 조회');
      const a = Math.min(pd.width, pd.height) / HU_PER_MM; const b = Math.max(pd.width, pd.height) / HU_PER_MM;
      const paper = Object.entries(PAPERS).find(([, [x, y]]) => Math.abs(x - a) < 1.5 && Math.abs(y - b) < 1.5)?.[0] ?? '사용자 지정';
      const [w, h] = pd.landscape ? [pd.height, pd.width] : [pd.width, pd.height];
      out.push({
        section: s, paper, orientation: pd.landscape ? 'landscape' : 'portrait', widthMm: mmOf(w), heightMm: mmOf(h),
        margins: { top: mmOf(pd.marginTop), bottom: mmOf(pd.marginBottom), left: mmOf(pd.marginLeft), right: mmOf(pd.marginRight),
          header: mmOf(pd.marginHeader), footer: mmOf(pd.marginFooter), gutter: mmOf(pd.marginGutter) },
      });
    }
    return out;
  }

  /**
   * 쪽 설정. opts: { orientation('portrait'|'landscape'), paper('A4'|'A3'|'A5'|'B4'|'B5'|'Letter'|'Legal'),
   * margins_mm: {top, bottom, left, right, header, footer, gutter}, section(1부터, 생략하면 모든 구역) }
   * 한글 방식: 위·아래 여백은 머리말·꼬리말 자리와 별개다 (본문은 위 여백 + 머리말 아래에서 시작).
   */
  pageSetup({ orientation, paper, margins_mm: margins, section } = {}) {
    if (orientation === undefined && paper === undefined && margins === undefined) throw new Error('바꿀 쪽 설정이 없습니다 (orientation, paper, margins_mm 중 하나 이상)');
    if (orientation !== undefined && !['portrait', 'landscape'].includes(orientation)) throw new Error(`방향은 portrait 또는 landscape여야 합니다: ${orientation}`);
    let size;
    if (paper !== undefined) {
      const key = Object.keys(PAPERS).find((k) => k.toLowerCase() === String(paper).toLowerCase());
      if (!key) throw new Error(`용지 크기를 알 수 없습니다: ${paper} (가능: ${Object.keys(PAPERS).join(', ')})`);
      size = PAPERS[key];
    }
    const total = this.doc.getSectionCount();
    if (section !== undefined && (!Number.isInteger(section) || section < 1 || section > total)) throw new Error(`구역 번호가 범위를 벗어났습니다: ${section} (전체 ${total}개)`);
    const KEYS = { top: 'marginTop', bottom: 'marginBottom', left: 'marginLeft', right: 'marginRight', header: 'marginHeader', footer: 'marginFooter', gutter: 'marginGutter' };
    for (const k of Object.keys(margins ?? {})) {
      if (!KEYS[k]) throw new Error(`여백 이름을 알 수 없습니다: ${k} (top, bottom, left, right, header, footer, gutter)`);
      const v = Number(margins[k]);
      if (!(v >= 0 && v <= 300)) throw new Error(`여백 ${k}(mm)이 올바르지 않습니다: ${margins[k]}`);
    }
    const targets = section ? [section - 1] : Array.from({ length: total }, (_, i) => i);
    for (const s of targets) {
      const pd = call(this.doc.getPageDef(s), '쪽 설정 조회');
      const next = { ...pd };
      if (size) { next.width = Math.round(size[0] * HU_PER_MM); next.height = Math.round(size[1] * HU_PER_MM); }
      if (orientation) next.landscape = orientation === 'landscape';
      for (const [k, v] of Object.entries(margins ?? {})) next[KEYS[k]] = Math.round(Number(v) * HU_PER_MM);
      const [w, h] = next.landscape ? [next.height, next.width] : [next.width, next.height];
      if (w - next.marginLeft - next.marginRight < 10 * HU_PER_MM
        || h - next.marginTop - next.marginBottom - next.marginHeader - next.marginFooter < 10 * HU_PER_MM) {
        throw new Error('여백이 너무 커서 본문 자리가 남지 않습니다');
      }
      engine(() => this.doc.setPageDef(s, JSON.stringify(next)), '쪽 설정');
    }
    return targets.length;
  }

  // ── 살펴보기 ────────────────────────────────────────────

  /**
   * 문서 구조 요약 (hwp_inspect). opts: { offset: 건너뛸 문단 수, limit: 보여 줄 문단 수 }
   * → { format, pages, sections:[쪽 설정], paragraphCount, offset, limit, paragraphs:[{n, section, text, style, align, font, size, bold, italic, objects}],
   *     tables:[{n, paragraph, rows, cols, firstRow?}], fields:[{name, value, cell, paragraph}], styles:[이름], headers, footers, counts }
   * tables·fields는 문서 전체 목록이다. 표의 firstRow(앞 10칸, 칸마다 60자)는 문단 범위(offset < 문단 ≤ offset+limit) 안 표에만 붙는다.
   * 누름틀 값은 200자까지.
   */
  inspect({ offset = 0, limit = 150 } = {}) {
    const map = this._controlMap();
    const counts = { pictures: 0, shapes: 0, footnotes: 0, endnotes: 0, equations: 0 };
    for (const list of map.values()) {
      for (const c of list) {
        if (c.id === 'gso') { if (c.desc === '그림') counts.pictures++; else counts.shapes++; }
        else if (c.id === 'fn') counts.footnotes++;
        else if (c.id === 'en') counts.endnotes++;
        else if (c.id === 'eqed') counts.equations++;
      }
    }
    const tables = this.tables();
    const tableNo = new Map(tables.map((t, i) => [`${t.paragraph}:${t.controlIndex}`, i + 1]));
    const styleName = new Map(this.styles().map((s) => [s.id, s.name]));
    const total = this.paragraphCount;
    const paragraphs = [];
    let n = 0;
    for (let s = 0; s < this.doc.getSectionCount() && paragraphs.length < limit; s++) {
      for (let p = 0; p < this.doc.getParagraphCount(s) && paragraphs.length < limit; p++) {
        n++;
        if (n <= offset) continue;
        let style = ''; let para = {}; let ch = {};
        try { const st = JSON.parse(this.doc.getStyleAt(s, p)); style = st.name ?? styleName.get(st.id) ?? ''; } catch {}
        try { para = JSON.parse(this.doc.getParaPropertiesAt(s, p)); } catch {}
        try { ch = JSON.parse(this.doc.getCharPropertiesAt(s, p, 0)); } catch {}
        const objects = (map.get(n - 1) ?? []).filter((c) => !STRUCTURAL.has(c.id)).map((c) => {
          if (c.id === 'tbl') { const k = tableNo.get(`${n}:${c.index}`); const t = tables[k - 1]; return k ? `표 ${k}(${t.rows}행×${t.cols}열)` : '표'; }
          return c.id === 'gso' ? (c.desc || '그림·도형') : (CONTROL_KO[c.id] ?? (c.desc || c.id));
        });
        const text = this._paraText(s, p);
        paragraphs.push({
          n, section: s + 1, text: text.length > 200 ? `${text.slice(0, 200)}…` : text, style,
          align: ALIGN_KO[para.alignment] ?? para.alignment ?? '', leftIndentMm: para.marginLeft ? pxToMm(para.marginLeft) : 0,
          lineSpacing: para.lineSpacingType === 'Percent' ? `${Math.round(para.lineSpacing)}%` : undefined,
          font: ch.fontFamily ?? '', size: ch.fontSize ? ch.fontSize / 100 : undefined, bold: !!ch.bold, italic: !!ch.italic, objects,
        });
      }
    }
    let fields = [];
    try {
      fields = this.fields().filter((f) => f.name).map((f) => {
        const value = String(f.value ?? '');
        return {
          name: f.name, value: value.length > 200 ? `${value.slice(0, 200)}…` : value,
          // rhwp는 칸 안 누름틀도 cellField:false로 줄 때가 있어 위치 경로로도 본다
          cell: !!f.cellField || (f.location?.path ?? []).some((x) => x?.type === 'cell'),
          paragraph: f.location ? this.numberOf(f.location.sectionIndex ?? 0, f.location.paraIndex ?? 0) : undefined,
        };
      });
    } catch {}
    const inRange = (para) => para > offset && para <= offset + limit;
    return {
      format: String(this.format ?? '').toLowerCase(), pages: this.pageCount, sections: this.pageSetups(),
      paragraphCount: total, offset, limit, paragraphs,
      tables: tables.map((t, i) => {
        const o = { n: i + 1, paragraph: t.paragraph, rows: t.rows, cols: t.cols };
        if (inRange(t.paragraph)) o.firstRow = this._firstRow(t);
        return o;
      }),
      fields, styles: this.styles().map((s) => s.name), headers: this.headerFooter('header'), footers: this.headerFooter('footer'), counts,
    };
  }

  // ── 누름틀(필드): 서식 문서 채우기 ───────────────────────

  /**
   * 누름틀 목록 [{fieldId, name, guide, value, ...}]. 이름 없는 누름틀은 안내문이 이름이다 (엔진이 새 형식 '안내문'에 하는 대로, 옛 형식 '안내문;'에도).
   * 이름이 끝내 ''인 것은 누름틀이 아니다: 계산식·만든 날짜·사용자 정보·하이퍼링크·메모
   */
  fields() {
    return call(this.doc.getFieldList(), '필드 목록').map((f) => (f.name || f.fieldType !== 'clickhere' ? f : { ...f, name: guideOf(f.command) }));
  }

  /**
   * 누름틀 채우기: fill({ 성명: '홍길동', 날짜: '2026-10-17' }) → 채운 이름 목록.
   * 같은 이름 누름틀이 여럿이면 모두 채운다 (한컴 PutFieldText와 같게). 채운 칸 수는 lastFillCounts에.
   */
  fill(values) { return this.guarded(() => this._fill(values)); }

  _fill(values) {
    const done = []; const names = Object.keys(values);
    this.lastFillCounts = {};
    this._paragraphs(); const { targets } = this._plan;
    const known = new Set(targets.map((t) => t.name));
    for (const name of this.wideFields()) if (names.includes(name)) { this._keep(name, 'wide'); known.add(name); }
    for (const name of names) {
      const value = cleanText(values[name]);
      if (!known.has(name)) { call(this.doc.setFieldValueByName(name, value), `필드 '${name}' 채우기`); done.push(name); this.lastFillCounts[name] = 1; this.dirty = true; continue; }
      let n = 0;
      for (const { x, tok } of targets.filter((t) => t.name === name)) {
        const why = x.why ?? (tok === undefined ? 'other' : this._fillOne(x, tok, value));
        if (why) this._keep(name, why); else n++;
      }
      this.lastFillCounts[name] = n;
      if (n) this.dirty = true;
    }
    // 겹친 누름틀은 나중에 채운 쪽이 먼저 넣은 값을 지울 수 있다. 품은 쪽의 값은 나중에 채운 안쪽을 뺀 글이다
    for (const { name, x, tok } of targets) {
      if (!tok || x.why || !names.includes(name) || !this.lastFillCounts[name]) continue;
      const all = fieldsOf(x.q.toks); const me = all.find((f) => f.tok === tok);
      const later = (f) => targets.some((y) => y.tok === f && names.indexOf(y.name) > names.indexOf(name));
      const inner = all.filter((f) => f.outer.includes(tok) && later(f.tok));
      if (!inner.length && !me.outer.some(later)) continue;
      const own = charsOf(x.q.toks).filter((_, i) => i >= me.start && i < me.end && !inner.some((f) => i >= f.start && i < f.end)).join('');
      if (own !== cleanText(values[name])) { this.lastFillCounts[name]--; this._keep(name, 'nested'); }
    }
    for (const name of names) if (this.lastFillCounts[name] && !done.includes(name)) done.push(name);
    return done;
  }

  /** 문서에는 있지만 엔진의 목록에 없는 누름틀의 이름들: 여러 문단에 걸친 것, 숨은 설명 뒤의 것 */
  unlisted() {
    const listed = new Set(this.fields().map((f) => String(f.fieldId)));
    return [...new Set([...this.wideFields(), ...this._memory().filter((q) => !q.aside && this._isHwpx).flatMap((q) => fieldsOf(q.toks).filter((f) => f.type === 'CLICK_HERE' && f.name && !listed.has(f.no) && this._reaches(q.key)).map((f) => f.name))])];
  }

  /** 여러 문단에 걸친 누름틀의 이름들 (엔진의 목록에 없고, 채우지 못한다) */
  wideFields() {
    const list = this._plan ? this._paragraphs().list : this._memory();
    return [...new Set(list.filter((q) => !q.aside).flatMap((q) => openFields(q.toks)))];
  }

  /**
   * {{이름}}과 같은 글(pairs: [찾을 글, 바꿀 글])을 바꾸고 이어서 누름틀을 채운다 (한 묶음으로) → { counts: 쌍마다 바꾼 수, filled: 채운 누름틀 이름들 }
   * 문서에 없는 누름틀 이름은 건너뛴다
   */
  fillAll(pairs, values) {
    return this.guarded(() => {
      const counts = this.replaceAll(pairs);
      this._paragraphs();
      const known = new Set([...this._plan.targets.map((t) => t.name), ...this.wideFields()]);
      return { counts, filled: this._fill(Object.fromEntries(Object.entries(values).filter(([n]) => known.has(n)))) };
    });
  }

  // 누름틀 하나 채우기 → 못 하는 까닭 (채웠으면 null)
  _fillOne(x, tok, value) {
    const { q } = x; const fields = fieldsOf(q.toks);
    const me = tok ? fields.find((f) => f.tok === tok) : { start: 0, end: charsOf(q.toks).length, outer: [] }; // 이름 붙은 표 칸은 글 전체가 값이다
    const len = me.end - me.start; const next = fillToks(q.toks, me, value);
    if (charsOf(q.toks).slice(me.start, me.end).includes(NUMBER)) return 'number'; // 값 속의 번호를 지우게 된다
    if (String(this.format).toLowerCase() !== 'hwpx' && value && !fillHow(fields, me)) return 'joined';
    if (!value && (!len || (tok && tok.guide && !tok.old && charsOf(q.toks).slice(me.start, me.end).join('') === tok.guide))) return null; // 이미 비어 있다 (안내문뿐)
    return this._put(x, me.start, len, value, next, tok && me) ? null : 'joined';
  }

  // 엔진의 누름틀 목록 ↔ 훑은 문단의 누름틀 → [{ name, x: 문단, tok: 시작 표시 (칸 필드는 null) }]. 짝이 맞지 않으면 x.why
  _fieldTargets(paras) {
    const by = new Map(); const out = [];
    for (const f of this.fields()) {
      const at = fieldPlace(f);
      if (!at) { out.push({ name: f.name, x: { why: 'other' }, tok: null }); continue; }
      const key = keyAt(at.sec, at.para, at.path);
      if (!by.has(key)) by.set(key, { ...this._paragraphAt(at.sec, at.para, at.path), list: [] });
      by.get(key).list.push(f);
    }
    const spots = (list) => list.map((f) => `${f.fieldId ?? f.no}/${f.startCharIdx ?? f.start}/${f.endCharIdx ?? f.end}`).sort().join();
    for (const x of by.values()) {
      this._pairBody([x], paras);
      const mine = x.list.filter((f) => !f.cellField); const fields = x.q ? fieldsOf(x.q.toks) : [];
      if (!this._isHwpx && spots(mine) !== spots(fields.filter((f) => f.type !== 'MEMO' || mine.some((y) => String(y.fieldId) === f.no)))) x.why = 'other';
      for (const f of x.list) if (f.cellField || !this._isHwpx || fields.some((y) => y.no === String(f.fieldId))) out.push({ name: f.name, x, tok: f.cellField ? null : (fields.find((y) => y.no === String(f.fieldId) && y.start === f.startCharIdx) ?? fields.find((y) => y.no === String(f.fieldId)))?.tok });
    }
    // HWPX의 표시는 우리가 제자리에 놓으므로(arrange) 엔진이 놓친 누름틀도 채울 수 있다
    if (this._isHwpx) {
      const known = new Set(out.map((t) => t.tok));
      for (const q of paras.list) for (const f of q.aside ? [] : fieldsOf(q.toks)) {
        if (known.has(f.tok) || f.type !== 'CLICK_HERE' || !f.name || !this._reaches(q.key)) continue;
        const x = { ...this._paragraphAt(...placeOf(q.key)), list: [] };
        this._pairBody([x], paras); out.push({ name: f.name, x, tok: f.tok });
      }
    }
    return out;
  }

  /** 새 문단에 누름틀 추가 (label이 있으면 "label: [누름틀]" 형태) */
  addField(name, { label, guide = name } = {}) {
    [name, label, guide] = [name, label, guide].map((v) => cleanText(v).replace(/\n/g, ' '));
    const { sec, para } = this._newParagraph();
    let offset = 0;
    if (label) offset = call(this.doc.insertText(sec, para, 0, `${label}: `), '텍스트 삽입').charOffset;
    const len = this.doc.getParagraphLength(sec, para);
    if (len) call(this.doc.applyCharFormat(sec, para, 0, len, JSON.stringify(charProps())), '글자 서식');
    call(this.doc.applyParaFormat(sec, para, JSON.stringify({ alignment: 'justify' })), '문단 서식');
    // 누름틀 뒤에서 문단을 나누면 누름틀이 두 문단에 걸쳐 쪼개지므로, 다음 빈 문단을 먼저 만들어 둔다
    call(this.doc.splitParagraph(sec, para, offset), '문단 추가');
    this._fresh = true;
    call(this.doc.insertClickHereField(sec, para, offset, guide, '', name, true), '누름틀 삽입');
    return { section: sec, index: para };
  }

  // ── 출력 ────────────────────────────────────────────────

  /** 페이지를 SVG 문자열로 렌더링 (미리보기용) */
  svg(page = 0) { return this.doc.renderPageSvg(page); }

  /** 바이트로 내보내기: 'hwp' | 'hwpx' | 'hml' | 'hwt'(서식 파일: 원래 형식 그대로, 보통 hwp) */
  toBytes(format = 'hwp') {
    if (format === 'hwt') format = String(this.format).toLowerCase() === 'hwpx' ? 'hwpx' : 'hwp';
    if (format === 'hwp') return this.doc.exportHwp();
    if (format === 'hwpx') return this.doc.exportHwpx();
    if (format === 'hml') return this.doc.exportHml();
    throw new Error(`지원하지 않는 형식: ${format}`);
  }

  /** out에 저장하면 빠지거나 밀리는 것 안내 ('' = 없음): 엔진은 메모를 .hwp에 쓰지 못하고, .hwp에서 읽은 메모는 .hwpx에도 쓰지 못한다 */
  lossNote(out) {
    const to = extname(out).toLowerCase();
    if (this._isHwpx ? to !== '.hwp' : to !== '.hwpx' && !(to === '.hwp' && this.dirty)) return '';
    const notes = [];
    // .hwp의 메모는 문단만 알 수 있어 몇 개인지는 말하지 않는다
    const inHwp = () => { try { return this._memory().filter((q) => q.key.includes('memo')).length; } catch { return 0; } }; // 안내를 못 만든다고 저장을 막지는 않는다
    const n = this._isHwpx ? this.aside().filter((a) => a.where === '메모').length : this._memosLost ?? inHwp();
    if (n) notes.push(this._isHwpx ? `메모 ${n}개는 .hwp로 옮기지 못해 빠졌습니다 — 메모가 필요하면 .hwpx로 저장하세요`
      : '메모는 옮기지 못해 내용이 빠졌습니다 — 메모가 필요하면 한글에서 직접 고치거나 변환하세요');
    if (this._isHwpx) {
      // 엔진이 HWPX를 읽으며 이미 밀어 놓은 것 (형광펜·숨은 설명 뒤의 누름틀, 각주 바로 뒤의 번호)
      const now = this._memory(); const memos = new Set(now.flatMap((q) => q.toks.filter((t) => t.type === 'MEMO').map((t) => t.no)));
      const own = (q) => steady(q.toks.filter((t) => !(t.mark && memos.has(t.no))));
      const was = structure(this.doc); const moved = now.filter((q, i) => !sameParagraph(own(q), own(was[i]))).length;
      if (moved) notes.push(`문단 ${moved}개는 .hwp로 옮기며 누름틀·번호·그림의 자리가 밀렸습니다 — 자리가 중요하면 .hwpx로 저장하세요`);
    }
    return notes.join(' / ');
  }

  /**
   * source를 연 뒤 고친 것(dirty)을 out에 저장한다. 바뀐 것이 없으면 원본은 다시 쓰지 않고, 같은 형식의 다른 이름이면 그대로 복사한다
   * → 'saved' | 'copied' | 'same'
   */
  saveChanges(source, out) {
    const same = sameFile(source, out);
    let how = 'saved';
    if (this.dirty || extname(source).toLowerCase() !== extname(out).toLowerCase()) this.save(out);
    else if (same) return 'same';
    else { copyFileAtomic(source, out); how = 'copied'; }
    carryZone(source, out);
    return how;
  }

  // 쓸 바이트를 다시 열어 누름틀의 이름·차례·자리·값이 지금 문서와 같은지. 손대기 전에도 엔진이 어긋나게 쓰던 누름틀은 따지지 않는다
  _checkFields(bytes, format) {
    const mine = call(this.doc.getFieldList(), '필드 목록');
    if (!mine.length) return;
    if (format === 'hwpx') { // 쓴 것을 바로 읽어 메모리의 문단들과 견준다 (다시 열어 보면 엔진이 똑같이 잘못 읽어 모른다). 짝을 못 지은 문단이 있으면 아래에서 다시 열어 본다
      const list = this._memory(); const xs = readParagraphs(sectionXmls(bytes)); const order = xmlOrder(list, xs);
      const own = list.filter((q) => !q.master && q.toks.some((t) => t.mark)); const at = (q) => xs[order(q)]?.toks;
      if (own.some((q) => at(q) && !sameParagraph(withExtras(q.toks, at(q)), at(q)))) throw new Error(FIELD_LOST);
      if (own.every(at)) return;
    }
    const list = (doc) => { try { return call(doc.getFieldList(), '필드 목록'); } finally { doc.free(); } };
    const lost = fieldDiff(mine, list(new HwpDocument(bytes)));
    if (!lost.size) return;
    if (this._source) {
      const before = new HwpDocument(this._source);
      const odd = fieldDiff(call(before.getFieldList(), '필드 목록'), list(rewritten(before, format === 'hwpx' ? 'hwpx' : 'hwp')));
      before.free();
      if ([...lost].every((name) => odd.has(name))) return;
    }
    throw new Error(FIELD_LOST);
  }

  /** 저장. 형식은 확장자로 결정 (.hwp / .hwpx / .hwt / .hml) */
  save(path) {
    if (this.tracked) throw Object.assign(new Error(TRACKED_MESSAGE), { code: 'TRACKED' });
    const format = extname(path).slice(1).toLowerCase() || 'hwp';
    // 쓰는 도중 끊겨도 원본이 망가지지 않게: 같은 폴더 임시 파일에 다 쓴 뒤 바꿔 넣는다
    let bytes = this.toBytes(format);
    const { _settled: done } = this;
    const own = format === 'hwt' ? (this._isHwpx ? 'hwpx' : 'hwp') : format;
    // 채우기·바꾸기 뒤 그대로면 이미 다시 열어 본 것을 쓴다
    if (done && done.own === own && Buffer.compare(bytes, done.probe) === 0) ({ bytes } = done);
    else {
      if (own === 'hwpx') bytes = this._arranged(bytes);
      if (this.dirty && ['hwp', 'hwpx'].includes(own)) this._checkFields(bytes, own);
    }
    writeFileAtomic(path, bytes);
    return path;
  }

  close() { this.doc.free(); }
}
