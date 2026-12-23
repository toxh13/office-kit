// hwpmask.mjs — 복합 파일(hwp와, 문서 안에 든 OLE 개체)의 모든 스트림에서 글을 찾고, 고른 값을 가리고, 남은 곳을 찾는다 (개인정보 가리기용).
//   글자 수가 그대로인 '*'로만 덮어쓰므로 기록의 길이·자리가 틀어지지 않고, 나머지는 원래 파일 그대로다. 안에 든 zip·문서·글 파일은 열어서 가린다.
//   열지 못하는 것(암호·배포용 본문, 옛 doc·xls 개체, 매크로 …)은 글자 그대로 보이는 것만 가리고, 확인하지 못한 것으로 알린다.
import { deflateRawSync } from 'node:zlib';
import { utf16Text } from './csvtext.mjs';
import { checkAny, maskAny, scanAny } from './ooxmlmask.mjs';
import { kindOf, starEdits } from './partkind.mjs';

const BLANK_PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8//8/AwAI/AL+GwXJSwAAAABJRU5ErkJggg==', 'base64');
const streamsOf = (cfb) => cfb.entries.filter((e) => e.type === 2);
const headerOf = (cfb) => streamsOf(cfb).find((e) => e.path === 'FileHeader' && e.data.subarray(0, 17).toString('latin1') === 'HWP Document File')?.data;
const SECTION = /^(?:BodyText|ViewText)\//;
/** 암호·배포용 hwp: 본문이 암호로 바뀌어 있다 */
export const isLockedHwp = (cfb) => { const h = headerOf(cfb); return !!h && h.length >= 40 && (h.readUInt32LE(36) & 0b110) !== 0; };
// 짜임새를 아는 hwp 스트림 (날 글자로 보면 충분하다)
const HWP_KNOWN = /^(?:DocInfo|FileHeader|PrvText|PrvImage|BodyText\/.*|ViewText\/.*|Scripts\/(?:DefaultJScript|JScriptVersion)|DocOptions\/.*|\u0005?HwpSummaryInformation|RhwpHwpxOrigin)$/;
// 글이 들지 않거나 미리 보기 그림인 OLE 스트림
const OLE_KNOWN = /(?:^|\/)(?:\u0001(?:CompObj|Ole|OleLink)|\u0002OlePres\d+|\u0003\w+|\u0005\w+|Equation Native)$/;
const NATIVE = /(?:^|\/)\u0001Ole10Native$/;
const OPENED = new Set(['zip', 'cfb', 'xml', 'html', 'rtf', 'mime', 'text', 'none', 'media', 'quiet']);

/** 스트림의 내용. 압축돼 있으면 풀어서 → { data, pack(새 내용) → 스트림 바이트 } | null(풀면 한도를 넘는다) */
function contentOf(e, hwp, budget) {
  const same = { data: e.data, pack: (b) => b };
  if (!hwp || !e.data.length || /^(?:FileHeader|PrvText|PrvImage)$/.test(e.path)) return same;
  try { const b = budget.inflate(e.data); return b.length ? { data: b, pack: (x) => deflateRawSync(x) } : same; } catch (err) { return err.code === 'TOO_BIG' ? null : same; }
}

/** 모든 스트림을 한도 안에서 풀 수 있는가 */
export const cfbFits = (cfb, budget) => { const hwp = !!headerOf(cfb); return streamsOf(cfb).every((e) => contentOf(e, hwp, budget)); };

/** 포장된 파일(Ole10Native) → { data: 안의 파일, name, pack } | null */
function openNative(b) {
  try {
    let p = 6; const text = () => { const z = b.indexOf(0, p); if (z < 0) throw new Error('끝'); const s = b.subarray(p, z).toString('latin1'); p = z + 1; return s; };
    if (b.readUInt16LE(4) !== 2) { const n = b.readUInt32LE(0); return n && n <= b.length - 4 ? { data: b.subarray(4, 4 + n), name: '', pack: (x) => { const h = Buffer.alloc(4); h.writeUInt32LE(x.length); return Buffer.concat([h, x, b.subarray(4 + n)]); } } : null; }
    const name = text(); text(); p += 4; const n0 = b.readUInt32LE(p); p += 4 + n0;
    const size = b.readUInt32LE(p); const at = p + 4;
    if (at + size > b.length) return null;
    return { data: b.subarray(at, at + size), name: name.replace(/^.*[\\/]/, ''), pack: (x) => {
      const out = Buffer.concat([b.subarray(0, at), x, b.subarray(at + size)]);
      out.writeUInt32LE(x.length, at - 4); out.writeUInt32LE(b.readUInt32LE(0) + x.length - size, 0);
      return out;
    } };
  } catch { return null; }
}

// ── 이진 스트림의 글 ──

const WIDE = new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23]); // 여덟 글자를 차지하는 조판 부호
const SIGN = { 9: '\t', 10: '\n', 11: '\n', 13: '\n', 24: '-', 30: ' ', 31: ' ' };
/** 본문 구역 → 문단 글(조판 부호를 뺀 것)과 그 밖의 기록 [{ text, at }] | null(기록으로 읽히지 않음) */
function sectionViews(b) {
  const out = [];
  for (let p = 0; p < b.length;) {
    if (p + 4 > b.length) return null;
    const h = b.readUInt32LE(p); let size = h >>> 20; p += 4;
    if (size === 0xfff) { if (p + 4 > b.length) return null; size = b.readUInt32LE(p); p += 4; }
    if (p + size > b.length) return null;
    const from = p; const data = b.subarray(p, p + size); p += size;
    if ((h & 0x3ff) !== 67) { out.push(...rawViews(data, from)); continue; }
    const text = []; const spots = [];
    for (let i = 0; i * 2 + 1 < size;) {
      const c = data.readUInt16LE(i * 2); const s = c < 32 ? SIGN[c] : String.fromCharCode(c);
      if (s) { text.push(s); spots.push(from + i * 2); }
      i += WIDE.has(c) ? 8 : 1;
    }
    out.push({ text: text.join(''), at: (i) => [spots[i], 2], para: true });
  }
  return out;
}
const worth = (s) => s.includes('@') || /\d{2}|\d-\d/.test(s);
/** 한 바이트 글과, 짝수·홀수 자리에서 시작하는 두 바이트 글 */
function rawViews(b, from = 0) {
  const out = [];
  const one = b.toString('latin1'); if (worth(one)) out.push({ text: one, at: (i) => [from + i, 1] });
  for (const odd of [0, 1]) { const text = utf16Text(b, odd); if (worth(text)) out.push({ text, at: (i) => [from + odd + i * 2, 2], wide: true }); }
  return out;
}
const viewsIn = (e, data, hwp) => (hwp && SECTION.test(e.path) && sectionViews(data)) || rawViews(data);
/** 글자 수가 앞에 붙은 글은 그 수가 숫자·글자로 보여 앞이 이어진 것처럼 보인다 → 그 글만 떼어서도 찾는다 */
const prefixed = (find) => (text) => {
  const hits = find(text); const seen = new Set(hits.map((h) => h.at));
  for (const m of text.matchAll(/[\w.+-]/g)) {
    const n = m[0].charCodeAt(0); const s = text.slice(m.index + 1, m.index + 1 + n);
    if (s.length === n && worth(s) && !/[\u0000-\u0008\u000b-\u001f]/.test(s)) for (const h of find(s)) if (!seen.has(m.index + 1 + h.at)) { seen.add(m.index + 1 + h.at); hits.push({ ...h, at: m.index + 1 + h.at }); }
  }
  return hits;
};
const finderFor = (v, find) => (v.wide ? prefixed(find) : find);

/** 이진 내용에서 값의 숫자·글자를 '*'로 덮어쓴다 → 새 바이트 | null */
function starRaw(data, views, find, onHit) {
  let out = null; const done = new Set();
  for (const v of views) {
    for (const { at } of starEdits([v], finderFor(v, find), onHit)) {
      if (done.has(at)) continue;
      done.add(at); out ??= Buffer.from(data);
      const [, width] = v.para || v.wide ? [at, 2] : [at, 1];
      out[at] = 0x2a; if (width === 2) out[at + 1] = 0;
    }
  }
  return out;
}

// ── 찾기 ──

/** 스트림마다 든 글 → out.texts에 { part, text }, 열지 못한 것은 out.unread에 */
export async function scanCfb(cfb, name, out) {
  const hwp = !!headerOf(cfb); const at = name ? `${name}/` : '';
  await walk(cfb, name, hwp, out, async (e, data, inner) => {
    if (inner) { await scanAny(`${at}${e.path}`, data, out, inner.name); return; }
    const lines = [];
    for (const v of viewsIn(e, data, hwp)) {
      if (v.para) { for (const l of v.text.split('\n')) lines.push(l); continue; }
      if (!v.wide) continue;
      for (const s of v.text.split(/[\u0000-\u0008\u000b-\u001f]+/)) { const n = s.charCodeAt(0); lines.push(n >= 5 && n < s.length ? s.slice(1, n + 1) : s); }
    }
    if (e.path === 'PrvText' && data.length >= 1500) lines.pop(); // 글 중간에서 끊기므로 마지막 줄은 믿지 않는다
    const text = lines.filter(worth).join('\t\n');
    if (text) out.texts.push({ part: at + e.path, text });
  });
}

/** 스트림마다 fn(e, 내용, inner(열 수 있는 것) | null, pack). 열지 못한 것은 unread(이름들)에 */
async function walk(cfb, name, hwp, { unread, budget }, fn, { top = false } = {}) {
  const at = name ? `${name}/` : ''; const locked = isLockedHwp(cfb);
  // 본문이 먼저: 안에 든 큰 것이 한도를 다 쓰기 전에 본다
  for (const e of streamsOf(cfb).sort((a, b) => HWP_KNOWN.test(b.path) - HWP_KNOWN.test(a.path))) {
    if (hwp && locked && SECTION.test(e.path)) { unread.add(at + e.path); continue; }
    if (hwp && e.path === 'FileHeader') continue;
    const content = contentOf(e, hwp, budget); if (!content) { unread.add(at + e.path); continue; }
    const { data, pack } = content;
    if (hwp && HWP_KNOWN.test(e.path) && !['zip', 'cfb'].includes(kindOf(data).kind)) { await fn(e, data, null, pack); continue; }
    if (NATIVE.test(e.path)) {
      const n = openNative(data);
      if (n) { await fn(e, data.subarray(0, n.data.byteOffset - data.byteOffset), null, null); await fn(e, n.data, { name: n.name }, (x) => pack(n.pack(x))); continue; }
    }
    if (OPENED.has(kindOf(data, e.name).kind)) { await fn(e, data, { name: e.name }, pack); continue; }
    await fn(e, data, null, pack);
    // 옛 doc·xls·ppt 자체는 프로그램이 고친 것이라 그 안에 든 개체와 매크로만 말한다
    const object = top && !hwp ? /^(?:ObjectPool\/[^/]+|MBD\w+|(?:Macros|_VBA_PROJECT_CUR)(?=\/))/.exec(e.path)?.[0] : '';
    if (!OLE_KNOWN.test(e.path) && object !== undefined && (!hwp || !HWP_KNOWN.test(e.path))) unread.add(hwp ? at + e.path : (object ? at + object : name) || e.path);
  }
}

// ── 가리기 ──

/** cfb.entries를 고친다 → 바뀌었는가 */
export async function maskCfb(cfb, name, job) {
  const hwp = !!headerOf(cfb); let changed = false;
  await walk(cfb, name, hwp, { unread: new Set(), budget: job.budget }, async (e, data, inner, pack) => {
    if (hwp && e.path === 'PrvImage') { if (data.length && !data.equals(BLANK_PNG)) { e.data = BLANK_PNG; changed = true; } return; } // 첫 쪽이 그림으로 찍혀 있다
    if (!pack) return;
    let next;
    if (inner) next = await maskAny(inner.name, data, job);
    else {
      next = starRaw(data, viewsIn(e, data, hwp), job.find, (v) => { if (e.path !== 'PrvText') job.hit(v); });
      if (hwp && e.path === 'PrvText') next = Buffer.from(cutPreview(utf16Text(next ?? data)), 'utf16le');
    }
    if (next) { e.data = pack(next); changed = true; }
  });
  return changed;
}
/** 미리 보기는 글 중간에서 끊겨 번호의 앞부분만 남을 수 있다 → 마지막 줄(한 줄뿐이면 끝 40자)을 뺀다 */
export function cutPreview(text) {
  if (text.length < 900) return text;
  const at = text.trimEnd().lastIndexOf('\n');
  return text.slice(0, at > 0 ? at + 1 : text.length - 40);
}

// ── 남은 곳 ──

/** 값이 아직 든 스트림을 ctx.left(값, 이름)으로, 열지 못한 것을 ctx.unread에 */
export async function checkCfb(cfb, name, ctx, { top = false } = {}) {
  const hwp = !!headerOf(cfb); const at = name ? `${name}/` : '';
  await walk(cfb, name, hwp, ctx, async (e, data, inner) => {
    if (inner) { await checkAny(`${at}${e.path}`, data, ctx, inner.name); return; }
    for (const v of viewsIn(e, data, hwp)) for (const h of finderFor(v, ctx.find)(v.text)) ctx.left(h.value, at + e.path);
    if (!hwp) for (const [n, value] of ctx.find.doubles) if (data.includes(n)) ctx.left(value, at + e.path);
    if (/(^|\/)PowerPoint Document$/.test(e.path)) {
      let n = 0;
      for (const o of pptObjects(data, ctx.budget)) { const id = `${at}${e.path}/object${++n}`; ctx.unread.add(id); if (o) await checkAny(id, o, ctx); }
    }
  }, { top });
}

/** 옛 .ppt 본문 스트림에 든 개체(OLE 저장소 기록 0x1011)들. 앞에 크기를 적고 압축해 둔 것은 푼다. 풀지 못하면 null */
function* pptObjects(data, budget) {
  for (let i = 0; i + 8 <= data.length;) {
    const body = data.subarray(i + 8, i + 8 + data.readUInt32LE(i + 4));
    if (data.readUInt16LE(i + 2) === 0x1011) {
      let out = body;
      if (data.readUInt16LE(i) >> 4 === 1) try { out = budget.inflate(body.subarray(4), false); } catch { out = null; }
      yield out;
    }
    i += 8 + body.length;
  }
}
