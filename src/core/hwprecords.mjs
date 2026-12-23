// hwprecords.mjs — .hwp(복합 파일) 바이트에서 문단의 조각을 바로 읽는다. 모양은 hwpxsection.mjs의 readParagraphs와 같다.
// 엔진이 HWPX로 내보낸 것은 안내문이 든 누름틀 뒤의 표시와 개체를 밀어 쓰므로, 문단의 짜임새는 .hwp로 본다 (.hwp는 메모리의 것 그대로 나온다).
import { inflateRawSync } from 'node:zlib';
import { readCfb } from './cfb.mjs';
import { guideOf } from './hwpfields.mjs';

const WIDE = new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23]); // 여덟 자리를 차지하는 조판 부호
const PLAIN = { 10: '\n', 24: '-', 30: ' ', 31: ' ' };
const ASIDE = { head: true, foot: true, fn: true, en: true, tcmt: false }; // 값: 엔진이 닿는지
const FIELD = { clk: 'CLICK_HERE', hlk: 'HYPERLINK', usr: 'USER_INFO', ddt: 'DOC_DATE', dte: 'DATE', fmu: 'FORMULA', '%me': 'MEMO', unk: 'UNKNOWN' };
const TAG = { head: 66, text: 67, shape: 68, ctrl: 71, list: 72, body: [76, 77, 88], data: 87, memo: 93 };
const idOf = (b, at) => (b.length >= at + 4 ? b.toString('latin1', at, at + 4).split('').reverse().join('').trim() : '');

function* records(b) {
  for (let at = 0; at + 4 <= b.length;) {
    const h = b.readUInt32LE(at); at += 4;
    let size = h >>> 20; if (size === 0xfff) { size = b.readUInt32LE(at); at += 4; }
    yield { tag: h & 0x3ff, level: (h >>> 10) & 0x3ff, data: b.subarray(at, at + size) };
    at += size;
  }
}

/** 안내문이 그대로 든 누름틀은 빈 누름틀이다: 그 글자들에 hint를 단다 (엔진은 세지 않는다) */
export function markHints(toks) {
  toks.forEach((t, i) => {
    if (t.mark !== 'Begin' || t.type !== 'CLICK_HERE' || !t.guide || t.old) return; // 옛 형식의 안내문은 엔진이 값으로 센다
    let j = i + 1; let s = '';
    while (j < toks.length && toks[j].c !== undefined && !toks[j].sig) s += toks[j++].c;
    if (s === t.guide && toks[j]?.mark === 'End' && toks[j].no === t.no) for (let k = i + 1; k < j; k++) toks[k].hint = true;
  });
  return toks;
}

function finish(p) {
  const { text = Buffer.alloc(0), shapes = Buffer.alloc(0), ctrls } = p; let next = 0;
  let turn = 0; const styleAt = (at) => { while ((turn + 1) * 8 + 8 <= shapes.length && shapes.readUInt32LE((turn + 1) * 8) <= at) turn++; return shapes.length >= 8 ? String(shapes.readUInt32LE(turn * 8 + 4)) : ''; };
  const open = []; const toks = [];
  for (let at = 0; at + 2 <= text.length;) {
    const c = text.readUInt16LE(at); const s = styleAt(at / 2);
    if (!WIDE.has(c) || at + 16 > text.length) {
      at += 2;
      if (c >= 32) {
        const low = c >= 0xd800 && c < 0xdc00 && at + 2 <= text.length ? text.readUInt16LE(at) : 0;
        if (low >= 0xdc00 && low < 0xe000) { toks.push({ c: String.fromCharCode(c, low), s }); at += 2; } else toks.push({ c: String.fromCharCode(c), s });
      } else if (PLAIN[c]) toks.push({ c: PLAIN[c], s, x: true });
      continue;
    }
    at += 16;
    if (c === 9) { toks.push({ c: '\t', s, x: true }); continue; }
    if (c === 4) {
      const f = open.pop();
      toks.push({ mark: 'End', no: f?.no, sig: 'End', kind: 'End', s }); continue;
    }
    if (c < 9 && c !== 1 && c !== 2 && c !== 3) continue;
    if (c === 19 || c === 20) continue;
    const k = ctrls[next++]; const id = k?.id ?? idOf(text, at - 14);
    if (c === 3) { const t = { mark: 'Begin', no: k?.no, name: k?.name ?? '', type: k?.type, guide: k?.guide, old: k?.old, sig: 'Begin', kind: 'Begin', s }; open.push(t); toks.push(t); continue; }
    if (id === 'secd') continue;
    toks.push({ sig: `${id}/${k?.data.toString('latin1') ?? ''}`, tag: id, kind: id, s, ...(id === 'atno' ? { c: '\ufffc' } : {}) });
  }
  return markHints(toks);
}

/**
 * .hwp 바이트 → 문서 순서대로 모든 문단 [{ aside, far, master, key, toks }] (readParagraphs와 같다. kind = 개체의 종류)
 * key = 엔진이 부르는 자리 '구역,문단,개체,칸,문단,…', master = 바탕쪽의 문단 (HWPX에서는 다른 파일에 있다)
 */
export function hwpParagraphs(bytes) {
  const { entries } = readCfb(Buffer.from(bytes));
  const file = entries.find((e) => e.path === 'FileHeader')?.data; const packed = !file || (file.readUInt32LE(36) & 1) === 1;
  const sections = entries.filter((e) => e.type === 2 && /^BodyText\/Section\d+$/.test(e.path)).sort((a, b) => a.path.length - b.path.length || (a.path < b.path ? -1 : 1));
  const out = [];
  for (const [sec, e] of sections.entries()) {
    let top = -1;
    const paras = []; const seen = new Set(); let memo = false; // paras: 열린 문단 (바깥 → 안)
    for (const { tag, level, data } of records(packed ? inflateRawSync(e.data) : e.data)) {
      if (tag === TAG.memo) { memo = true; if (paras.length) paras[0].ctrl = null; paras.length = Math.min(paras.length, 1); continue; } // 메모는 구역의 끝 문단에 달린다
      if (tag === TAG.head) {
        while (paras.length && paras.at(-1).level >= level) paras.pop();
        const owner = paras.at(-1); const box = owner?.box;
        const at = owner?.ctrl; const key = !owner ? [sec, ++top] : at ? [...owner.p.key, owner.p.ctrls.length - 1, Math.max(0, at.lists - 1), ++at.para] : [...owner.p.key, 'memo', out.length];
        const p = { level, ctrls: [], key, master: !!owner?.p.master || at?.k.id === 'secd', aside: memo || !!owner?.p.aside || !!box || at?.k.id === 'secd', far: memo || !!owner?.p.far || !!owner?.p.aside || !!(box && (!box.ok || owner.level > 0)) };
        paras.push({ level, p, box: null, ctrl: null }); out.push(p);
        continue;
      }
      while (paras.length && paras.at(-1).level >= level) paras.pop();
      const at = paras.at(-1); if (!at) continue;
      if (level === at.level + 1) {
        if (tag === TAG.text) at.p.text = data;
        else if (tag === TAG.shape) at.p.shapes = data;
        else if (tag === TAG.ctrl) {
          const id = idOf(data, 0); const k = { id, data }; at.p.ctrls.push(k); at.ctrl = { k, lists: 0, para: -1, body: false };
          at.box = null;
          if (Object.hasOwn(ASIDE, id)) {
            const kind = `${id}/${id === 'head' || id === 'foot' ? data.readUInt32LE(4) : out.length}`;
            at.box = { ok: ASIDE[id] && !seen.has(kind) }; seen.add(kind);
          }
          if (id[0] === '%') {
            const n = data.length >= 11 ? data.readUInt16LE(9) : 0; const command = data.toString('utf16le', 11, 11 + n * 2);
            Object.assign(k, { type: FIELD[id.slice(1)] ?? id, no: data.length >= 15 + n * 2 ? String(data.readUInt32LE(11 + n * 2)) : '', guide: guideOf(command), old: !command.includes('Direction:') });
          }
        }
      } else if (at.ctrl) {
        const { ctrl } = at;
        if (TAG.body.includes(tag) && level === at.level + 2) { ctrl.body = true; if (ctrl.caption) { at.box = null; ctrl.caption = false; } }
        else if (tag === TAG.list && level >= at.level + 2) {
          ctrl.para = -1;
          if (!ctrl.body && ['tbl', 'gso', 'eqed'].includes(ctrl.k.id)) { ctrl.caption = true; at.box = { ok: false }; } else ctrl.lists++;
        }
        else if (tag === TAG.data && level === at.level + 2 && ctrl.k.type === 'CLICK_HERE') ctrl.k.name = nameIn(data).replace(/^XML:set:[\s\S]*/, '');
      }
    }
  }
  return out.map((p) => ({ aside: p.aside, far: p.far, master: p.master, key: p.key.join(), toks: finish(p) }));
}

// 누름틀의 이름: 매개변수 묶음의 글 하나 (id 2, 개수 2, …, 항목 id 2, 종류 2, 길이 2, 글)
function nameIn(b) {
  for (let at = 0; at + 6 <= b.length; at += 2) {
    if (b.readUInt16LE(at) !== 0x4000 || b.readUInt16LE(at + 2) !== 1) continue;
    const n = b.readUInt16LE(at + 4);
    if (at + 6 + n * 2 <= b.length) return b.toString('utf16le', at + 6, at + 6 + n * 2);
  }
  return '';
}
