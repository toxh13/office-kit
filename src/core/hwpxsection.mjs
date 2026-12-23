// hwpxsection.mjs — HWPX 구역 XML을 그대로 들여다보고, 엔진이 잘못 쓴 누름틀 자리를 바로잡는다 (동기).
// rhwp 엔진이 알려 주지 않는 것: 본문 밖의 글(머리말·각주 …)이 어디까지 있는지, 변경 추적이 들어 있는지
import { crc32, deflateRawSync, inflateRawSync } from 'node:zlib';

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

/** ZIP 바이트에서 이름이 맞는 파일을 edit(글)로 고친 새 ZIP (바뀐 것이 없으면 그대로) */
function editZipTexts(bytes, wanted, edit) {
  const texts = new Map(zipTexts(bytes, wanted).map((f) => [f.name, [f.text, edit(f.text)]]).filter(([, [a, b]]) => a !== b));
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

const SECTION = /^Contents\/section\d+\.xml$/i;
/** HWPX 바이트 → 구역 XML들 (구역 순서) */
export function sectionXmls(bytes) {
  const no = (n) => Number(/(\d+)\.xml$/.exec(n)[1]);
  return zipTexts(bytes, SECTION).sort((a, b) => no(a.name) - no(b.name)).map((f) => f.text);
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
const attr = (s, name) => { const m = new RegExp(`\\s${name}="([^"]*)"`).exec(s); return m ? unescape(m[1]) : ''; };

// 엔진의 글에서 자동 번호는 빈칸 한 글자로 보이고, 다른 개체는 자리를 차지하지 않는다
export const NUMBER = '\ufffc';
export const OBJECT = '\ufffb';

const seenLength = (para) => [...para.text.replaceAll(OBJECT, '')].length;
const object = (para) => para?.flow.objects.push(seenLength(para));
const begin = (para, attrs) => para.flow.marks.push([attr(attrs, 'id'), 'Begin']) && para.open.push({ no: attr(attrs, 'id'), start: seenLength(para), outer: para.open.map((f) => f.no) });

/**
 * { parts: 본문 밖의 글, flow }. parts: [{ where, paras: [{ text, ok }], fields: [누름틀 이름] }]
 * ok = 엔진이 고칠 수 있는 자리. 머리말·각주 안의 표·글상자, 표 칸 안의 각주, 같은 종류의 두 번째 머리말, 캡션, 숨은 설명·메모는 고칠 수 없다.
 * 자동 번호(쪽 번호 등) 자리는 NUMBER, 그 밖의 개체 자리는 OBJECT로 둔다.
 * flow: 문서 순서대로 모든 문단 [{ text, aside, fields }]. text = 엔진에서 보이는 글(자동 번호 자리만 NUMBER), aside = 본문 밖,
 * marks = 누름틀 시작·끝 표시의 차례 [[no, 'Begin' | 'End']], objects = 글자처럼 놓인 개체(표·그림·각주)의 자리들, fields = 누름틀·하이퍼링크 등의 자리 [{ no, start, end, outer: 품은 것들의 no }] (글자 단위)
 */
export function scanSections(xmls) {
  const out = []; const flow = [];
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
        if (memo && para) begin(para, attrs); else if (/Note$/.test(tag)) object(para);
        if (empty) continue;
        const kind = `${tag}/${attr(attrs, 'applyPageType')}`;
        const first = !seen.has(kind);
        if (tag === 'header' || tag === 'footer') seen.add(kind);
        const ok = depth === 0 && !memo && tag !== 'hiddenComment' && tag !== 'caption' && (first || tag.endsWith('Note'));
        const part = { where: memo ? '메모' : WHERE[tag], paras: [], fields: [] };
        out.push(part); boxes.push({ part, depth, ok, tag });
      } else if (tag === 'subList') { if (!empty) depth += close ? -1 : 1; }
      else if (tag === 'p') {
        if (close) { if (para) { paras.pop(); para.flow.text = para.text.replaceAll(OBJECT, ''); } }
        else if (!empty) {
          const np = { text: '', ok: !!box && box.ok && depth === box.depth + 1, flow: { text: '', aside: !!box, fields: [], marks: [], objects: [] }, open: [] };
          flow.push(np.flow);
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
      if (tag === 'fieldBegin') begin(para, attrs);
      if (tag === 'pos' && attr(attrs, 'treatAsChar') === '1') object(para);
      if (tag === 'fieldEnd') {
        para.flow.marks.push([attr(attrs, 'beginIDRef'), 'End']);
        const i = para.open.findLastIndex((f) => f.no === attr(attrs, 'beginIDRef'));
        if (i >= 0) para.flow.fields.push({ ...para.open.splice(i, 1)[0], end: seenLength(para) });
      }
      if (tag === 'fieldBegin' && box && attr(attrs, 'type') === 'CLICK_HERE') box.part.fields.push(attr(attrs, 'name'));
    }
  }
  return { parts: out, flow };
}

/** 누름틀의 끝 표시가 시작 표시보다 앞에 있는지 (그런 파일을 열면 누름틀이 사라진다). ids: 볼 누름틀 번호들 */
export function brokenField(xmls, ids) {
  for (const xml of xmls) {
    const ended = new Set();
    for (const m of xml.matchAll(/<(?:[\w-]+:)?field(Begin|End)\b((?:"[^"]*"|[^>"])*)>/g)) {
      const no = attr(m[2], m[1] === 'End' ? 'beginIDRef' : 'id');
      if (m[1] === 'End') ended.add(no); else if (ended.has(no) && ids.has(no)) return true;
    }
  }
  return false;
}

/**
 * 엔진이 HWPX로 쓸 때 어긋난 누름틀 표시를 제자리로 옮긴다 (빈 누름틀로 시작하는 문단에 글을 넣으면 뒤 표시들이 앞으로 몰린다).
 * places: 문단마다 [{ no, kind, at }] — 표시의 원래 차례와 있어야 할 자리(글자 단위)
 */
export function placeFields(bytes, places) {
  const of = new Map(places.flatMap((list) => list.map((m) => [`${m.no}${m.kind}`, { ...m, list }])));
  return editZipTexts(bytes, SECTION, (xml) => {
    const paras = []; const edits = []; let ctrl = 0; let field = null; let inText = null;
    const TAG = /<(\/?)((?:[\w-]+:)?)([\w-]+)((?:"[^"]*"|[^>"])*?)(\/?)>|([^<]+)/g;
    for (let m = TAG.exec(xml); m; m = TAG.exec(xml)) {
      const [all, close, , tag, attrs, empty, chars] = m; const q = paras.at(-1);
      if (chars !== undefined) {
        // 글자마다 XML 안의 자리 (엔티티 하나 = 한 글자)
        if (inText && q) for (const c of chars.matchAll(/&[^;]+;|[\s\S]/gu)) q.chars.push({ at: m.index + c.index, text: inText, first: !inText.used++ });
      } else if (tag === 'p' && !empty) {
        if (!close) paras.push({ chars: [], marks: [], end: 0 }); else { const done = paras.pop(); if (done.marks.length) edits.push(...moved(xml, done, of)); }
      } else if (tag === 'ctrl' && !close) ctrl = m.index;
      else if (tag === 'autoNum' && !close) q?.chars.push({ at: ctrl, text: { from: ctrl }, first: true });
      else if (/^field(?:Begin|End)$/.test(tag) && !close && q) {
        const kind = tag.slice(5); const mark = { key: `${attr(attrs, kind === 'Begin' ? 'id' : 'beginIDRef')}${kind}`, from: ctrl, to: 0, at: q.chars.length };
        q.marks.push(mark); (field ??= []).push({ mark, q });
      } else if (tag === 'ctrl' && close) {
        const i = field?.findLastIndex((f) => f.q === q && !f.mark.to) ?? -1;
        if (i >= 0 && field[i].mark.from < m.index) field.splice(i, 1)[0].mark.to = m.index + all.length;
      } else if (tag === 't') { if (close) { if (q) q.end = m.index + all.length; inText = null; } else if (!empty) inText = { from: m.index, open: all, close: all.replace(/^<([^\s>]+)[^]*$/, '</$1>'), used: 0 }; }
      else if (inText && !close && /^(?:tab|lineBreak|nbSpace|fwSpace|hyphen)$/.test(tag)) q?.chars.push({ at: m.index, text: inText, first: !inText.used++ });
    }
    let out = xml;
    for (const e of edits.map((x, i) => ({ ...x, i })).sort((a, b) => b.from - a.from || b.i - a.i)) out = out.slice(0, e.from) + e.put + out.slice(e.to);
    return out;
  });
}

// 문단 하나에서 어긋난 표시를 옮기는 고침들 [{ from, to, put }]
function moved(xml, q, of) {
  const list = of.get(q.marks[0].key)?.list;
  const span = new Map(q.marks.map((m) => [m.key, m]));
  if (!list || list.length !== q.marks.length || span.size !== list.length || list.some((m) => !span.get(`${m.no}${m.kind}`)?.to)) return [];
  if (list.every((m, i) => q.marks[i].key === `${m.no}${m.kind}` && q.marks[i].at === m.at)) return [];
  const edits = q.marks.map((m) => ({ from: m.from, to: m.to, put: '' }));
  for (const at of new Set(list.map((m) => m.at))) {
    const put = list.filter((m) => m.at === at).map((m) => { const s = span.get(`${m.no}${m.kind}`); return xml.slice(s.from, s.to); }).join('');
    const c = q.chars[at];
    if (!c) edits.push({ from: q.end, to: q.end, put });
    else if (c.first) edits.push({ from: c.text.from, to: c.text.from, put });
    else edits.push({ from: c.at, to: c.at, put: `${c.text.close}${put}${c.text.open}` });
  }
  return edits;
}
