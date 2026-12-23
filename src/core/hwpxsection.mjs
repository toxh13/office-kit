// hwpxsection.mjs — HWPX 구역 XML을 그대로 들여다본다 (동기, 읽기만).
// rhwp 엔진이 알려 주지 않는 것: 본문 밖의 글(머리말·각주 …)이 어디까지 있는지, 변경 추적이 들어 있는지
import { inflateRawSync } from 'node:zlib';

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

const isZip = (bytes) => bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b;

/** HWPX 바이트 → 구역 XML들 (구역 순서) */
export function sectionXmls(bytes) {
  const no = (n) => Number(/(\d+)\.xml$/.exec(n)[1]);
  return zipTexts(bytes, /^Contents\/section\d+\.xml$/i).sort((a, b) => no(a.name) - no(b.name)).map((f) => f.text);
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

/**
 * { parts: 본문 밖의 글, numbered }. parts: [{ where, paras: [{ text, ok }], fields: [누름틀 이름] }]
 * ok = 엔진이 고칠 수 있는 자리. 머리말·각주 안의 표·글상자, 표 칸 안의 각주, 같은 종류의 두 번째 머리말, 캡션, 숨은 설명·메모는 고칠 수 없다.
 * 자동 번호(쪽 번호 등) 자리는 NUMBER, 그 밖의 개체 자리는 OBJECT로 둔다.
 * numbered: 자동 번호가 든 문단(본문·칸 포함)의 글들
 */
export function scanSections(xmls) {
  const out = []; const numbered = [];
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
        if (close) { if (paras.pop()?.text.includes(NUMBER)) numbered.push(para.text); }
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
  return { parts: out, numbered };
}
