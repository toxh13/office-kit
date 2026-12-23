// hwpmask.mjs — hwp(복합 파일)의 모든 스트림에서 글을 찾고, 고른 값을 가리고, 남은 곳을 찾는다 (개인정보 가리기용).
//   본문은 rhwp가 바꾸지만 미리 보기(PrvText·PrvImage), 문서 정보(만든 사람), 링크 주소 등은 원래대로 남긴다.
//   글자 수가 그대로인 '*'로만 덮어쓰므로 기록의 길이·자리가 틀어지지 않는다. 안에 든 그림·개체(BinData)는 가리지 못한다 (남은 곳으로 알린다).
import { deflateRawSync, inflateRawSync } from 'node:zlib';
import { isCfb, readCfb } from './cfb.mjs';
import { utf16Text } from './csvtext.mjs';
import { makeFinder } from './ooxmlmask.mjs';

const PLAIN = /^(?:FileHeader|PrvText|PrvImage)$/;
const BLANK_PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8//8/AwAI/AL+GwXJSwAAAABJRU5ErkJggg==', 'base64');
const streamsOf = (cfb) => cfb.entries.filter((e) => e.type === 2);
const embedded = (e) => /^BinData\//.test(e.path);
/** 압축을 푼 내용 | null(압축하지 않은 스트림) */
function inflated(e) {
  if (PLAIN.test(e.name) || !e.data.length) return null;
  try { const b = inflateRawSync(e.data); return b.length ? b : null; } catch { return null; }
}
/** 암호·배포용 문서의 본문은 읽을 수 없다 → 그 스트림 이름 */
function locked(cfb) {
  const head = streamsOf(cfb).find((e) => e.path === 'FileHeader')?.data;
  if (!head || head.length < 40 || !(head.readUInt32LE(36) & 0b110)) return [];
  return streamsOf(cfb).filter((e) => /^(?:BodyText|ViewText)\//.test(e.path)).map((e) => e.path);
}
// 한 바이트 글과, 짝수·홀수 자리에서 시작하는 두 바이트 글
const VIEWS = [
  { text: (b) => b.toString('latin1'), at: (i) => i, width: 1 },
  { text: (b) => utf16Text(b), at: (i) => i * 2, width: 2 },
  { text: (b) => utf16Text(b, 1), at: (i) => 1 + i * 2, width: 2 },
];

/** 본문 밖의 스트림에 든 글 → [{ part, text }] (scanDocument용. 문자열 앞의 글자 수는 뗀다) */
export function hwpTexts(buf) {
  const out = [];
  for (const e of streamsOf(readCfb(buf))) {
    if (embedded(e) || /^(?:FileHeader|PrvImage)$/.test(e.name)) continue;
    const data = inflated(e) ?? e.data; const lines = [];
    for (const v of VIEWS.slice(1)) {
      for (const run of v.text(data).split(/[\u0000-\u0008\u000b-\u001f]+/)) {
        if (run.length < 5 || !(run.includes('@') || /\d{2}/.test(run))) continue;
        const n = run.charCodeAt(0);
        lines.push(n >= 5 && n < run.length ? run.slice(1, n + 1) : run);
      }
    }
    // 미리 보기는 글 중간에서 끊기므로 마지막 줄은 믿지 않는다
    if (e.name === 'PrvText' && e.data.length >= 1500) lines.pop();
    if (lines.length) out.push({ part: e.path, text: lines.join('\t\n') });
  }
  return out;
}

/** 같은 글자 수로 가린 꼴에서 '*'인 자리들 */
function stars(value, masked) {
  if (masked.length !== value.length) { // 메일 주소의 아이디가 짧으면 가린 꼴이 더 길다
    const id = value.indexOf('@'); const keep = Math.min(2, id - 1);
    masked = id < 0 ? '*'.repeat(value.length) : value.slice(0, keep) + '*'.repeat(id - keep) + value.slice(id);
  }
  return [...masked].flatMap((c, i) => (c === '*' ? [i] : []));
}

/** 고른 값을 모든 스트림에서 가린다. pairs: [[값, 가린 글]], preview: 미리 보기에 넣을 글 → Map(값 → 가린 수). cfb.entries를 고친다 */
export function hwpMask(cfb, pairs, preview) {
  const counts = new Map(); const spots = new Map(pairs.map(([v, m]) => [v, stars(v, m)]));
  const find = makeFinder(pairs.map(([v]) => v), { loose: true });
  for (const e of streamsOf(cfb)) {
    if (e.name === 'PrvImage') { if (e.data.length) e.data = BLANK_PNG; continue; } // 첫 쪽이 그림으로 찍혀 있다
    if (e.name === 'PrvText') { e.data = Buffer.from(preview.slice(0, Math.max(40, e.data.length >> 1)), 'utf16le'); continue; }
    if (embedded(e) || e.name === 'FileHeader') continue;
    const open = inflated(e); const data = Buffer.from(open ?? e.data); let hit = false;
    for (const v of VIEWS) {
      for (const { value, at } of find(v.text(data))) {
        for (const i of spots.get(value)) { data[v.at(at + i)] = 0x2a; if (v.width === 2) data[v.at(at + i) + 1] = 0; }
        counts.set(value, (counts.get(value) ?? 0) + 1); hit = true;
      }
    }
    if (hit) e.data = open ? deflateRawSync(data) : data;
  }
  return counts;
}

/** 값이 아직 든 스트림 → Map(값 → [스트림 이름]). 읽을 수 없는 본문은 모든 값에 대해 남은 곳으로 친다 */
export function hwpLeft(cfb, values) {
  const found = new Map(); const find = makeFinder(values, { loose: true });
  const add = (value, name) => { if (!found.has(value)) found.set(value, new Set()); found.get(value).add(name); };
  for (const e of streamsOf(cfb)) {
    for (const b of [e.data, inflated(e)]) if (b) for (const v of VIEWS) for (const { value } of find(v.text(b))) add(value, e.path);
  }
  for (const name of locked(cfb)) for (const v of values) add(v, name);
  return new Map([...found].map(([v, set]) => [v, [...set]]));
}

/** 꾸러미가 아닌 파일(.doc·.xls·.ppt·.csv …)에 값이 남았는지 → Map(값 → [자리]) */
export function leftInBytes(buf, values) {
  if (isCfb(buf)) return hwpLeft(readCfb(buf), values);
  const find = makeFinder(values);
  const hits = new Set([...VIEWS.map((v) => v.text(buf)), buf.toString('utf8')].flatMap((t) => find(t).map((x) => x.value)));
  return new Map([...hits].map((v) => [v, ['본문']]));
}
