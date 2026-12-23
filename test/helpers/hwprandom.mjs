// 무작위 문서로 한 가지 규칙을 확인한다: 채우거나 바꾼 글은 제자리에 있고 나머지(다른 누름틀·개체·글)는 그대로이거나,
// 고치지 않고 이름과 까닭을 알린다. 셈은 소스 코드를 쓰지 않고 여기서 따로 한다.
import { readFileSync } from 'node:fs';
import { Hwp } from '../../src/core/hwp.mjs';
import { hwpParagraphs } from '../../src/core/hwprecords.mjs';
import { sectionXmls } from '../../src/core/hwpxsection.mjs';
import { append, autoNum, field, floating, guided, hidden, indexMark, makeHwpx, marked, note, p, pageNum, sub, t, table, textbox } from './hwpx.mjs';

/** 씨앗 → 0 이상 n 미만의 정수를 내는 함수 */
export function dice(seed) {
  let a = seed * 2654435761 >>> 0;
  return (n) => { a = (a + 0x6d2b79f5) >>> 0; let x = Math.imul(a ^ (a >>> 15), 1 | a); x = (x + Math.imul(x ^ (x >>> 7), 61 | x)) ^ x; return ((x ^ (x >>> 14)) >>> 0) % n; };
}

const WORDS = ['가', '나', '다', '가나', ' ', '나 가', '😀', '(인)', '가😀', ': ', '다다'];
const VALUES = ['김철수', '가', '😀나', '홍 길동', 'x\ty', '값\n둘', '다다', '한'];
export const NAMES = ['A', 'B', 'C'];
const GUIDE = '안내문'; // 다른 글에는 없는 글자들
const OBJECTS = {
  T: () => table(t('칸')), t: () => floating(table(t('칸'))), P: () => '<pic/>', p: () => '<floatpic/>', R: () => textbox(t('상자')), r: () => floating(textbox(t('상자'))),
  N: () => note('footNote', '주'), G: pageNum, '#': autoNum, H: () => hidden('숨'), I: () => indexMark('색인'),
};
export const KINDS = Object.keys(OBJECTS);

/** 문단 하나: 누름틀 n개(빈 것과 찬 것), 그 앞·사이·뒤에 글과 개체 */
export function randomParagraph(rnd, n, kinds = KINDS) {
  const pick = (list) => list[rnd(list.length)];
  const words = (max) => Array.from({ length: rnd(max + 1) }, () => (!rnd(12) ? marked(pick(['가나', '다 나'])) : rnd(8) ? t(pick(WORDS)) : sub('<hp:t>가<hp:tab width="1000" leader="0" type="1"/>나</hp:t>').replace(/<\/?hp:subList[^>]*>/g, ''))).join('');
  const spot = () => words(2) + (rnd(3) ? '' : OBJECTS[pick(kinds)]() + words(1));
  let out = spot();
  for (let i = 0; i < n; i++) out += (rnd(5) < 2 ? guided(NAMES[i], GUIDE) : field(NAMES[i], rnd(3) ? '' : pick(['가', '가나', '나 다', '😀']))) + spot();
  return p(out);
}

/** 구역 XML → 문단마다 한 줄: '[A' 누름틀 A 시작, ']' 끝, 개체는 대문자, 자동 번호 '#'. 품은 문단은 따로 한 줄 */
export function linesOf(xmls) {
  const out = []; const open = []; let inText = false;
  const MARK = { autoNum: '#', lineBreak: '\n', tab: '\t', tbl: 'T', pic: 'P', rect: 'R', footNote: 'N', pageNum: 'G', hiddenComment: 'H', indexmark: 'I', fieldEnd: ']' };
  for (const [tag, close, name, empty, chars] of xmls.join('').matchAll(/<(\/?)hp:(\w+)(?:"[^"]*"|[^>"])*?(\/?)>|<[^>]*>|([^<]+)/g)) {
    if (name === 'p') { if (close) open.pop(); else { open.push(out.length); out.push(''); } }
    else if (name === 't') inText = !close && !empty;
    else if (chars) { if (inText) out[open.at(-1)] += chars; }
    else if (!close && name === 'fieldBegin') out[open.at(-1)] += `[${/ name="([^"]*)"/.exec(tag)[1]}`;
    else if (!close && MARK[name]) out[open.at(-1)] += MARK[name];
  }
  return out;
}

// 한 줄 → 조각들 { c: 글자 } | { m: 표시 }. 안내문이 그대로 든 누름틀은 비어 있는 것이다
const parse = (line) => [...line.matchAll(/\[[A-Z]|[\][TPRNGHI]|#|안내문(?=\])|[^]/gu)].map(([s]) => (/^(\[[A-Z]|[\]TPRNGHI]|안내문)$/.test(s) ? { m: s } : { c: s }));
const join = (list) => list.map((x) => x.c ?? x.m).join('');

/** 누름틀 name의 값을 value로 → 새 줄 (그 누름틀이 없으면 그대로) */
export function filledLine(line, name, value) {
  const list = parse(line); const a = list.findIndex((x) => x.m === `[${name}`);
  if (a < 0) return line;
  const b = list.findIndex((x, i) => i > a && x.m === ']');
  const inner = list.slice(a + 1, b).filter((x) => x.m !== GUIDE || !value); const first = Math.max(0, inner.findIndex((x) => x.c));
  const rest = inner.map((x) => (x.c ? null : x));
  return join([...list.slice(0, a + 1), ...rest.slice(0, first).filter(Boolean), { c: value }, ...rest.slice(first).filter(Boolean), ...list.slice(b)]);
}

/** find를 모두 put으로 → { line, n, over: 안내문이 든 누름틀을 사이에 두고 찾은 수 (엔진에 따라 이어진 글로 보지 않아도 된다) }. 새 글은 찾은 글 가운데 누름틀 안의 첫 글자 자리(없으면 첫 글자 자리)에. skip: 건너뛸 자리의 순번(비트) */
export function replacedLine(line, find, put, skip = 0) {
  const list = parse(line); const chars = []; let inside = 0;
  for (const x of list) { if (x.c) { x.inside = inside > 0; chars.push(x); } else if (x.m[0] === '[') inside++; else if (x.m === ']') inside--; }
  const want = [...find]; let n = 0; let over = 0;
  for (let i = 0; i + want.length <= chars.length;) {
    const hit = chars.slice(i, i + want.length);
    if (!hit.every((x, k) => x.c === want[k])) { i++; continue; }
    const at = hit.find((x) => x.inside) ?? hit[0];
    if (list.slice(list.indexOf(hit[0]), list.indexOf(hit.at(-1))).some((x) => x.m === GUIDE)) over++;
    if (!(skip >> n & 1)) for (const x of hit) x.c = x === at ? put : '';
    n++; i += want.length;
  }
  return { line: join(list), n, over };
}

// 엔진이 내보낸 것이 아니라 파일에 적힌 것을 본다. .hwp의 찾아보기 표시는 문단 안 어디 있어도 같다 (맨 뒤로)
const HWP = { tbl: 'T', fn: 'N', pgnp: 'G', atno: '#', tcmt: 'H', idxm: 'I' };
function hwpLines(bytes) {
  return hwpParagraphs(bytes).filter((q) => !q.master).map((q) => {
    let line = ''; let after = '';
    for (const x of q.toks) {
      if (x.mark) line += x.mark === 'Begin' ? `[${x.name}` : ']';
      else if (!x.sig) line += /\s/.test(x.c) && !'\t\n'.includes(x.c) ? ' ' : x.c;
      else if (x.kind === 'idxm') after += 'I';
      else if (x.kind === 'gso') line += 'P';
      else line += HWP[x.kind] ?? '';
    }
    return line + after;
  });
}
/** 파일의 문단들을 줄들로 */
export const linesIn = (file) => (file.endsWith('.hwpx') ? linesOf(sectionXmls(readFileSync(file))) : hwpLines(readFileSync(file)));

/**
 * 씨앗 하나 → { fault, refused, skipped, lines, steps, format }. fault = 규칙을 어긴 까닭 (없으면 null)
 * file: 확장자를 뺀 임시 파일 경로
 */
export async function randomCase(seed, file, { Lib = Hwp } = {}) {
  const rnd = dice(seed); const pick = (list) => list[rnd(list.length)];
  const format = pick(['hwp', 'hwpx']); const n = 1 + rnd(3);
  const kinds = rnd(2) ? KINDS : [pick(KINDS)];
  await makeHwpx(`${file}.hwpx`, { image: true, edit: append(randomParagraph(rnd, n, kinds), p(t('가 나')), ...(rnd(3) ? [] : [randomParagraph(rnd, rnd(3), kinds)]), p(t('맺음'))) });
  // .hwp로 옮기며 이미 밀린 문서는 쓰지 않는다
  if (format === 'hwp') { const h = Hwp.open(`${file}.hwpx`); const moved = h.lossNote(`${file}.hwp`); h.save(`${file}.hwp`); h.close(); if (moved) return { format, lines: [], steps: [], refused: [], fault: null, skipped: true }; }
  const src = `${file}.${format}`; const start = linesIn(src);
  // 엔진이 손대지 않고 다시 쓰기만 해도 달라지는 문서는 우리 탓을 가릴 수 없다
  const plain = (out) => { const h = Hwp.open(src); try { h.addParagraph('끝'); h.save(out); return linesIn(out).slice(0, start.length); } finally { h.close(); } };
  const same = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);
  // 두 형식의 줄을 견줄 때: .hwp에서는 그림과 글상자를 가리지 않고, 찾아보기 표시는 맨 뒤로
  const loose = (list) => list.map((l) => l.replaceAll('R', 'P').replace(/I/g, '') + 'I'.repeat(l.split('I').length - 1));
  const made = { format, lines: start, steps: [], refused: [], fault: null, skipped: false };
  if (!same(plain(`${file}-0.${format}`), start)) return { ...made, skipped: true };

  const names = [...new Set(start.join('').match(/\[[A-Z]/g)?.map((x) => x[1]) ?? [])];
  const fill = () => { const mine = names.filter(() => rnd(3)); return { fill: Object.fromEntries((mine.length ? mine : names).map((k) => [k, pick(rnd(9) ? VALUES : [''])])) }; };
  const swap = () => ({ find: pick(['가', '나', ' ', '😀', '가나', '다', '나 ', '인']), put: pick(['', '라', '라마바', '가가', '😀', 'x\ty']) });
  const steps = [[fill()], [fill(), fill()], [swap()], [swap(), fill()], [fill(), swap()], [{ fill: Object.fromEntries(names.map((k) => [k, pick(VALUES)])) }]][rnd(6)];
  made.steps = steps;
  let want = start; const other = !rnd(4); const out = `${file}-o.${other ? { hwp: 'hwpx', hwpx: 'hwp' }[format] : format}`;
  const h = Lib.open(src);
  try {
    for (const s of steps) {
      const from = want; let hits = 0; let got = 0; let over = 0;
      if (s.fill) { h.fill(s.fill); for (const [k, v] of Object.entries(s.fill)) want = want.map((l) => filledLine(l, k, v)); }
      else { got = h.replace(s.find, s.put); want = want.map((l) => { const x = replacedLine(l, s.find, s.put); hits += x.n; over += x.over; return x.line; }); }
      const refused = h.refused?.(s.fill ? [] : [s.find], Object.keys(s.fill ?? {})) ?? [];
      made.refused.push(...refused);
      if (refused.some((r) => !r.name || !r.label)) return { ...made, fault: '까닭 없이 남김' };
      const step = `${file}-s.${format}`; h.dirty = true; h.save(step); const now = linesIn(step);
      if (!s.fill && (got + h._kept.length > hits || got + h._kept.length < hits - over)) return { ...made, fault: `바꾼 수 ${got}+${h._kept.length}, 맞는 수 ${hits}` };
      const told = new Map(); for (const x of refused) told.set(x.name, (told.get(x.name) ?? 0) + x.count);
      // 남긴 줄은 손대기 전 그대로이고, 그 줄에서 할 일이 이름으로 알려져야 한다
      want = want.map((l, i) => {
        if (now[i] === l || !(refused.length || over)) return l;
        if (!s.fill) {
          for (let skip = 1, all = 1 << replacedLine(from[i], s.find, s.put).n; skip < all; skip++) { const x = replacedLine(from[i], s.find, s.put, skip).line; if (x === now[i]) return x; }
          return l;
        }
        const todo = Object.keys(s.fill).filter((k) => from[i].includes(`[${k}`) && filledLine(from[i], k, s.fill[k]) !== from[i]);
        const may = todo.filter((k) => (told.get(k) ?? 0) > 0);
        for (let skip = 1; skip < 1 << may.length; skip++) {
          const left = may.filter((_, j) => skip >> j & 1);
          const x = todo.filter((k) => !left.includes(k)).reduce((y, k) => filledLine(y, k, s.fill[k]), from[i]);
          if (x === now[i]) { for (const k of left) told.set(k, told.get(k) - 1); return x; }
        }
        return l;
      });
      if (!same(now, want)) return { ...made, fault: '메모리', got: now, want };
      // 다 채워 놓고 못 채웠다고 하지도 않는다 (값이 그대로인 칸은 뺀다)
      for (const [k, v] of Object.entries(s.fill ?? {})) if (told.get(k) > from.filter((l) => l.includes(`[${k}`) && filledLine(l, k, v) === l).length) return { ...made, fault: `채웠는데 남겼다고 함: ${k}` };
    }
    const note = h.lossNote(out);
    try { h.save(out); } catch (e) {
      // 다른 형식으로는 못 옮길 수도 있다 (알리고 저장하지 않는다). 같은 형식은 이미 고칠 때 가려냈어야 한다
      return other ? { ...made, stopped: e.message } : { ...made, fault: `저장: ${e.message}` };
    }
    const back = linesIn(out);
    if (note || (other ? same(loose(back), loose(want)) : same(back, want))) return { ...made, note };
    if (other && !same(plain(`${file}-1.${out.split('.').pop()}`), start)) return { ...made, skipped: true };
    return { ...made, fault: '파일', got: back, want };
  } catch (e) { return { ...made, fault: `예외: ${e.message}` }; } finally { h.close(); }
}
