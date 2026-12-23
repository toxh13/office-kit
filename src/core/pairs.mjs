// pairs.mjs — 여러 쌍을 차례로 바꿀 때, 앞에서 넣은 글을 뒤 쌍이 다시 바꾸지 않게 한다 (모든 엔진 공통).
// 그럴 수 있는 쌍만 '찾을 말 → 임시 표 → 바꿀 말' 두 걸음으로 나눈다. 임시 표는 사용자 정의 영역 글자를 무작위로 이은 것이다.
import { randomInt } from 'node:crypto';

// U+E000~E0BB: 옛한글(한양 PUA, U+E0BC부터)·기호 글꼴(U+F000부터)과 겹치지 않는 자리
const [LOW, HIGH] = [0xe000, 0xe0bc];
const LENGTH = 12;

/** 찾을 말·바꿀 말에 없는 글자만으로 임시 표를 만드는 함수 (쌍이 수천 개일 수 있어 쓸 글자는 한 번만 고른다) */
function tokenMaker(avoid) {
  const free = [];
  for (let c = LOW; c < HIGH; c++) if (!avoid.includes(String.fromCharCode(c))) free.push(String.fromCharCode(c));
  if (free.length < 32) throw new Error('찾을 말·바꿀 말에 특수 글자가 너무 많아 한 번에 바꿀 수 없습니다. 나누어 바꾸세요');
  return () => Array.from({ length: LENGTH }, () => free[randomInt(free.length)]).join('');
}

// 쌍마다: 넣은 글(put)의 전부나 일부에 뒤 쌍의 찾을 말(find)이 걸릴 수 있는지 — 한쪽이 다른 쪽을 품거나 끝과 앞이 겹칠 때.
// 쌍이 수천 개여도 빠르게, 뒤에서부터 찾을 말의 앞토막·끝토막을 모아 두고 견준다
function touched(pairs) {
  const longest = pairs.reduce((n, [, put]) => Math.max(n, put.length), 0);
  const longestFind = pairs.reduce((n, [find]) => Math.max(n, find.length), 0);
  const finds = new Map(); // 첫 글자 → (길이 → 그 길이의 찾을 말들)
  const heads = new Set(); const tails = new Set();
  const all = pairs.map(([find]) => find);
  // 찾을 말들을 이어 붙인 글에서 put을 품은 것 찾기: 어느 말 안에 온전히 든 것만
  const starts = []; let joined = '';
  for (const f of all) { starts.push(joined.length); joined += `${f}\u0000`; }
  const inside = (put, from) => {
    if (!put.includes('\u0000')) return joined.indexOf(put, starts[from] ?? joined.length) >= 0;
    return all.slice(from).some((f) => f.includes(put));
  };
  const out = pairs.map(() => false);
  for (let i = pairs.length - 1; i >= 0; i--) {
    const [find, put] = pairs[i];
    if (put) {
      let hit = inside(put, i + 1);
      for (let k = 1; !hit && k < Math.min(put.length, longestFind); k++) hit = heads.has(put.slice(-k)) || tails.has(put.slice(0, k));
      for (let k = 0; !hit && k < put.length; k++) {
        for (const [len, set] of finds.get(put[k]) ?? []) if (set.has(put.slice(k, k + len))) { hit = true; break; }
      }
      out[i] = hit;
    }
    if (!finds.has(find[0])) finds.set(find[0], new Map());
    const same = finds.get(find[0]);
    if (!same.has(find.length)) same.set(find.length, new Set());
    same.get(find.length).add(find);
    for (let k = 1; k < Math.min(find.length, longest); k++) { heads.add(find.slice(0, k)); tails.add(find.slice(-k)); }
  }
  return out;
}

/**
 * [[찾을말, 바꿀말], ...] → { pairs: 엔진에 차례로 줄 쌍, tokens: 임시 표들, counts(엔진이 센 수) → 원래 쌍마다 바꾼 수 }
 * 임시 표가 하나라도 바뀌지 않고 남았으면 counts가 오류를 던진다 (그 문서는 저장하면 안 된다)
 */
export function planPairs(pairs) {
  let make;
  const hot = touched(pairs);
  const tokens = pairs.map((_, i) => (hot[i] ? (make ??= tokenMaker(pairs.flat().join('')))() : null));
  const back = pairs.flatMap(([, put], i) => (tokens[i] ? [{ i, pair: [tokens[i], put] }] : []));
  return {
    pairs: [...pairs.map(([find, put], i) => [find, tokens[i] ?? put]), ...back.map((b) => b.pair)],
    tokens: tokens.filter(Boolean),
    counts(raw) {
      if (back.some((b, k) => Number(raw[pairs.length + k]) !== Number(raw[b.i]))) throw leftToken();
      return raw.slice(0, pairs.length);
    },
  };
}

export const leftToken = () => new Error('여러 쌍을 한 번에 바꾸지 못해 저장하지 않았습니다. 한 쌍씩 나누어 바꾸세요');
