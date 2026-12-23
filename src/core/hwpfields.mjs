// hwpfields.mjs — 누름틀(하이퍼링크·메모 포함) 경계를 지키며 문단 글을 바꾸는 계산. 엔진을 부르지 않는다.
// 엔진은 경계에 바로 넣은 글을 누름틀 안팎 어디로든 보낼 수 있어, 새 글은 되도록 찾은 글 '안쪽'에 넣고 나머지를 지운다.
// 누름틀 하나 = { start, end, id?, no?, outer? } (문단 안 글자 위치, start === end면 빈 누름틀. outer = 품은 누름틀들의 no)

const filled = (f) => f.end > f.start;

/** 찾은 글 [k, k+len)에서 새 글의 모양과 자리를 정하는 글자: 누름틀 안의 첫 글자, 없으면 첫 글자 */
function lead(k, len, fields) {
  let c = k + len;
  for (const f of fields) if (filled(f) && f.start < k + len && f.end > k) c = Math.min(c, Math.max(k, f.start));
  return c < k + len ? c : k;
}

/**
 * 찾은 글 [k, k+len) 자리에 새 글을 넣는 방법
 * → { at } 그 위치에 넣는다 | { field } 누름틀 값을 통째로 바꾼다 | null 안전한 방법이 없다
 */
export function insertSpot(k, len, fields) {
  const c = lead(k, len, fields); const b = c + 1;
  const near = (x) => ({
    end: fields.some((f) => filled(f) && f.end === x), start: fields.some((f) => filled(f) && f.start === x), empty: fields.some((f) => !filled(f) && f.start === x),
  });
  const right = near(b);
  if (!right.end && !right.empty) return { at: b };
  const left = near(c);
  if (!left.start && !left.empty) return { at: c };
  if (right.empty || left.empty) return null;
  const field = fields.filter((f) => f.start === c && f.end === b && f.id !== undefined).at(-1);
  return field ? { field } : null;
}

/** [k, k+len)을 n글자로 바꾼 뒤의 누름틀 자리 */
export function shiftFields(fields, k, len, n) {
  const end = k + len; const at = lead(k, len, fields);
  return fields.map((f) => {
    const holds = filled(f) && f.start <= at && f.end > at;
    const move = (x, into) => (x >= end && !(x === end && into === 'before') ? x + n - len : x <= k ? x : into === 'before' ? k : k + n);
    if (holds) return { ...f, start: Math.min(f.start, k), end: Math.max(f.end, end) + n - len };
    // 새 글을 품지 않는 누름틀은 새 글의 앞이나 뒤에 남는다
    const side = f.end <= at ? 'before' : 'after';
    return { ...f, start: f.start <= k ? f.start : move(f.start, side), end: f.end <= k ? f.end : move(f.end, side) };
  });
}

const nested = (a, b) => a.outer?.includes(b.no) || b.outer?.includes(a.no);

/**
 * 서로 품지 않은 빈 누름틀과 한 자리에 있거나 자기를 품은 누름틀의 끝에 붙어 있는 빈 누름틀 수
 * — .hwp로 저장하면 엔진이 그 차례를 잃는다 (채운 글이 둘 다에 들어가거나, 품은 누름틀 밖으로 나온다)
 */
export const piled = (fields) => fields.filter((a) => !filled(a) && fields.some((b) => a !== b
  && (filled(b) ? b.end === a.start && a.outer?.includes(b.no) : a.start === b.start && !nested(a, b)))).length;

/**
 * 누름틀 me를 채우는 방법: 'set' 엔진에 맡긴다 | 'inside' 값 안에 새 글을 넣고 나머지를 지운다 (빈 누름틀과 맞붙어, 잠깐이라도 비면 둘 다 채워진다)
 * | null 채우면 맞붙은 다른 누름틀도 함께 바뀐다
 */
export function fillHow(fields, me) {
  const beside = fields.filter((f) => f !== me && !nested(f, me));
  if (!filled(me)) return beside.some((f) => f.start === me.start || f.end === me.start) ? null : 'set';
  if (!beside.some((f) => !filled(f) && (f.start === me.start || f.start === me.end))) return 'set';
  return me.end - me.start > 1 && !fields.some((f) => f.outer?.includes(me.no)) ? 'inside' : null;
}

/** 누름틀 me의 값을 size글자로 채운 뒤의 자리들 (fields는 바깥 것부터). me 안의 누름틀은 me와 같은 자리가 된다 */
export function afterFill(fields, me, size) {
  const { start, end } = me; const grow = size - (end - start); const mine = fields.indexOf(me);
  return fields.map((f, i) => {
    if (i === mine || (f.outer ? f.outer.includes(me.no) : i > mine && f.start >= start && f.end <= end)) return { ...f, start, end: start + size };
    if (me.outer?.includes(f.no) || (!me.outer && f.start <= start && f.end >= end && !(filled(f) && filled(me) && f.end === start))) return { ...f, end: f.end + grow };
    return f.start >= end ? { ...f, start: f.start + grow, end: f.end + grow } : f;
  });
}
