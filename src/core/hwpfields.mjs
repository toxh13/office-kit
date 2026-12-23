// hwpfields.mjs — 누름틀(하이퍼링크·메모 포함) 경계를 지키며 문단 글을 바꾸는 계산. 엔진을 부르지 않는다.
// 엔진은 경계에 바로 넣은 글을 누름틀 안팎 어디로든 보낼 수 있어, 새 글은 되도록 찾은 글 '안쪽'에 넣고 나머지를 지운다.
// 누름틀 하나 = { start, end, no, tok, outer } (엔진이 세는 문단 안 글자 위치, start === end면 빈 누름틀. tok = 시작 표시, outer = 품은 누름틀들의 tok)

const filled = (f) => f.end > f.start;

/** 찾은 글 [k, k+len)에서 새 글의 모양과 자리를 정하는 글자: 누름틀 안의 첫 글자, 없으면 첫 글자 */
export function lead(k, len, fields) {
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
  const field = fields.filter((f) => f.start === c && f.end === b).at(-1);
  return field ? { field } : null;
}

const nested = (a, b) => a.outer.includes(b.tok) || b.outer.includes(a.tok);

/**
 * 서로 품지 않은 빈 누름틀과 한 자리에 있거나 자기를 품은 누름틀의 끝에 붙어 있는 빈 누름틀 수
 * — .hwp로 저장하면 엔진이 그 차례를 잃는다 (채운 글이 둘 다에 들어가거나, 품은 누름틀 밖으로 나온다)
 */
export const piled = (fields) => fields.filter((a) => !filled(a) && fields.some((b) => a !== b
  && (filled(b) ? b.end === a.start && a.outer.includes(b.tok) : a.start === b.start && !nested(a, b)))).length;

/**
 * 누름틀 me를 채우는 방법: 'set' 엔진에 맡긴다 | 'inside' 값 안에 새 글을 넣고 나머지를 지운다 (빈 누름틀과 맞붙어, 잠깐이라도 비면 둘 다 채워진다)
 * | null 채우면 맞붙은 다른 누름틀도 함께 바뀐다
 */
export function fillHow(fields, me) {
  const beside = fields.filter((f) => f !== me && !nested(f, me));
  if (!filled(me)) return beside.some((f) => f.start === me.start || f.end === me.start) ? null : 'set';
  if (!beside.some((f) => !filled(f) && (f.start === me.start || f.start === me.end))) return 'set';
  return me.end - me.start > 1 && !fields.some((f) => f.outer.includes(me.tok)) ? 'inside' : null;
}

// ── 문단의 조각(hwpxsection.mjs의 readParagraphs)으로 셈하기 ──

const isChar = (t) => t.c !== undefined && !t.hint; // hint = 빈 누름틀에 든 안내문 (엔진은 글로 세지 않는다)
/** 엔진에서 보이는 글자들 (자동 번호는 NUMBER) */
export const charsOf = (toks) => toks.filter(isChar).map((t) => t.c);

/** 문단 안에서 닫힌 누름틀들 — 바깥 것부터 */
export function fieldsOf(toks) {
  const out = []; const open = []; let at = 0;
  for (const t of toks) {
    if (isChar(t)) at++;
    else if (t.mark === 'Begin') open.push({ start: at, end: null, no: t.no, name: nameOf(t), type: t.type, outer: open.map((f) => f.tok), tok: t });
    else if (t.mark === 'End') { const i = open.findLastIndex((f) => f.no === t.no); if (i >= 0) { const [f] = open.splice(i, 1); f.end = at; out.push(f); } }
  }
  return out.sort((a, b) => a.start - b.start || a.outer.length - b.outer.length);
}

/** 누름틀의 이름: 이름이 없으면 안내문 (엔진과 같게) */
export const nameOf = (t) => t.name || (t.type === 'CLICK_HERE' && t.guide) || '';
/** 명령 글에서 안내문: 새 형식 'Clickhere:set:n:Direction:wstring:길이:안내문 …', 옛 형식 '안내문;' */
export function guideOf(command) {
  const m = /Direction:wstring:(\d+):/.exec(command ?? '');
  return m ? command.slice(m.index + m[0].length, m.index + m[0].length + Number(m[1])) : /^([^;]+);$/.exec(command ?? '')?.[1] ?? '';
}

/** 이 문단에서 열리기만 하고 닫히지 않는 누름틀의 이름들 (여러 문단에 걸친 누름틀) */
export function openFields(toks) {
  const closed = new Set(fieldsOf(toks).map((f) => f.tok));
  return toks.filter((t) => t.mark === 'Begin' && t.type === 'CLICK_HERE' && nameOf(t) && !closed.has(t)).map(nameOf);
}

/** 글자 [k, k+len)을 put으로 바꾼 조각들. 새 글은 lead 자리에, 그 글자의 모양으로 */
export function replaceToks(toks, k, len, put) {
  const c = lead(k, len, fieldsOf(toks)); const out = []; let at = 0;
  for (const t of toks) {
    if (!isChar(t)) { out.push(t); continue; }
    if (at === c) for (const x of put) out.push({ c: x, s: t.s });
    if (at < k || at >= k + len) out.push(t);
    at++;
  }
  return out;
}

/** 누름틀(시작 표시 tok)의 값을 put으로 바꾼 조각들 */
export function fillToks(toks, f, put) {
  if (f.end > f.start) return replaceToks(toks, f.start, f.end - f.start, put);
  if (!put) return toks;
  if (!f.tok) return [...[...put].map((c) => ({ c, s: toks[0]?.s ?? '' })), ...toks];
  // 안내문은 값에 자리를 내준다
  const out = []; let hint = false;
  for (const t of toks) {
    if (t === f.tok) { hint = true; out.push(t, ...[...put].map((c) => ({ c, s: t.s }))); continue; }
    if (hint && t.hint) continue;
    hint = false; out.push(t);
  }
  return out;
}
