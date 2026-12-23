// xlsxread.mjs — xlsx 읽기 (XML에서 바로). exceljs는 칸마다 객체를 만들어 2만 행이면 몇 분이 걸리고,
// 날짜·오류 값을 보이는 글로 주지 않는다. 여기서는 Excel에 보이는 글에 가깝게: 날짜는 2026-01-30 18:00, 오류는 #DIV/0!, 앞자리 0 서식은 채워서.
import { attrOf, decodeXml, relsOf, spillOf, splitSheet, staleZeros } from './excel-keep.mjs';

export const colNum = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
export const colName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
const plainFormula = (f) => f.replace(/_xlfn\.(?:_xlws\.)?|_xlpm\./gi, '');
// _x000D_ 같은 표기는 그 글자로
const unescapeText = (s) => decodeXml(s).replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h) => String.fromCharCode(parseInt(h, 16)));

/** <t> 글을 이어 붙이기 (읽는 법 rPh는 빼고) */
export function richText(xml) {
  const body = xml.includes('rPh') ? xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '') : xml;
  let out = '';
  for (const m of body.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?(?<!\/)>([\s\S]*?)<\/(?:\w+:)?t>/g)) out += unescapeText(m[1]);
  return out;
}

// ── 표시 형식 ─────────────────────────────────────────────

// 파일에 글이 없는 기본 형식 가운데 날짜·시각 (한국어 Excel 기준)
const BUILTIN = {
  18: 'h:mm', 19: 'h:mm:ss', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy-mm-dd h:mm', 32: 'h:mm', 33: 'h:mm:ss', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss',
  ...Object.fromEntries([14, 15, 16, 17, 27, 28, 29, 30, 31, 34, 35, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58].map((n) => [n, 'yyyy-mm-dd'])),
};
const pad = (n, w = 2) => String(n).padStart(w, '0');

/** 표시 형식 → 숫자를 글로 바꾸는 함수 | null(숫자 그대로) */
function formatter(code) {
  if (!code || /^general$/i.test(code)) return null;
  const first = code.split(';')[0];
  const bare = first.replace(/"[^"]*"|\\./g, '').replace(/\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '').replace(/am\/pm|a\/p/gi, 'h');
  if (/[ymdhs]/i.test(bare) && !/[0#]/.test(bare.replace(/[hms][.:]?0+/gi, ''))) {
    const total = /\[h+\]/i.test(bare);
    const time = /[hs]/i.test(bare);
    const date = /[yd]/i.test(bare) || !time;
    return (v, d1904) => dateText(v, d1904, { date, time, total, sec: /s/i.test(bare) });
  }
  // 000-0000-0000, 000000-0000000처럼 자릿수를 채우는 형식 (주민번호·전화번호). 조건 [<=9999999]도
  const parts = code.split(';').map((s) => ({ cond: /\[(<=?|>=?|=)(\d+)\]/.exec(s), body: s.replace(/\[[^\]]*\]/g, '').replace(/\\(.)/g, '$1').replace(/"([^"]*)"/g, '$1') }));
  // 조건이 없으면 첫 형식만 쓴다. ###-####처럼 0이 없어도 자리를 가르는 형식이면 된다
  for (const p of parts) p.ok = /^[0#\-() ]+$/.test(p.body) && (p.body.match(/[0#]/g) ?? []).length >= 5 && /[0-]/.test(p.body);
  if (!parts.slice(0, parts[0].cond ? parts.length : 1).some((p) => p.ok)) return null;
  return (v) => {
    if (!Number.isInteger(v) || v < 0) return null;
    const hit = parts.find((p) => !p.cond || { '<': v < p.cond[2], '<=': v <= p.cond[2], '>': v > p.cond[2], '>=': v >= p.cond[2], '=': v === Number(p.cond[2]) }[p.cond[1]]);
    return hit?.ok ? fillDigits(hit.body, String(v)) : null;
  };
}
function fillDigits(body, digits) {
  let left = digits; let out = '';
  for (let i = body.length - 1; i >= 0; i--) {
    const ch = body[i];
    if (ch !== '0' && ch !== '#') { out = ch + out; continue; }
    if (left) { out = left.at(-1) + out; left = left.slice(0, -1); } else if (ch === '0') out = `0${out}`;
  }
  return (left + out).trim();
}
/** t="d" 칸의 글(2026-12-23T12:00:00) → 날짜 번호 | null */
export function isoSerial(text, d1904) {
  const m = /^\s*(?:(\d{4})-(\d\d)-(\d\d))?(?:T?(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?(?:Z|[+-]\d\d:?\d\d)?\s*$/i.exec(text);
  if (!m || (!m[1] && !m[4])) return null;
  const day = m[1] ? Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86400000 + 25569 - (d1904 ? 1462 : 0) : 0;
  const clock = (Number(m[4] ?? 0) * 3600 + Number(m[5] ?? 0) * 60 + Number(m[6] ?? 0)) / 86400;
  return (m[1] && !d1904 && day <= 60 ? day - 1 : day) + clock;
}
function dateText(v, d1904, { date, time, total, sec }) {
  if (v < 0 || (date && v >= 2958466)) return null; // 9999년 뒤는 날짜가 아니다 (Excel은 ####)
  const secs = Math.round(v * 86400);
  const hms = (h) => `${pad(h)}:${pad(Math.floor(secs / 60) % 60)}${sec && secs % 60 ? `:${pad(secs % 60)}` : ''}`;
  if (total) return hms(Math.floor(secs / 3600));
  const clock = hms(Math.floor(secs / 3600) % 24);
  if (!date) return clock;
  // 1900년 방식은 없는 날 1900-02-29(60)를 센다
  const day = Math.floor(secs / 86400);
  if (!d1904 && day === 60) return '1900-02-29';
  const d = new Date((day - 25569 + (d1904 ? 1462 : day < 60 ? 1 : 0)) * 86400000);
  return `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}${time && secs % 86400 ? ` ${clock}` : ''}`;
}

/** 칸 서식 번호 → 표시 함수 | null */
function formatters(xml) {
  const codes = new Map([...xml.matchAll(/<(?:\w+:)?numFmt\b[^>]*>/g)].map((m) => [attrOf(m[0], 'numFmtId'), attrOf(m[0], 'formatCode')]));
  const xfs = /<(?:\w+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cellXfs>/.exec(xml)?.[1] ?? '';
  const made = new Map();
  return [...xfs.matchAll(/<(?:\w+:)?xf\b[^>]*>/g)].map((m) => {
    const id = attrOf(m[0], 'numFmtId') ?? '0';
    if (!made.has(id)) made.set(id, formatter(codes.get(id) ?? BUILTIN[id]));
    return made.get(id);
  });
}

// ── 시트 ─────────────────────────────────────────────────

export const areaOf = (ref) => {
  const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(ref.replace(/\$/g, ''));
  return m && { c1: colNum(m[1]), r1: Number(m[2]), c2: colNum(m[3] ?? m[1]), r2: Number(m[4] ?? m[2]) };
};

// 병합으로 가려진 칸인지 (왼쪽 위 칸만 보인다)
function coveredBy(merges) {
  const areas = merges.map(areaOf).filter(Boolean);
  const byRow = new Map(); const tall = [];
  for (const a of areas) {
    if (a.r2 - a.r1 > 200) { tall.push(a); continue; }
    for (let r = a.r1; r <= a.r2; r++) { if (!byRow.has(r)) byRow.set(r, []); byRow.get(r).push(a); }
  }
  const hit = (a, r, c) => c >= a.c1 && c <= a.c2 && r >= a.r1 && r <= a.r2 && (r !== a.r1 || c !== a.c1);
  return areas.length ? (r, c) => (byRow.get(r) ?? []).some((a) => hit(a, r, c)) || tall.some((a) => hit(a, r, c)) : () => false;
}

/** 시트 XML의 칸 → fn({ r, c, attrs, body, at, end }) (번호가 빠진 칸은 차례로 센다. at~end: XML에서의 자리) */
export function eachCell(xml, fn) {
  let r = 0; let c = 0;
  for (const m of xml.matchAll(/<(?:\w+:)?row\b([^>]*)>|<(?:\w+:)?c(?=[\s>/])([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
    if (m[1] !== undefined) { r = Number(/\sr="(\d+)"/.exec(m[1])?.[1] ?? r + 1); c = 0; continue; }
    const ref = /\sr="([A-Z]+)(\d+)"/.exec(m[2]);
    if (ref) { c = colNum(ref[1]); r = Number(ref[2]); } else c++;
    if (m[3] !== undefined) fn({ r, c, attrs: m[2], body: m[3], at: m.index, end: m.index + m[0].length });
  }
}

const FAR_ROWS = 5000; const FAR_COLS = 500; const FAR_MAX = 1000;
// 잘못 찍힌 먼 칸(1048576행 등) 하나 때문에 빈 줄 수만 개를 만들지 않게: 크게 떨어진 칸은 따로 적는다
function splitFar(cells) {
  const edge = (key, gap) => {
    const used = [...new Set(cells.map((x) => x[key]))].sort((a, b) => a - b);
    const i = used.findIndex((n, k) => k > 0 && n - used[k - 1] > gap);
    return i < 0 ? Infinity : used[i - 1];
  };
  const maxR = edge('r', FAR_ROWS); const maxC = edge('c', FAR_COLS);
  if (maxR === Infinity && maxC === Infinity) return { near: cells, far: [] };
  const far = cells.filter((x) => x.r > maxR || x.c > maxC);
  return far.length <= FAR_MAX ? { near: cells.filter((x) => x.r <= maxR && x.c <= maxC), far } : { near: cells, far: [] };
}

const HEADER_CODES = /&(?:"[^"]*"|K[0-9A-Fa-f]{6}|K\d\d[+-]\d{3}|\d+|[LCRPNDTZFAGBIUESXYOH])/g;

/**
 * 통합 문서 읽기 → { sheets: [{ name, rows: [[글]], merges?, far?: [{ cell, text }] }], notes: [{ sheet, cell, text }], headers: [{ sheet, text }] }
 * details: 시트마다 part, cells([{ r, c, text, number, formula, result }]) — 비교·가리기용. 값이 있는 칸만 (병합에 가려진 칸은 covered)
 * 통합 문서가 아니면 null
 */
export async function readBook(zip, { details = false } = {}) {
  const wb = await zip.file('xl/workbook.xml')?.async('string');
  if (!wb) return null;
  const shut = (part) => zip.lenient && zip.shut?.has(part); // 열지 못한 부품을 건너뛰는 것은 개인정보 가리기뿐 (따로 알린다). 보통은 TOO_BIG 오류
  const text = async (part) => (part && zip.file(part) && !shut(part) ? zip.file(part).async('string') : '');
  const rels = new Map((await relsOf(zip, 'xl/workbook.xml')).map((r) => [r.id, r]));
  const shared = [...(await text([...rels.values()].find((r) => r.type === 'sharedStrings')?.part ?? 'xl/sharedStrings.xml'))
    .matchAll(/<(?:\w+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g)].map((m) => richText(m[1] ?? ''));
  const show = formatters(await text([...rels.values()].find((r) => r.type === 'styles')?.part ?? 'xl/styles.xml'));
  const d1904 = /<(?:\w+:)?workbookPr\b[^>]*\sdate1904="(1|true)"/.test(wb);
  const stale = staleZeros(wb);
  const out = { sheets: [], notes: [], headers: [] };
  for (const [tag] of wb.matchAll(/<(?:\w+:)?sheet\b[^>]*>/g)) {
    const id = /\s\w+:id="([^"]*)"/.exec(tag);
    const rel = rels.get(id?.[1]);
    if (rel?.type !== 'worksheet' || !rel.part || !zip.file(rel.part) || shut(rel.part)) continue;
    const name = attrOf(tag, 'name') ?? '';
    const xml = await text(rel.part);
    const parts = splitSheet(xml);
    if (!parts) return null;
    const item = (t) => parts.items.find((x) => x.tag === t)?.xml ?? '';
    const merges = [...item('mergeCells').matchAll(/<(?:\w+:)?mergeCell\b[^>]*>/g)].map((m) => attrOf(m[0], 'ref')).filter(Boolean);
    const covered = coveredBy(merges);
    const cells = []; const hidden = [];
    const masters = new Map(); // 함께 쓰는 수식: 번호 → { r, c, f }
    const slides = []; const waits = []; // waits: 결과가 없는 배열 수식의 범위
    eachCell(item('sheetData'), ({ r, c, attrs, body }) => {
      const type = /\st="(\w+)"/.exec(attrs)?.[1] ?? 'n';
      const v = /<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body)?.[1];
      const f = /<(?:\w+:)?f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/.exec(body);
      let shown; let number = false; let value;
      if (type === 'inlineStr') shown = richText(body);
      else if (v === undefined) shown = undefined;
      else if (type === 's') shown = shared[Number(v)] ?? '';
      else if (type === 'd') {
        const n = isoSerial(v, d1904);
        shown = (n !== null && show[Number(/\ss="(\d+)"/.exec(attrs)?.[1] ?? 0)]?.(n, d1904)) || unescapeText(v);
      } else if (type === 'str' || type === 'e') shown = unescapeText(v);
      else if (type === 'b') shown = v.trim() === '1' || v.trim() === 'true' ? 'true' : 'false';
      else if (v.trim() !== '') {
        const n = Number(v);
        number = Number.isFinite(n); if (number) value = n;
        shown = number ? show[Number(/\ss="(\d+)"/.exec(attrs)?.[1] ?? 0)]?.(n, d1904) ?? String(n) : unescapeText(v);
      }
      if (f && stale && (value === 0 || shown === 'false')) { shown = undefined; value = undefined; } // 계산하지 않고 적은 0
      const cell = { r, c, text: shown ?? '', number: number && !f, formula: null, result: shown, ...(value === undefined ? {} : { value }), ...(type === 'str' && !f ? { arrayed: true } : {}) };
      if (f) {
        const spill = shown === undefined && spillOf(f[1]); if (spill) waits.push(areaOf(spill));
        const si = /\ssi="(\d+)"/.exec(f[1])?.[1];
        if (f[2]) { cell.formula = decodeXml(f[2]); if (si) masters.set(si, { r, c, f: cell.formula }); } else if (si) slides.push([cell, si]);
      }
      (covered(r, c) ? hidden : cells).push(cell);
    });
    // 배열 수식이 계산되지 않았으면 옆 칸에 남은 값은 옛 결과다
    for (const x of waits.some(Boolean) ? cells : []) if (x.formula === null && waits.some((a) => a && x.r >= a.r1 && x.r <= a.r2 && x.c >= a.c1 && x.c <= a.c2)) Object.assign(x, { text: '', number: false, result: undefined, value: undefined });
    if (slides.length && (details || slides.some(([x]) => x.result === undefined))) {
      const { _formula } = await import('./excel.mjs');
      for (const [x, si] of slides) { const m = masters.get(si); if (m) x.formula = _formula.slideFormula(m.f, x.r - m.r, x.c - m.c); }
    }
    // 저장된 결과가 없는 수식은 수식으로 보인다
    for (const x of cells) if (x.formula !== null) { x.formula = plainFormula(x.formula); if (x.result === undefined) x.text = `=${x.formula}`; }
    const used = cells.filter((x) => x.text !== '');
    const { near, far } = splitFar(used);
    let maxR = 0; let maxC = 0;
    for (const x of near) { if (x.r > maxR) maxR = x.r; if (x.c > maxC) maxC = x.c; }
    const width = maxR * maxC <= 2_000_000 ? maxC : 0; // 넓고 성긴 시트는 줄마다 쓴 칸까지만
    const rows = Array.from({ length: maxR }, () => (width ? new Array(width).fill('') : []));
    for (const x of near) { const row = rows[x.r - 1]; while (row.length < x.c - 1) row.push(''); row[x.c - 1] = x.text; }
    out.sheets.push({
      name, rows, ...(merges.length ? { merges } : {}),
      ...(far.length ? { far: far.map((x) => ({ cell: `${colName(x.c)}${x.r}`, text: x.text })) } : {}),
      ...(details ? { part: rel.part, cells: used, covered: hidden.filter((x) => x.text) } : {}),
    });

    // 메모: 새 메모(대화)가 있으면 그것을, 없으면 옛 메모를
    const srels = await relsOf(zip, rel.part);
    const threads = srels.filter((r) => r.type === 'threadedComment');
    for (const r of threads.length ? threads : srels.filter((x) => x.type === 'comments')) {
      const tagName = threads.length ? 'threadedComment' : 'comment';
      for (const m of (await text(r.part)).matchAll(new RegExp(`<(?:\\w+:)?${tagName}\\b([^>]*)>([\\s\\S]*?)</(?:\\w+:)?${tagName}>`, 'g'))) {
        const note = threads.length ? decodeXml(/<(?:\w+:)?text\b[^>]*>([\s\S]*?)<\//.exec(m[2])?.[1] ?? '') : richText(m[2]);
        if (note.trim()) out.notes.push({ sheet: name, cell: attrOf(m[1], 'ref') ?? '', text: note });
      }
    }
    for (const m of item('headerFooter').matchAll(/<(?:\w+:)?(?:odd|even|first)(?:Header|Footer)\b[^>]*>([\s\S]*?)<\//g)) {
      const t = decodeXml(m[1]).replace(HEADER_CODES, ' ').replace(/&&/g, '&').trim();
      if (t) out.headers.push({ sheet: name, text: t });
    }
  }
  return out;
}
