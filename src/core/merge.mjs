// merge.mjs — 명단(xlsx·csv) 한 줄마다 양식 한 장을 채운다 (파일 엔진만. Office·한글은 PDF를 만들 때만).
//   양식·명단과 이미 있는 파일은 덮어쓰지 않는다. 한 줄이 실패해도 나머지는 계속한다.
import { constants, copyFileSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { randomBytes } from 'node:crypto';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { convertDocument, extOf, fillFields, listFields, unreachedNote } from './index.mjs';
import { decodeText, parseCsv } from './officefile.mjs';
import { cleanDocName, fileNameProblem } from './create.mjs';
import { BUILTIN_FORMATS, showValue } from './cellshow.mjs';

export const MERGE_MAX_ROWS = 1000;
export const MERGE_TEMPLATE_EXTS = ['hwp', 'hwpx', 'hwt', 'docx', 'pptx', 'xlsx'];
export const MERGE_ROSTER_EXTS = ['xlsx', 'xlsm', 'csv'];
const NAME_MAX = 200;  // 확장자 뺀 이름 길이 (create.mjs와 같게)
const PATH_MAX = 259;  // Office가 열 수 있는 전체 경로 길이
const NUMBER_ROOM = 7; // ' (1000)'
const FIELD_EXAMPLE = '{{성명}}'; // 번역 사전이 {…}가 든 글은 건너뛰어 따로 끼운다

const fail = (code, message, cause) => Object.assign(new Error(message, cause ? { cause } : undefined), { code });
const busy = (e) => ['EBUSY', 'EPERM', 'EACCES'].includes(e?.code);
const keyOf = (p) => (process.platform === 'win32' ? p.toLowerCase() : p);
const loose = (s) => String(s).normalize('NFC').replace(/\s+/g, '').toLowerCase();
const isBlank = (v) => !String(v).trim();

// ── 명단 읽기 ─────────────────────────────────────────────

const unxml = (s) => s.replace(/&(amp|lt|gt|quot|apos);|&#(\d+);|&#x([0-9a-f]+);/gi,
  (m, n, d, h) => (n ? { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[n.toLowerCase()] : String.fromCodePoint(d ? Number(d) : parseInt(h, 16))));

// exceljs는 날짜 서식을 보면 값을 Date로 바꾸면서 글 결과를 잃고, 기본 제공 서식 몇 개를 모른다.
// 서식을 모두 날짜가 아닌 표식("ok:번호")으로 바꿔 읽은 뒤, 원래 서식 코드로 직접 글을 만든다.
async function loadWorkbook(path) {
  const zip = await JSZip.loadAsync(readFileSync(path));
  const custom = {};
  const styles = zip.file('xl/styles.xml');
  if (styles) {
    let xml = await styles.async('string');
    const used = new Set();
    for (const m of xml.matchAll(/<(?:\w+:)?numFmt\s[^>]*>/g)) {
      const id = /numFmtId="(\d+)"/.exec(m[0])?.[1];
      const code = /formatCode="([^"]*)"/.exec(m[0])?.[1];
      if (id && code !== undefined) custom[id] = unxml(code);
    }
    xml = xml.replace(/<((?:\w+:)?)cellXfs[\s\S]*?<\/\1cellXfs>/, (all) => all.replace(/numFmtId="(\d+)"/g, (m, id) => {
      if (id === '0') return m;
      used.add(id);
      return `numFmtId="${10000 + Number(id)}"`;
    }));
    const p = /<((?:\w+:)?)styleSheet/.exec(xml)?.[1] ?? '';
    const list = `<${p}numFmts count="${used.size}">${[...used].map((id) => `<${p}numFmt numFmtId="${10000 + Number(id)}" formatCode="&quot;ok:${id}&quot;"/>`).join('')}</${p}numFmts>`;
    xml = xml.replace(/<((?:\w+:)?)numFmts(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/\1numFmts>)/, '');
    if (used.size) xml = xml.replace(/<(?:\w+:)?fonts[\s>/]/, (m) => list + m);
    zip.file('xl/styles.xml', xml);
  }
  const date1904 = /<(?:\w+:)?workbookPr\s[^>]*date1904="(1|true)"/.test((await zip.file('xl/workbook.xml')?.async('string')) ?? '');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await zip.generateAsync({ type: 'nodebuffer' }));
  const codeOf = (numFmt) => {
    const id = /^"ok:(\d+)"$/.exec(numFmt ?? '')?.[1];
    return id ? custom[id] ?? BUILTIN_FORMATS[id] : numFmt;
  };
  return { wb, date1904, codeOf };
}

function shownCell(cell, { date1904, codeOf }) {
  // 병합된 칸의 나머지 칸은 exceljs가 왼쪽 위 값을 그대로 돌려준다 → 한 번만 (Excel과 같게)
  if (cell.isMerged && cell.master && cell.master.address !== cell.address) return '';
  // 수식은 저장돼 있는 계산값 (cell.value는 0·false 결과를 빠뜨린다)
  let v = cell.type === ExcelJS.ValueType.Formula ? cell.result : cell.value;
  if (v instanceof Date) v = v.getTime() / 86400000 + 25569 - (date1904 ? 1462 : 0); // ISO 날짜 칸(t="d")
  else if (v && typeof v === 'object') {
    if ('hyperlink' in v) v = v.text;
    if (v?.richText) v = v.richText.map((r) => r.text).join('');
    else if (v?.error) v = v.error;
  }
  return showValue(v, codeOf(cell.numFmt), { date1904 }).replace(/_x000D_/g, '').replace(/\r\n?/g, '\n');
}

async function xlsxGrid(path, sheet) {
  let book;
  try { book = await loadWorkbook(path); } catch (e) {
    if (busy(e)) throw e;
    throw fail('BAD_ROSTER', `명단 파일이 손상되었거나 Excel 문서가 아니에요: ${basename(path)}`, e);
  }
  const all = book.wb.worksheets;
  const ws = sheet ? all.find((w) => w.name === sheet) : all.find((w) => w.state === 'visible') ?? all[0];
  if (!ws) throw fail('NO_SHEET', `명단에 ‘${sheet ?? ''}’ 시트가 없어요`);
  const grid = [];
  let width = 0;
  ws.eachRow((row, r) => {
    const values = [];
    row.eachCell((cell, c) => {
      values[c - 1] = shownCell(cell, book);
      if (!isBlank(values[c - 1])) width = Math.max(width, c);
    });
    grid[r - 1] = values;
  });
  return { grid, width, sheet: ws.name, sheets: all.map((w) => w.name) };
}

function csvGrid(path) {
  const text = decodeText(readFileSync(path));
  const first = text.split(/\r?\n|\r/).find((l) => l.trim()) ?? '';
  const sep = first.includes(',') ? ',' : first.includes('\t') ? '\t' : first.includes(';') ? ';' : ',';
  const grid = parseCsv(text, sep).map((row) => row.map((v) => v.replace(/\r\n?/g, '\n')));
  return { grid, width: 0, sheet: null, sheets: [] };
}

const letter = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };

/**
 * 명단 읽기 → { path, sheet, sheets, columns, rows: [{ line(파일의 줄 번호), values: [화면에 보이는 글] }] }
 * 첫 번째 비어 있지 않은 줄이 열 이름, 빈 줄은 건너뛴다.
 */
export async function readRoster(path, { sheet } = {}) {
  path = resolve(path);
  if (!existsSync(path)) throw fail('NO_ROSTER', `명단 파일이 없습니다: ${path}`);
  const ext = extOf(path);
  if (!MERGE_ROSTER_EXTS.includes(ext)) throw fail('BAD_ROSTER', '명단은 xlsx나 csv 파일이어야 해요 (xls는 Excel에서 xlsx로 저장해 주세요)');
  const isCsv = ext === 'csv';
  let read;
  try { read = isCsv ? csvGrid(path) : await xlsxGrid(path, sheet); } catch (e) {
    if (busy(e)) throw fail('LOCKED', `명단 파일을 다른 프로그램이 쓰고 있어 읽지 못했어요: ${basename(path)}`, e);
    throw e;
  }
  const filled = [];
  read.grid.forEach((values, i) => { if (values?.some((v) => v !== undefined && !isBlank(v))) filled.push({ line: i + 1, values }); });
  const [head, ...body] = filled;
  // csv는 머리줄의 빈 끝 칸도 열로 센다 (이름,이름, → 3열)
  let width = head ? Math.max(read.width, isCsv ? head.values.length : 0) : 0;
  if (isCsv) for (const r of body) for (let c = r.values.length; c > width; c--) if (!isBlank(r.values[c - 1])) width = c;
  const columns = [];
  for (let c = 0; c < width; c++) {
    const base = String(head.values[c] ?? '').trim() || `${letter(c + 1)}열`;
    let name = base;
    for (let n = 2; columns.includes(name); n++) name = `${base} (${n})`;
    columns.push(name);
  }
  const rows = body.map((r) => ({ line: r.line, values: columns.map((_, c) => r.values[c] ?? '') }));
  return { path, sheet: read.sheet, sheets: read.sheets, columns, rows };
}

// ── 계획 ─────────────────────────────────────────────────

const findColumn = (name, columns) => (columns.includes(name) ? name : columns.find((c) => loose(c) === loose(name)) ?? null);

/** 칸 이름과 열 이름 짝짓기 (띄어쓰기·대소문자 무시) → { 칸: 열 | null } */
export function matchFields(fields, columns) {
  return Object.fromEntries(fields.map((f) => [f, findColumn(f, columns)]));
}

async function templateFields(template) {
  if (!existsSync(template)) throw fail('NO_TEMPLATE', `양식 파일이 없습니다: ${template}`);
  if (!MERGE_TEMPLATE_EXTS.includes(extOf(template))) throw fail('BAD_TEMPLATE', `양식은 ${MERGE_TEMPLATE_EXTS.join('·')} 파일이어야 해요`);
  try { return [...new Set((await listFields(template, { engine: 'file' })).map((f) => f.name))]; } catch (e) {
    if (busy(e)) throw fail('LOCKED', `양식 파일을 다른 프로그램이 쓰고 있어 읽지 못했어요: ${basename(template)}`, e);
    throw e;
  }
}

// 틀에 값을 넣어 만든 글을 Windows에서 쓸 수 있는 파일 이름(확장자 제외)으로
function safeName(raw, ext, fallback, max) {
  const trim = (s) => s.replace(/[.\s]+$/, '').trim();
  let n = trim(cleanDocName(raw.replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_'), ext)) || fallback;
  if (fileNameProblem(n)?.code === 'RESERVED') n = n.replace(/^[^.]*?(?=\s*(\.|$))/, '$&_');
  if (n.length > max) n = trim(n.slice(0, max).replace(/[\ud800-\udbff]$/, ''));
  return n;
}

// 있는 파일·taken에 든 이름을 피해 'a.x' → 'a (2).x'
function freePath(folder, stem, ext, taken) {
  for (let n = 1; ; n++) {
    const p = join(folder, `${stem}${n > 1 ? ` (${n})` : ''}.${ext}`);
    if (!taken(p)) return p;
  }
}

/**
 * 만들기 전 계획 → { template, roster(명단 경로), outDir, fields, unmatched, items: [{ line, out, values: {칸: 값}, empty: [값이 빈 칸] }] }
 * roster: readRoster() 결과. map: { 칸: 열 이름 | '' (비워 두기) }, 없는 칸은 이름으로 짝짓는다.
 * name: 파일 이름 틀 ({{열 이름}}, {{번호}})
 */
export async function planMerge({ template, roster, map = {}, name, outDir, exists = existsSync } = {}) {
  if (!outDir) throw fail('NO_FOLDER', '저장할 폴더를 골라 주세요');
  template = resolve(template);
  outDir = resolve(outDir);
  const fields = await templateFields(template);
  if (!fields.length) throw fail('NO_FIELDS', `이 양식에는 채울 칸이 없어요. 값이 들어갈 자리에 ${FIELD_EXAMPLE}처럼 적거나 한글 누름틀을 넣어 주세요`);
  const { columns, rows } = roster;
  if (!rows.length) throw fail('NO_ROWS', '명단에 만들 줄이 없어요. 첫 줄은 열 이름, 그 아래 줄부터 값이에요');
  if (rows.length > MERGE_MAX_ROWS) throw fail('TOO_MANY', `한 번에 ${MERGE_MAX_ROWS}줄까지 만들 수 있어요 (지금 ${rows.length}줄). 명단을 나눠 주세요`);

  for (const [field, column] of Object.entries(map)) {
    if (!fields.includes(field)) throw fail('BAD_MAP', `양식에 없는 칸이에요: ${field}`);
    if (column !== '' && !columns.includes(column)) throw fail('BAD_MAP', `명단에 없는 열이에요: ${column}`);
  }
  const auto = matchFields(fields, columns);
  const chosen = fields.map((f) => [f, Object.hasOwn(map, f) ? map[f] : auto[f]]);
  const unmatched = chosen.filter(([, c]) => c === null).map(([f]) => f);

  const ext = extOf(template);
  const base = basename(template, extname(template));
  const pattern = String(name ?? '').trim() || `${base}_{{번호}}`;
  const tokens = /\{\{\s*([^{}]+?)\s*\}\}/g;
  for (const [, token] of pattern.matchAll(tokens)) {
    if (token !== '번호' && !findColumn(token, columns)) throw fail('BAD_NAME', `파일 이름 틀에 적은 열이 명단에 없어요: ${token}`);
  }
  const max = Math.min(NAME_MAX, PATH_MAX - join(outDir, 'x').length + 1 - (ext.length + 1) - NUMBER_ROOM);
  if (max < 1) throw fail('PATH_TOO_LONG', '저장 폴더 경로가 너무 길어요. 더 짧은 폴더를 골라 주세요');

  const width = String(rows.length).length;
  const used = new Set();
  const items = rows.map((row, i) => {
    const at = (column) => (column ? row.values[columns.indexOf(column)] ?? '' : '');
    const number = String(i + 1).padStart(width, '0');
    const raw = pattern.replace(tokens, (_, token) => (token === '번호' ? number : at(findColumn(token, columns))));
    const stem = safeName(raw, ext, safeName(`${base}_${number}`, ext, number, max), max);
    const out = freePath(outDir, stem, ext, (p) => used.has(keyOf(p)) || exists(p));
    used.add(keyOf(out));
    return {
      line: row.line,
      out,
      values: Object.fromEntries(chosen.map(([f, c]) => [f, at(c)])),
      empty: chosen.filter(([, c]) => c && isBlank(at(c))).map(([f]) => f),
    };
  });
  return { template, roster: roster.path ?? null, outDir, fields, unmatched, items };
}

// ── 만들기 ───────────────────────────────────────────────

// 임시 파일을 want에 놓는다. 있는 파일은 절대 덮어쓰지 않고 번호를 붙인다 → 놓은 경로
function placeNew(tmp, want) {
  const ext = extname(want);
  let out = want;
  for (;;) {
    const existed = existsSync(out);
    try { copyFileSync(tmp, out, constants.COPYFILE_EXCL); return out; } catch (e) {
      if (e?.code !== 'EEXIST') { if (!existed) drop(out); throw e; } // 반쯤 쓴 파일은 남기지 않는다
      out = freePath(dirname(want), basename(want, ext), ext.slice(1), existsSync);
    }
  }
}
const tempIn = (folder, ext) => join(folder, `~officekit-${randomBytes(4).toString('hex')}.${ext}`);
const drop = (path) => { try { rmSync(path, { force: true }); } catch {} };

function reason(err) {
  if (busy(err)) return '저장하지 못했어요 — 파일을 다른 프로그램이 쓰고 있거나 쓰기 권한이 없어요';
  if (err?.code === 'ENOENT') return '파일이나 폴더를 찾지 못했어요';
  if (err?.code === 'ENAMETOOLONG') return '파일 이름이 너무 길어요';
  if (err?.code === 'ENOSPC') return '디스크에 남은 공간이 없어요';
  return String(err?.message ?? err);
}

async function makeOne(plan, item) {
  if (!existsSync(plan.template)) throw new Error(`양식 파일이 없어졌어요: ${basename(plan.template)}`);
  const folder = dirname(item.out);
  const tmp = tempIn(folder, extOf(plan.template));
  try {
    const r = await fillFields(plan.template, item.values, { output: tmp, engine: 'file' });
    if (r.missing.length) throw new Error(`채우지 못한 칸이 있어 만들지 않았어요: ${r.missing.join(', ')}`);
    const out = placeNew(tmp, item.out);
    const notes = [];
    if (out !== item.out) notes.push(`같은 이름의 파일이 이미 있어 ‘${basename(out)}’로 저장`);
    if (item.empty.length) notes.push(`값이 빈 칸: ${item.empty.join(', ')}`);
    if (r.unreached) notes.push(unreachedNote(r.unreached));
    return { out, notes };
  } finally { drop(tmp); }
}

async function makePdf(out, convert) {
  const tmp = tempIn(dirname(out), 'pdf');
  try {
    const r = await convert(out, tmp);
    return { pdf: placeNew(tmp, join(dirname(out), `${basename(out, extname(out))}.pdf`)), note: r?.note };
  } finally { drop(tmp); }
}

/**
 * 계획대로 만들기. opts: pdf, onProgress({ index, total, result }), isCancelled(), convert(PDF 변환, 시험용)
 * → { results: [{ line, out, status: 'ok'|'fail'|'cancelled', notes, pdf }], summary: { total, ok, fail, cancelled } }
 */
export async function runMerge(plan, { pdf = false, onProgress, isCancelled, convert = convertDocument } = {}) {
  if (plan.unmatched.length) throw fail('UNMATCHED', `짝이 없는 칸이 있어요. 열을 고르거나 비워 두기를 골라 주세요: ${plan.unmatched.join(', ')}`);
  if (plan.roster && !existsSync(plan.roster)) throw fail('NO_ROSTER', `명단 파일이 없습니다: ${plan.roster}`);
  const now = await templateFields(plan.template);
  if (now.length !== plan.fields.length || now.some((f) => !plan.fields.includes(f))) {
    throw fail('TEMPLATE_CHANGED', '미리 확인한 뒤에 양식의 칸이 바뀌었어요. 다시 확인해 주세요');
  }
  try { mkdirSync(plan.outDir, { recursive: true }); } catch (e) { throw fail('NO_FOLDER', `저장할 폴더를 만들지 못했어요: ${plan.outDir}`, e); }
  const results = [];
  const total = plan.items.length;
  for (let index = 0; index < total; index++) {
    const item = plan.items[index];
    const result = { line: item.line, out: item.out, status: 'cancelled', notes: [], pdf: null };
    results.push(result);
    await new Promise((done) => setImmediate(done)); // 앱이 진행 상황과 멈추기를 받을 틈
    if (isCancelled?.()) continue;
    try {
      Object.assign(result, await makeOne(plan, item), { status: 'ok' });
    } catch (err) {
      Object.assign(result, { status: 'fail', notes: [reason(err)] });
    }
    if (pdf && result.status === 'ok') {
      try {
        const made = await makePdf(result.out, convert);
        result.pdf = made.pdf;
        if (made.note) result.notes.push(made.note);
      } catch (err) { result.notes.push(`PDF를 만들지 못했어요: ${reason(err)}`); }
    }
    try { onProgress?.({ index, total, result }); } catch {}
  }
  const count = (s) => results.filter((r) => r.status === s).length;
  return { results, summary: { total, ok: count('ok'), fail: count('fail'), cancelled: count('cancelled') } };
}

// ── 보고서 ───────────────────────────────────────────────

const STATUS_KO = { ok: '만듦', fail: '실패', cancelled: '취소' };

/** 결과 보고서 (CSV, 엑셀에서 바로 열리게 UTF-8 BOM) */
export function mergeReportCsv(results) {
  const q = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
  const head = ['결과', '줄', '파일', 'PDF', '메모'];
  const rows = results.map((r) => [STATUS_KO[r.status] ?? r.status, r.line, r.out, r.pdf ?? '', (r.notes ?? []).join(' / ')]);
  return `\ufeff${[head, ...rows].map((row) => row.map(q).join(',')).join('\r\n')}\r\n`;
}

/** 보고서 저장 → 실제로 쓴 경로 (같은 이름이 있으면 번호를 붙인다. 명단을 덮어쓰지 않게) */
export function writeMergeReport(path, results) {
  path = resolve(path);
  const ext = extname(path);
  const out = ext ? freePath(dirname(path), basename(path, ext), ext.slice(1), existsSync) : path;
  writeFileSync(out, mergeReportCsv(results), { encoding: 'utf8', flag: 'wx' });
  return out;
}
