// merge.mjs — 명단(xlsx·csv) 한 줄마다 양식 한 장을 채운다 (파일 엔진만. Office·한글은 PDF를 만들 때만).
//   양식·명단과 이미 있는 파일은 덮어쓰지 않는다. 한 줄이 실패해도 나머지는 계속한다.
import { constants, copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { randomBytes } from 'node:crypto';
import { StringDecoder } from 'node:string_decoder';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { convertDocument, convertHwpBuiltIn, extOf, fillFields, Hwp, isHwp, isRefusal, leftNotes, listFields } from './index.mjs';
import { decodeText, parseCsv, PLACEHOLDER } from './officefile.mjs';
import { attrOf, evenQuotes, plainBooleans, spillOf, staleZeros } from './excel-keep.mjs';
import { areaOf } from './xlsxread.mjs';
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

// 값이 없는 칸·줄. 서식만 칠한 빈 줄이 100만 줄이어도 읽을 수 있게 exceljs에 넘기기 전에 버린다
const EMPTY_CELL = /<(?:\w+:)?c(?=\s)(?=[^>]*\sr=)[^>]*?(?:\/>|>\s*<\/(?:\w+:)?c>)/g;
const EMPTY_ROW = /<(?:\w+:)?row(?=\s)(?=[^>]*\sr=)[^>]*?(?:\/>|>\s*<\/(?:\w+:)?row>)/g;
// 읽기에 필요 없고, 열 전체에 건 것은 exceljs가 칸마다 펼쳐 몇 분씩 걸리는 부분
const IGNORED_NODES = ['dataValidations', 'conditionalFormatting', 'extLst', 'hyperlinks', 'headerFooter', 'rowBreaks',
  'pageMargins', 'pageSetup', 'printOptions', 'picture', 'drawing', 'tableParts', 'autoFilter', 'sheetProtection'];

// 결과가 저장돼 있지 않은 수식 칸에는 표식을 넣어 읽힌다 (stale: 계산하지 않고 0을 적어 둔 통합 문서). 글 결과(t="str")는 비어 있어도 결과다.
// 배열 수식이면 결과가 놓일 범위를 spills에 적는다
const PENDING = '\ue0fe';
const VALUE_CELL = /<((?:\w+:)?)c(?=\s)([^>]*?)>([\s\S]*?)<\/\1c>/g;
function markPending(xml, stale, spills) {
  if (!/<(?:\w+:)?f[\s/>]/.test(xml)) return xml;
  return xml.replace(VALUE_CELL, (cell, p, attrs, body) => {
    const f = /<(?:\w+:)?f(?=[\s/>])([^>]*)>/.exec(body);
    if (!f) return cell;
    const type = /\st="(\w+)"/.exec(attrs)?.[1] ?? 'n'; const v = /<(?:\w+:)?v\b[^>]*?(?:\/>|>([^<]*)<)/.exec(body);
    if (v && (type === 'str' || (v[1]?.trim() && !(stale && (type === 'n' || type === 'b') && Number(v[1]) === 0)))) return cell;
    const area = spillOf(f[1]); if (area) spills.push(area);
    return `<${p}c${attrs.replace(/\st="\w+"/, '')} t="str">${body.replace(/<((?:\w+:)?)v\b[^>]*?(?:\/>|>[^<]*<\/\1v>)/, '')}<${p}v>${PENDING}</${p}v></${p}c>`;
  });
}

// 시트 XML을 조각으로 풀면서 빈 칸·줄을 뺀다 (통째로 풀면 메모리를 몇 GB 쓴다)
function slimSheet(file, stale, spills) {
  return new Promise((done, failed) => {
    const decoder = new StringDecoder('utf8');
    const out = [];
    let rest = ''; let rowTag = null;
    const keep = (xml) => out.push(markPending(plainBooleans(evenQuotes(xml)).replace(EMPTY_CELL, '').replace(EMPTY_ROW, ''), stale, spills));
    file.nodeStream('nodebuffer')
      .on('data', (chunk) => {
        rest += decoder.write(chunk);
        rowTag ??= /<(\w+:)?sheetData/.exec(rest)?.[0].replace('sheetData', 'row') ?? null;
        const cut = rowTag && rest.length > 65536 ? rest.lastIndexOf(rowTag) : 0;
        if (cut > 0) { keep(rest.slice(0, cut)); rest = rest.slice(cut); }
      })
      .on('error', failed)
      .on('end', () => { keep(rest + decoder.end()); done(out.join('')); });
  });
}

// exceljs는 날짜 서식을 보면 값을 Date로 바꾸면서 글 결과를 잃고, 기본 제공 서식 몇 개를 모른다.
// 서식을 모두 날짜가 아닌 표식("ok:번호")으로 바꿔 읽은 뒤, 원래 서식 코드로 직접 글을 만든다.
async function loadWorkbook(path) {
  const zip = await JSZip.loadAsync(readFileSync(path));
  const custom = {};
  const styles = zip.file('xl/styles.xml');
  if (styles) {
    let xml = evenQuotes(await styles.async('string'));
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
  const book = evenQuotes((await zip.file('xl/workbook.xml')?.async('string')) ?? '');
  const date1904 = /<(?:\w+:)?workbookPr\s[^>]*date1904="(1|true)"/.test(book);
  // 인쇄 영역·거르기 범위 이름도 칸마다 펼치므로 뺀다
  if (book) zip.file('xl/workbook.xml', book.replace(/<((?:\w+:)?)definedNames>[\s\S]*?<\/\1definedNames>/, ''));
  const stale = staleZeros(book);
  const spills = new Map(); // 부품 → 계산되지 않은 배열 수식의 범위들
  for (const f of zip.file(/^xl\/worksheets\/[^/]+\.xml$/)) { const list = []; zip.file(f.name, await slimSheet(f, stale, list)); if (list.length) spills.set(f.name, list); }
  const waits = new Map(); // 시트 이름 → 범위들
  if (spills.size) {
    const to = new Map([...evenQuotes(await zip.file('xl/_rels/workbook.xml.rels').async('string')).matchAll(/<Relationship\b[^>]*>/g)].map(([t]) => [attrOf(t, 'Id'), (attrOf(t, 'Target') ?? '').replace(/^\/?(?:xl\/)?/, 'xl/')]));
    for (const [t] of book.matchAll(/<(?:\w+:)?sheet\s[^>]*>/g)) waits.set(attrOf(t, 'name'), (spills.get(to.get(attrOf(t, '\\w+:id'))) ?? []).map(areaOf).filter(Boolean));
  }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await zip.generateAsync({ type: 'nodebuffer' }), { ignoreNodes: IGNORED_NODES });
  const codeOf = (numFmt) => {
    const id = /^"ok:(\d+)"$/.exec(numFmt ?? '')?.[1];
    return id ? custom[id] ?? BUILTIN_FORMATS[id] : numFmt;
  };
  return { wb, date1904, codeOf, waits };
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
  const hiddenRows = new Set(); // 숨겼거나 거른 줄
  const pending = new Map(); // 줄 → 계산된 값이 없는 수식 칸 [{ c, cell }]
  let width = 0;
  ws.eachRow((row, r) => {
    const values = [];
    row.eachCell((cell, c) => {
      const shown = shownCell(cell, book); const waiting = shown === PENDING;
      values[c - 1] = waiting ? '' : shown;
      if (waiting) pending.set(r, [...(pending.get(r) ?? []), { c, cell: cell.address }]);
      if (waiting || !isBlank(shown)) width = Math.max(width, c);
    });
    grid[r - 1] = values;
    if (row.hidden) hiddenRows.add(r);
  });
  // 계산되지 않은 배열 수식이 채울 칸: 남은 값은 옛 결과이고, 빈 칸도 빈 값이 아니다
  for (const a of book.waits.get(ws.name) ?? []) {
    for (let r = a.r1; r <= Math.min(a.r2, Math.max(grid.length, a.r1 + 10000)); r++) {
      const here = pending.get(r) ?? []; const values = grid[r - 1] ??= [];
      for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 1000); c++) if (!here.some((x) => x.c === c)) { values[c - 1] = ''; here.push({ c, cell: `${letter(c)}${r}` }); width = Math.max(width, c); }
      pending.set(r, here);
    }
  }
  return { grid, hiddenRows, pending, width, sheet: ws.name, sheets: all.map((w) => w.name) };
}

function csvGrid(path) {
  const text = decodeText(readFileSync(path));
  const first = text.split(/\r?\n|\r/).find((l) => l.trim()) ?? '';
  const sep = first.includes(',') ? ',' : first.includes('\t') ? '\t' : first.includes(';') ? ';' : ',';
  const grid = parseCsv(text, sep).map((row) => row.map((v) => v.replace(/\r\n?/g, '\n')));
  return { grid, hiddenRows: new Set(), width: 0, sheet: null, sheets: [] };
}

const letter = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };

/**
 * 명단 읽기 → { path, sheet, sheets, columns, rows: [{ line(파일의 줄 번호), values: [화면에 보이는 글], pending?: [{ column, cell }] 계산된 값이 없는 수식 칸 }], hidden(뺀 숨긴 줄 수) }
 * 첫 번째 비어 있지 않은 줄이 열 이름. 빈 줄과 숨겼거나 거른 줄은 건너뛴다.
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
  read.grid.forEach((values, i) => { if (values?.some((v) => v !== undefined && !isBlank(v)) || read.pending?.has(i + 1)) filled.push({ line: i + 1, values }); });
  const [head, ...body] = filled.filter((r) => !read.hiddenRows.has(r.line));
  const hidden = filled.filter((r) => read.hiddenRows.has(r.line)).length; // 열 이름 줄이 숨겨졌으면 그것도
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
  const rows = body.map((r) => ({ line: r.line, values: columns.map((_, c) => r.values[c] ?? ''), ...(read.pending?.has(r.line) ? { pending: read.pending.get(r.line).map((x) => ({ column: columns[x.c - 1], cell: x.cell })) } : {}) }));
  return { path, sheet: read.sheet, sheets: read.sheets, columns, rows, hidden };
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

// ── 채우지 못하는 자리 ───────────────────────────────────

// XML 부품의 글을 문단·칸 단위로 (여러 조각으로 나뉜 {{이름}}도 이어서 본다)
const BLOCK_END = /<\/(?:\w+:)?(?:p|si|is|f|c|v|pt|text|comment|(?:odd|even|first)(?:Header|Footer))>/g;
const xmlTexts = (xml) => xml.replace(/<((?:\w+:)?(?:delText|instrText|rPh))[\s>][\s\S]*?<\/\1>/g, '')
  .replace(BLOCK_END, '\0').replace(/<(?:"[^"]*"|'[^']*'|[^>"'])*>/g, '').split('\0').map(unxml);

// 부품 이름 → 사람이 아는 자리 이름
const PLACES = [
  [/slideLayouts\//, '슬라이드 레이아웃'], [/slideMasters\//, '슬라이드 마스터'], [/notesMasters\/|handoutMasters\//, '노트 마스터'],
  [/comments/i, '메모'], [/charts?\//, '차트'], [/diagrams\//, 'SmartArt'], [/drawings\//, '그림·글상자'],
  [/header\d*\.xml$|footer\d*\.xml$/, '머리글·바닥글'], [/^ppt\//, '슬라이드'], [/^xl\//, '시트'], [/^word\//, '본문'],
];
const HIDDEN_PARTS = /^(docProps|customXml)\/|\/(theme|glossary|tags)\/|styles\.xml$|Content_Types/;

// '이름 (자리)': 자리마다 틀을 따로 두어야 번역 사전이 자리 이름까지 옮긴다
const LABEL = {
  '본문': (n) => `${n} (본문)`, '시트': (n) => `${n} (시트)`, '슬라이드': (n) => `${n} (슬라이드)`,
  '슬라이드 레이아웃': (n) => `${n} (슬라이드 레이아웃)`, '슬라이드 마스터': (n) => `${n} (슬라이드 마스터)`, '노트 마스터': (n) => `${n} (노트 마스터)`,
  '메모': (n) => `${n} (메모)`, '캡션': (n) => `${n} (캡션)`, '차트': (n) => `${n} (차트)`, 'SmartArt': (n) => `${n} (SmartArt)`,
  '그림·글상자': (n) => `${n} (그림·글상자)`, '머리글·바닥글': (n) => `${n} (머리글·바닥글)`, '다른 곳': (n) => `${n} (다른 곳)`,
  '머리말': (n) => `${n} (머리말)`, '꼬리말': (n) => `${n} (꼬리말)`, '각주': (n) => `${n} (각주)`,
  '미주': (n) => `${n} (미주)`, '숨은 설명': (n) => `${n} (숨은 설명)`, '시트 머리글·바닥글': (n) => `${n} (시트 머리글·바닥글)`,
  '시트 수식': (n) => `${n} (시트 수식)`, '시트 이름': (n) => `${n} (시트 이름)`, '대체 텍스트': (n) => `${n} (대체 텍스트)`,
  '입력 안내': (n) => `${n} (입력 안내)`, '표 열 이름': (n) => `${n} (표 열 이름)`, '링크 설명': (n) => `${n} (링크 설명)`,
  '내용 컨트롤 제목': (n) => `${n} (내용 컨트롤 제목)`, '구역 이름': (n) => `${n} (구역 이름)`,
};

// 사람 눈에 보이는 속성 값: 요소 이름 → [속성들, 자리]
const ALT = [['descr', 'title'], '대체 텍스트'];
const LINK = [['tooltip'], '링크 설명'];
const SEEN_ATTRS = {
  sheet: [['name'], '시트 이름'], tableColumn: [['name'], '표 열 이름'], section: [['name'], '구역 이름'],
  dataValidation: [['prompt', 'promptTitle', 'error', 'errorTitle'], '입력 안내'], alias: [['val'], '내용 컨트롤 제목'],
  cNvPr: ALT, docPr: ALT, tblCaption: [['val'], '대체 텍스트'], tblDescription: [['val'], '대체 텍스트'],
  hyperlink: LINK, hlinkClick: LINK, hlinkHover: LINK, hlinkMouseOver: LINK,
};
const TAG = /<(?:[\w-]+:)?([\w-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))+)\s*\/?>/g;
const ATTR = /(?:[\w.-]+:)?([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

function attrLeftovers(xml, add) {
  for (const [, tag, attrs] of xml.matchAll(TAG)) {
    if (!Object.hasOwn(SEEN_ATTRS, tag)) continue;
    const [names, place] = SEEN_ATTRS[tag];
    for (const [, name, a, b] of attrs.matchAll(ATTR)) if (names.includes(name)) add([unxml(a ?? b)], place);
  }
}

async function zipLeftovers(path, add) {
  const zip = await JSZip.loadAsync(readFileSync(path));
  for (const f of zip.file(/\.xml$/)) {
    if (HIDDEN_PARTS.test(f.name)) continue;
    let xml = await f.async('string');
    if (!xml.includes('{')) continue;
    const place = PLACES.find(([re]) => re.test(f.name))?.[1] ?? '다른 곳';
    if (f.name === 'xl/workbook.xml') xml = xml.replace(/<((?:\w+:)?)definedNames>[\s\S]*?<\/\1definedNames>/, ''); // 이름 정의는 화면에 안 보인다
    attrLeftovers(xml, add);
    if (/^xl\/worksheets\//.test(f.name)) {
      xml = xml.replace(/<((?:\w+:)?)headerFooter[\s>][\s\S]*?<\/\1headerFooter>/g, (part) => { add(xmlTexts(part), '시트 머리글·바닥글'); return ''; });
      xml = xml.replace(/<((?:\w+:)?f)(?:\s[^>]*)?(?<!\/)>[\s\S]*?<\/\1>/g, (part) => { add(xmlTexts(part), '시트 수식'); return ''; });
      xml = xml.replace(/<((?:\w+:)?v)>[\s\S]*?<\/\1>/g, ''); // 수식의 저장된 결과와 번호
    }
    add(xmlTexts(xml), place);
  }
}

function hwpLeftovers(path, add) {
  const h = Hwp.open(path);
  try {
    add([h.text()], '본문');
    for (const a of h.asideTexts()) add([a.text], a.where);
    // 머리말 같은 곳의 누름틀은 글에 {{}}가 없다
    for (const a of h.aside()) add(a.fields.filter(Boolean).map((f) => `{{${f}}}`), a.where);
  } finally { h.close(); }
}

/**
 * 한 번 채워 보고 → { fields: 채울 수 있는 칸, unreachable: ['이름 (자리)'나 '이름 (까닭)'] }
 * 채운 뒤에도 남은 {{이름}}이 엔진이 닿지 않는 자리다. 한글은 글을 넣어 봐야 누름틀 자리를 지킬 수 있는지 안다.
 */
async function inspectTemplate(template) {
  const listed = await templateFields(template);
  const work = mkdtempSync(join(tmpdir(), 'officekit-merge-'));
  try {
    const trial = join(work, `trial.${extOf(template)}`);
    const probe = isHwp(extOf(template)) ? 'ab' : '';
    const { filled, refused = [] } = await fillFields(template, Object.fromEntries(listed.map((f) => [f, probe])), { output: trial, engine: 'file' });
    const found = new Set(refused.map((r) => r.label));
    const add = (texts, place) => { for (const t of texts) for (const m of t.matchAll(PLACEHOLDER)) found.add(LABEL[place]?.(m[1]) ?? `${m[1]} (${place})`); };
    if (isHwp(extOf(template))) hwpLeftovers(trial, add);
    else await zipLeftovers(trial, add);
    return { fields: listed.filter((f) => filled.includes(f)), unreachable: [...found] };
  } finally { rmSync(work, { recursive: true, force: true, maxRetries: 3 }); }
}

// 틀에 값을 넣어 만든 글을 Windows에서 쓸 수 있는 파일 이름(확장자 제외)으로
function safeName(raw, ext, fallback, max) {
  const trim = (s) => s.replace(/[.\s]+$/, '').trim();
  let n = trim(cleanDocName(raw.replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_'), ext)) || fallback;
  if (fileNameProblem(n)?.code === 'RESERVED') n = n.replace(/^[^.]*?(?=\s*(\.|$))/, '$&_');
  if (n.length > max) n = trim(n.slice(0, max).replace(/[\ud800-\udbff]$/, ''));
  return n;
}

// 있는 파일·taken에 든 이름을 피해 'a.x' → 'a (2).x'. last: 이름마다 마지막에 쓴 번호 (같은 이름이 많아도 처음부터 다시 세지 않게)
function freePath(folder, stem, ext, taken, last) {
  const key = keyOf(join(folder, `${stem}.${ext}`));
  for (let n = (last?.get(key) ?? 0) + 1; ; n++) {
    const p = join(folder, `${stem}${n > 1 ? ` (${n})` : ''}.${ext}`);
    if (!taken(p)) { last?.set(key, n); return p; }
  }
}

/**
 * 만들기 전 계획 → { template, roster(명단 경로), outDir, fields, unreachable: ['이름 (자리)'], hidden, pairs: [[칸, 열 | '' (비워 두기) | null (짝 없음)]], unmatched, items: [{ line, out, values: {칸: 값}, empty: [값이 빈 칸] }] }
 * roster: readRoster() 결과. map: { 칸: 열 이름 | '' (비워 두기) }, 없는 칸은 이름으로 짝짓는다.
 * name: 파일 이름 틀 ({{열 이름}}, {{번호}})
 * form: 읽어 둔 { fields, unreachable } (양식을 다시 읽지 않는다), first: 앞의 몇 줄만 계획 — 둘 다 화면에 첫 장 이름을 보일 때
 */
export async function planMerge({ template, roster, map = {}, name, outDir, exists = existsSync, form = null, first = Infinity } = {}) {
  if (!outDir) throw fail('NO_FOLDER', '저장할 폴더를 골라 주세요');
  template = resolve(template);
  outDir = resolve(outDir);
  const { fields, unreachable } = form ?? await inspectTemplate(template);
  if (!fields.length && unreachable.length) {
    // 번역 사전은 목록을 옮기지 못하므로 하나만 적고 수를 알린다 (전체는 error.unreachable)
    const [one] = unreachable;
    if (unreachable.every(isRefusal)) throw Object.assign(fail('NO_FIELDS', `채울 수 있는 칸이 없어요. 이 칸은 채우지 못해요: ${one}. 한글에서 누름틀을 다른 문단으로 옮기거나 양식을 .hwpx로 저장해 보세요`), { unreachable });
    throw Object.assign(fail('NO_FIELDS', unreachable.length === 1
      ? `채울 수 있는 칸이 없어요. 이 자리의 칸은 채우지 못해요: ${one}. 본문이나 표 안에 적어 주세요`
      : `채울 수 있는 칸이 없어요. ${one} 같은 자리(모두 ${unreachable.length}곳)의 칸은 채우지 못해요. 본문이나 표 안에 적어 주세요`), { unreachable });
  }
  if (!fields.length) throw fail('NO_FIELDS', `이 양식에는 채울 칸이 없어요. 값이 들어갈 자리에 ${FIELD_EXAMPLE}처럼 적거나 한글 누름틀을 넣어 주세요`);
  const { columns, rows } = roster;
  if (!rows.length) throw fail('NO_ROWS', '명단에 만들 줄이 없어요. 첫 줄은 열 이름, 그 아래 줄부터 값이에요');
  if (rows.length > MERGE_MAX_ROWS) throw fail('TOO_MANY', `한 번에 ${MERGE_MAX_ROWS}줄까지 만들 수 있어요 (지금 ${rows.length}줄). 명단을 나눠 주세요`);

  for (const [field, column] of Object.entries(map)) {
    if (!fields.includes(field)) throw Object.assign(fail('BAD_MAP', `양식에 없는 칸이에요: ${field}`), { fields });
    if (column !== '' && !columns.includes(column)) throw fail('BAD_MAP', `명단에 없는 열이에요: ${column}`);
  }
  const auto = matchFields(fields, columns);
  const pairs = fields.map((f) => [f, Object.hasOwn(map, f) ? map[f] : auto[f]]);
  const unmatched = pairs.filter(([, c]) => c === null).map(([f]) => f);

  const ext = extOf(template);
  const base = basename(template, extname(template));
  const pattern = String(name ?? '').trim() || `${base}_{{번호}}`;
  const tokens = /\{\{\s*([^{}]+?)\s*\}\}/g;
  for (const [, token] of pattern.matchAll(tokens)) {
    if (token !== '번호' && !findColumn(token, columns)) throw Object.assign(fail('BAD_NAME', `파일 이름 틀에 적은 열이 명단에 없어요: ${token}`), { column: token });
  }
  // 계산된 값이 없는 수식(다른 프로그램이 만들고 Excel로 연 적이 없는 명단)을 빈칸이나 0으로 채우지 않는다. 쓰지 않는 열이면 괜찮다
  const wanted = new Set([...pairs.map(([, c]) => c), ...[...pattern.matchAll(tokens)].map(([, token]) => (token === '번호' ? null : findColumn(token, columns)))].filter(Boolean));
  const waiting = rows.flatMap((row) => (row.pending ?? []).filter((x) => wanted.has(x.column)));
  if (waiting.length) throw Object.assign(fail('NOT_CALCULATED', `명단의 수식 ${waiting.length}칸은 아직 계산되지 않아 값을 알 수 없어요 (${waiting[0].cell}). Excel에서 열어 저장한 뒤 다시 하세요`), { cells: waiting.map((x) => x.cell) });

  const max = Math.min(NAME_MAX, PATH_MAX - join(outDir, 'x').length + 1 - (ext.length + 1) - NUMBER_ROOM);
  if (max < 1) throw fail('PATH_TOO_LONG', '저장 폴더 경로가 너무 길어요. 더 짧은 폴더를 골라 주세요');

  const width = String(rows.length).length;
  const used = new Set();
  const last = new Map();
  const items = rows.slice(0, first).map((row, i) => {
    const at = (column) => (column ? row.values[columns.indexOf(column)] ?? '' : '');
    const number = String(i + 1).padStart(width, '0');
    const raw = pattern.replace(tokens, (_, token) => (token === '번호' ? number : at(findColumn(token, columns))));
    const stem = safeName(raw, ext, safeName(`${base}_${number}`, ext, number, max), max);
    const out = freePath(outDir, stem, ext, (p) => used.has(keyOf(p)) || exists(p), last);
    used.add(keyOf(out));
    return {
      line: row.line,
      out,
      values: Object.fromEntries(pairs.map(([f, c]) => [f, at(c)])),
      empty: pairs.filter(([, c]) => c && isBlank(at(c))).map(([f]) => f),
    };
  });
  return { template, roster: roster.path ?? null, outDir, fields, unreachable, hidden: roster.hidden ?? 0, pairs, unmatched, items };
}

// ── 만들기 ───────────────────────────────────────────────

// 임시 파일을 want에 놓는다. 있는 파일은 절대 덮어쓰지 않고 번호를 붙인다 → 놓은 경로
function placeNew(tmp, want) {
  const ext = extname(want);
  let out = want;
  for (;;) {
    const existed = existsSync(out);
    try { copyFileSync(tmp, out, constants.COPYFILE_EXCL); return out; } catch (e) {
      // 그 사이에 같은 이름의 파일·폴더가 생겼으면 다음 번호. 그 밖에는 반쯤 쓴 파일을 남기지 않고 알린다
      if (e?.code !== 'EEXIST' && !existed) { drop(out); throw e; }
      out = freePath(dirname(want), basename(want, ext), ext.slice(1), existsSync);
    }
  }
}
const tempIn = (folder, ext) => join(folder, `~officekit-${randomBytes(4).toString('hex')}.${ext}`);
const drop = (path) => { try { rmSync(path, { force: true }); } catch {} };

// err: 엔진이 우리말로 감싼 오류면 원래 오류(cause)의 번호를 본다. out: 임시 파일 이름 대신 보여 줄 파일
function reason(err, out) {
  const code = err?.code ?? err?.cause?.code;
  if (busy({ code })) return '저장하지 못했어요 — 파일을 다른 프로그램이 쓰고 있거나 쓰기 권한이 없어요';
  if (code === 'ENOENT') return '파일이나 폴더를 찾지 못했어요';
  if (code === 'ENAMETOOLONG') return '파일 이름이 너무 길어요';
  if (code === 'ENOSPC') return '디스크에 남은 공간이 없어요';
  const text = String(err?.message ?? err);
  return out ? text.replace(/~officekit-[0-9a-f]{8}\.\w+/g, () => basename(out)) : text;
}

/** 명단의 값이 빈 칸 알림 (names: 계획의 item.empty) */
export const emptyNote = (names) => `값이 빈 칸: ${names.join(', ')}`;
/** 채우지 못하는 자리 알림 (양식의 문제라 모든 줄에 똑같이 붙는다) */
export const leftNote = (where) => `채우지 못하는 자리라 그대로 남았어요: ${where}`;

async function makeOne(plan, item) {
  if (!existsSync(plan.template)) throw new Error(`양식 파일이 없어졌어요: ${basename(plan.template)}`);
  const folder = dirname(item.out);
  const tmp = tempIn(folder, extOf(plan.template));
  try {
    const r = await fillFields(plan.template, item.values, { output: tmp, engine: 'file' });
    // 계획에서 이미 알린 칸이 아닌데 이 줄의 값으로는 채우지 못했으면 만들지 않는다
    const stuck = (r.refused ?? []).filter((x) => !plan.unreachable.includes(x.label)).map((x) => x.label);
    if (stuck.length) throw new Error(`채우지 못한 칸이 있어 만들지 않았어요: ${stuck.join(', ')}`);
    if (r.missing.length) throw new Error(`채우지 못한 칸이 있어 만들지 않았어요: ${r.missing.join(', ')}`);
    const out = placeNew(tmp, item.out);
    const notes = [];
    if (out !== item.out) notes.push(`같은 이름의 파일이 이미 있어 ‘${basename(out)}’로 저장`);
    if (item.empty.length) notes.push(emptyNote(item.empty));
    for (const where of plan.unreachable) notes.push(leftNote(where));
    if (!plan.unreachable.length) notes.push(...leftNotes({ unreached: r.unreached }));
    return { out, notes };
  } finally { drop(tmp); }
}

const pdfOf = (out) => join(dirname(out), `${basename(out, extname(out))}.pdf`);
async function makePdf(out, convert, signal) {
  const tmp = tempIn(dirname(out), 'pdf');
  try {
    const r = await convert(out, tmp, { signal });
    return { pdf: placeNew(tmp, pdfOf(out)), note: r?.note };
  } finally { drop(tmp); }
}

/**
 * 계획대로 만들기. 한글의 PDF는 늘 내장 엔진으로 (한컴을 줄마다 띄우지 않게), 나머지는 설치된 Office로. opts: pdf, onProgress({ index, total, result }), isCancelled(), convert(PDF 변환, 시험용)
 * → { results: [{ line, out, status: 'ok'|'fail'|'cancelled', notes, pdf }], summary: { total, ok, fail, cancelled } }
 */
export async function runMerge(plan, { pdf = false, onProgress, signal, isCancelled = () => !!signal?.aborted, convert = isHwp(extOf(plan.template)) ? convertHwpBuiltIn : convertDocument } = {}) {
  if (plan.unmatched.length) throw fail('UNMATCHED', `짝이 없는 칸이 있어요. 열을 고르거나 비워 두기를 골라 주세요: ${plan.unmatched.join(', ')}`);
  if (plan.roster && !existsSync(plan.roster)) throw fail('NO_ROSTER', `명단 파일이 없습니다: ${plan.roster}`);
  const now = await inspectTemplate(plan.template);
  const same = (a, b) => a.length === b.length && a.every((x) => b.includes(x));
  if (!same(now.fields, plan.fields) || !same(now.unreachable, plan.unreachable)) {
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
      Object.assign(result, { status: 'fail', notes: [reason(err, item.out)] });
    }
    const noPdf = () => result.notes.push('멈춰서 PDF는 만들지 않았어요');
    if (pdf && result.status === 'ok' && isCancelled?.()) noPdf();
    else if (pdf && result.status === 'ok') {
      try {
        const made = await makePdf(result.out, convert, signal);
        result.pdf = made.pdf;
        if (made.note) result.notes.push(made.note);
      } catch (err) { if (err?.code === 'STOPPED') noPdf(); else result.notes.push(`PDF를 만들지 못했어요: ${reason(err, pdfOf(result.out))}`); }
    }
    try { onProgress?.({ index, total, result }); } catch {}
  }
  const count = (s) => results.filter((r) => r.status === s).length;
  return { results, summary: { total, ok: count('ok'), fail: count('fail'), cancelled: count('cancelled') } };
}

// ── 보고서 ───────────────────────────────────────────────

export const MERGE_STATUS_KO = { ok: '만듦', fail: '실패', cancelled: '취소' };

/** 결과 보고서 (CSV, 엑셀에서 바로 열리게 UTF-8 BOM) */
export function mergeReportCsv(results) {
  const q = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
  const head = ['결과', '줄', '파일', 'PDF', '메모'];
  const rows = results.map((r) => [MERGE_STATUS_KO[r.status] ?? r.status, r.line, r.status === 'ok' ? r.out : '', r.pdf ?? '', (r.notes ?? []).join(' / ')]);
  return `\ufeff${[head, ...rows].map((row) => row.map(q).join(',')).join('\r\n')}\r\n`;
}

/** 보고서 경로 확인 → 전체 경로. 만들기 전에도 부른다 (다 만든 뒤에야 틀린 이름을 알지 않게) */
export function checkReportPath(path) {
  path = resolve(path);
  // '양식.docx:x.csv'는 양식의 숨은 스트림에 쓴다
  if (process.platform === 'win32' && path.slice(2).includes(':')) throw fail('BAD_REPORT', '보고서 파일 이름에 콜론(:)은 쓸 수 없어요');
  if (extname(path).toLowerCase() !== '.csv') throw fail('BAD_REPORT', '보고서 파일 이름은 .csv로 끝나야 해요');
  return path;
}

/** 보고서 저장 → 실제로 쓴 경로 (같은 이름이 있으면 번호를 붙인다. 명단을 덮어쓰지 않게) */
export function writeMergeReport(path, results) {
  path = checkReportPath(path);
  const ext = extname(path);
  if (!existsSync(dirname(path))) throw fail('NO_FOLDER', `보고서를 저장할 폴더가 없어요: ${dirname(path)}`);
  const out = freePath(dirname(path), basename(path, ext), ext.slice(1), existsSync);
  try { writeFileSync(out, mergeReportCsv(results), { encoding: 'utf8', flag: 'wx' }); } catch (e) {
    throw fail('BAD_REPORT', `보고서를 저장하지 못했어요: ${reason(e)}`, e);
  }
  return out;
}
