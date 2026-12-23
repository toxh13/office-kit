// officefile.mjs — 프로그램 없이 docx/pptx/xlsx/csv를 읽고 쓰는 파일 엔진.
// 쓰기는 ZIP 안의 XML을 직접 고친다 (차트·그림·매크로 등 모르는 부분은 그대로 남긴다).
// xlsx 읽기는 exceljs를 쓴다.
import { readFileSync } from 'node:fs';
import { basename, extname, resolve } from 'node:path';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { copyFileAtomic, writeFileAtomic } from './atomic.mjs';
import { cleanText } from './text.mjs';

const ENT = { '&amp;': '&', '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'" };
const decode = (s) => s.replace(/&(amp|lt|gt|quot|apos);|&#(\d+);|&#x([0-9a-f]+);/gi,
  (m, _n, d, h) => ENT[m] ?? String.fromCodePoint(d ? Number(d) : parseInt(h, 16)));
const encode = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

const LABEL = { docx: 'Word', pptx: 'PowerPoint', xlsx: 'Excel' };
function damaged(path, cause) {
  const label = LABEL[extname(path).slice(1).toLowerCase()];
  return new Error(`문서 파일이 손상되었거나 ${label ? `${label} ` : ''}문서가 아닙니다: ${basename(path)}`, { cause });
}

async function loadZip(path) {
  const buf = readFileSync(path);
  try { return await JSZip.loadAsync(buf); } catch (e) { throw damaged(path, e); }
}
async function partText(zip, name, path) {
  const f = zip.file(name);
  if (!f) throw damaged(path);
  return f.async('string');
}
// 임시 파일에 쓴 뒤 바꿔 넣는다 — 저장이 실패해도 원본은 그대로. 잠김·권한 오류는 한국어로 감싼다(cause 유지)
export const saveZip = async (zip, output) => writeDocument(await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }), output);
export function writeDocument(buf, output) {
  try { writeFileAtomic(output, buf); } catch (e) {
    if (['EBUSY', 'EPERM', 'EACCES'].includes(e?.code)) {
      throw new Error(`‘${basename(output)}’ 파일을 다른 프로그램이 쓰고 있거나 쓸 권한이 없어 저장하지 못했습니다.`, { cause: e });
    }
    throw e;
  }
}

// 바뀐 것이 없으면 원본을 다시 쓰지 않는다 (다른 이름이면 그대로 복사)
async function saveChanged(zip, path, output, changed) {
  if (changed) return saveZip(zip, output);
  if (resolve(path).toLowerCase() !== resolve(output).toLowerCase()) copyFileAtomic(path, output);
}

function numbered(zip, re) {
  return Object.keys(zip.files).filter((f) => re.test(f))
    .sort((a, b) => Number(a.match(/(\d+)\.xml$/)?.[1] ?? 0) - Number(b.match(/(\d+)\.xml$/)?.[1] ?? 0));
}

// 같은 태그가 안에 또 있어도(표 속 표, 글상자 속 문단) 짝을 맞춰 가장 바깥 요소만 [시작, 끝)으로
function outer(xml, tag) {
  const re = new RegExp(`<(/?)${tag}(?=[\\s>/])[^>]*>`, 'g');
  const out = [];
  let depth = 0; let start = 0;
  for (const m of xml.matchAll(re)) {
    if (!m[1] && m[0].endsWith('/>')) { if (!depth) out.push([m.index, m.index + m[0].length]); }
    else if (m[1]) { if (depth && --depth === 0) out.push([start, m.index + m[0].length]); }
    else if (depth++ === 0) start = m.index;
  }
  return out;
}
const inner = (el) => (el.endsWith('/>') ? '' : el.slice(el.indexOf('>') + 1, el.lastIndexOf('</')));

// 문단 하나의 글자 (w:t / a:t, 탭·줄바꿈 포함)
function paragraphText(xml, ns) {
  let out = '';
  const re = new RegExp(`<${ns}:t(?:\\s[^>]*)?(?<!/)>([\\s\\S]*?)</${ns}:t>|<${ns}:tab/>|<${ns}:(?:br|cr)(?=[\\s>/])[^>]*>`, 'g');
  for (const m of xml.matchAll(re)) out += m[1] !== undefined ? decode(m[1]) : m[0].includes('tab') ? '\t' : '\n';
  return out;
}
const paragraphs = (xml, ns) => outer(xml, `${ns}:p`).map(([s, e]) => paragraphText(xml.slice(s, e), ns));

// ── 읽기 ─────────────────────────────────────────────────

// 표 → 행 → 칸. 칸 안의 표는 "a | b" 줄로 그 칸 글자에 들어간다
function tableRows(tbl) {
  const body = inner(tbl);
  return outer(body, 'w:tr').map(([s, e]) => {
    const row = inner(body.slice(s, e));
    return outer(row, 'w:tc').map(([a, b]) => blockText(inner(row.slice(a, b))));
  });
}

// 문단과 표를 문서 순서대로 글자로 (글상자 안 표는 그 문단 안에서 다룬다 — 표에서 자르면 앞뒤 글이 사라진다)
function blockText(xml) {
  return outer(xml, 'w:(?:p|tbl)').map(([s, e]) => {
    const el = xml.slice(s, e);
    return el.startsWith('<w:tbl') ? tableRows(el).map((r) => r.join(' | ')).join('\n') : wordParagraph(el);
  }).join('\n');
}
// 문단 글. 글상자 글은 놓인 자리에서 줄을 바꿔 넣는다
function wordParagraph(el) {
  const boxes = outer(el, 'w:txbxContent');
  if (!boxes.length) return paragraphText(el, 'w');
  const out = []; let pos = 0;
  for (const [s, e] of boxes) { out.push(paragraphText(el.slice(pos, s), 'w'), blockText(inner(el.slice(s, e)))); pos = e; }
  out.push(paragraphText(el.slice(pos), 'w'));
  return out.filter(Boolean).join('\n');
}

// 글상자는 새 형식(mc:Choice)과 옛 형식(mc:Fallback)이 같은 글을 두 번 담고 있어 읽을 때 하나는 뺀다
const dropFallback = (xml) => xml.replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, '');

// 꾸러미 안 관계(_rels) → [{ type(마지막 낱말), target(꾸러미 안 경로) }]
async function relsOf(zip, part) {
  const at = part.lastIndexOf('/') + 1;
  const f = zip.file(`${part.slice(0, at)}_rels/${part.slice(at)}.rels`);
  if (!f) return [];
  return [...(await f.async('string')).matchAll(/<Relationship\b[^>]*>/g)].filter((m) => attr(m[0], 'TargetMode') !== 'External').map((m) => ({
    type: (attr(m[0], 'Type') ?? '').split('/').pop(),
    target: resolvePart(part.slice(0, at), attr(m[0], 'Target') ?? ''),
  }));
}
function resolvePart(dir, target) {
  try { return decodeURI(new URL(target, `zip:///${dir}`).pathname).replace(/^\/+/, ''); } catch { return ''; }
}

const DOCX_ASIDE = { header: '머리글', footer: '바닥글', footnotes: '각주', endnotes: '미주', comments: '메모' };

/** 글이 든 docx 부품: 본문(이름이 document2.xml 같은 문서도 있다)과 머리글·바닥글·각주·미주·메모 → [{ name, where(본문은 null) }] */
async function docxParts(zip, path) {
  const main = (await relsOf(zip, '')).find((r) => r.type === 'officeDocument')?.target ?? 'word/document.xml';
  if (!zip.file(main)) throw damaged(path);
  const parts = new Map([[main, null]]);
  for (const r of await relsOf(zip, main)) if (DOCX_ASIDE[r.type] && zip.file(r.target)) parts.set(r.target, DOCX_ASIDE[r.type]);
  // 관계가 빠진 문서도 흔한 이름은 찾는다
  for (const f of Object.keys(zip.files)) {
    const kind = f.match(/^word\/(header|footer|footnotes|endnotes|comments)\d*\.xml$/)?.[1];
    if (kind && !parts.has(f)) parts.set(f, DOCX_ASIDE[kind]);
  }
  return [...parts].map(([name, where]) => ({ name, where }));
}

/** → { text(본문), tables, aside?: 본문 밖 글 [{ where, text }] (머리글·바닥글·각주·미주·메모·지운 글) } */
export async function readDocx(path) {
  const zip = await loadZip(path);
  const [main, ...rest] = await docxParts(zip, path);
  const xml = dropFallback(await zip.file(main.name).async('string'));
  const tables = outer(xml, 'w:tbl').map(([s, e]) => tableRows(xml.slice(s, e)));
  const aside = [];
  const deleted = [];
  const collectDeleted = (x) => { for (const m of x.matchAll(/<w:delText(?:\s[^>]*)?(?<!\/)>([\s\S]*?)<\/w:delText>/g)) deleted.push(decode(m[1])); };
  collectDeleted(xml);
  for (const p of rest) {
    const x = dropFallback(await zip.file(p.name).async('string'));
    collectDeleted(x);
    const text = blockText(x).trim();
    if (text) aside.push({ where: p.where, text });
  }
  if (deleted.length) aside.push({ where: '변경 추적으로 지운 글', text: deleted.join('') });
  return { text: blockText(xml), tables, ...(aside.length ? { aside } : {}) };
}

export async function readPptx(path) {
  const zip = await loadZip(path);
  const slides = [];
  for (const f of numbered(zip, /^ppt\/slides\/slide\d+\.xml$/)) {
    const xml = dropFallback(await zip.file(f).async('string'));
    slides.push(paragraphs(xml, 'a').filter(Boolean).join('\n'));
  }
  return { text: slides.map((s, n) => `--- 슬라이드 ${n + 1} ---\n${s}`).join('\n\n'), slides };
}

function cellText(cell) {
  const v = cell.value;
  if (v && typeof v === 'object' && 'formula' in v) return v.result === undefined ? `=${v.formula}` : String(v.result);
  return cell.text ?? '';
}

// 병합된 칸은 왼쪽 위 칸에만 값이 있고 나머지는 빈칸이다 → 시트 머리에 병합 범위를 적어 둔다
const sheetsText = (sheets) => sheets.map((s) => `--- 시트 ${s.name} ---${s.merges?.length ? ` (병합: ${s.merges.join(', ')} — 값은 왼쪽 위 칸에만)` : ''}\n${s.rows.map((r) => r.join('\t')).join('\n')}`).join('\n\n');

export async function readXlsx(path) {
  const wb = new ExcelJS.Workbook();
  try { await wb.xlsx.load(readFileSync(path)); } catch (e) { throw damaged(path, e); }
  const sheets = wb.worksheets.map((ws) => {
    const rows = [];
    ws.eachRow({ includeEmpty: true }, (row, r) => {
      const vals = [];
      for (let c = 1; c <= ws.columnCount; c++) {
        const cell = row.getCell(c);
        // 병합된 칸의 나머지 칸은 exceljs가 왼쪽 위 값을 그대로 돌려준다 → 한 번만 (Excel과 같게)
        vals.push(cell.isMerged && cell.master && cell.master.address !== cell.address ? '' : cellText(cell));
      }
      rows[r - 1] = vals;
    });
    const merges = Object.values(ws._merges ?? {}).map((m) => String(m.range ?? m.shortRange ?? m)).filter(Boolean);
    return { name: ws.name, rows: Array.from(rows, (r) => r ?? []), ...(merges.length ? { merges } : {}) };
  });
  return { text: sheetsText(sheets), sheets };
}

// ── csv ──────────────────────────────────────────────────
// 엑셀이 저장한 csv는 UTF-8(BOM) 또는 CP949. UTF-8로 읽히지 않으면 CP949로 본다.
export function decodeText(buf) {
  if (buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return buf.subarray(3).toString('utf8');
  if (buf[0] === 0xff && buf[1] === 0xfe) return new TextDecoder('utf-16le').decode(buf.subarray(2));
  if (buf[0] === 0xfe && buf[1] === 0xff) return new TextDecoder('utf-16be').decode(buf.subarray(2));
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch {}
  try { return new TextDecoder('euc-kr').decode(buf); } catch { return buf.toString('latin1'); }
}

export function parseCsv(text, sep) {
  if (!sep) {
    const first = text.slice(0, text.search(/\r?\n|$/));
    sep = first.includes(',') ? ',' : first.includes('\t') ? '\t' : first.includes(';') ? ';' : ',';
  }
  const rows = [];
  let row = []; let cell = ''; let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false; } else cell += ch;
    } else if (ch === '"' && cell === '') quoted = true;
    else if (ch === sep) { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += ch;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows;
}

// CSV 칸 값을 엑셀 셀 값으로: 원래 표기가 숫자와 똑같을 때만 숫자로 바꾼다.
// 앞자리 0(전화번호)·소수 끝 0(1.50)·-0(숫자로 바꾸면 부호가 사라짐)·16자리 이상은 문자열로 둬서 표기를 지킨다.
export function csvCellValue(v) {
  return /^-?(0|[1-9]\d*)(\.\d*[1-9])?$/.test(v) && v.length < 16 && v !== '-0' ? Number(v) : v;
}

export async function readCsv(path) {
  const rows = parseCsv(decodeText(readFileSync(path)));
  const sheets = [{ name: basename(path, extname(path)), rows }];
  return { text: sheetsText(sheets), sheets };
}

// ── 바꾸기 ───────────────────────────────────────────────
// 글자가 여러 조각(run)으로 쪼개져 있어도 찾을 수 있도록 문단(block) 단위로 이어 붙여 찾는다.
// 고치는 것은 일치한 부분이 걸친 조각뿐이다: 바꿀 말은 일치가 시작된 조각에 넣고,
// 뒤 조각에서는 일치한 부분만 지운다. 탭·줄바꿈·다른 조각과 그 서식은 그대로 둔다.
//   block: 'w:p' | 'a:p' | 'si' | 'is'   text: 'w:t' | 'a:t' | 't'   skip: 무시할 요소 (rPh 읽는 법 등)
//   sep: 글 사이에 보이는 탭·줄바꿈 요소 — 그 너머로 이어 찾지 않는다
//   newline(xml, at): 넣을 글의 줄바꿈을 나타낼 XML (없으면 \n 그대로)
//   weight(n): n번째 block의 일치 수에 곱할 값 (공유 문자열을 쓰는 셀 수)
const SEP = '\uffff'; // 탭·줄바꿈 요소 자리 (문서 글·찾을 말에는 나올 수 없는 문자)
const BREAK = '\ufffe'; // 새로 넣는 줄바꿈 자리

// 글 조각(run)과 그것이 든 block 번호. 빈 요소(<w:t/>, <w:t xml:space="preserve"/>)는 조각이 아니다
function scanRuns(xml, { block, text, skip, sep }) {
  const parts = [`<(/?)${block}(?=[\\s>/])[^>]*>`, `(<${text}(?:\\s[^>]*)?(?<!/)>)([\\s\\S]*?)(</${text}>)`, '<(/?)mc:Fallback(?=[\\s>/])[^>]*>'];
  if (sep) parts.push(`(<(?:${sep})(?=[\\s>/])[^>]*>)`);
  if (skip) parts.push(`<${skip}(?=[\\s>])[\\s\\S]*?</${skip}>`);
  const runs = []; const stack = []; let blocks = 0; let fallback = 0;
  const copies = new Set(); // mc:Fallback 안 block: 글상자의 옛 형식 사본이라 바꾸되 세지 않는다
  for (const m of xml.matchAll(new RegExp(parts.join('|'), 'g'))) {
    if (m[2] !== undefined) {
      if (stack.length) runs.push({ at: m.index, end: m.index + m[0].length, open: m[2], text: decode(m[3]), close: m[4], block: stack.at(-1) });
    } else if (m[5] !== undefined) { if (!m[0].endsWith('/>')) fallback += m[5] ? -1 : 1; } else if (sep && m[6] !== undefined) {
      if (stack.length) runs.push({ text: SEP, block: stack.at(-1) });
    } else if (m[1] === '/') stack.pop();
    else if (m[1] === '' && !m[0].endsWith('/>')) { if (fallback > 0) copies.add(blocks); stack.push(blocks++); }
  }
  const byBlock = new Map();
  for (const r of runs) { if (!byBlock.has(r.block)) byBlock.set(r.block, []); byBlock.get(r.block).push(r); }
  return { runs, byBlock, copies };
}

function replaceInXml(xml, spec, pairs, weight = () => 1) {
  const { runs, byBlock, copies } = scanRuns(xml, spec);
  const counts = pairs.map(() => 0);
  const repls = pairs.map(([, r]) => (spec.newline ? cleanText(r).replace(/\n/g, BREAK) : cleanText(r)));
  for (const [b, list] of byBlock) {
    pairs.forEach(([find], k) => {
      const joined = list.map((r) => r.text).join('');
      if (!find || !joined.includes(find)) return;
      // 글자마다 어느 조각에 속하는지
      const owner = new Array(joined.length);
      let p = 0;
      list.forEach((r, i) => { for (let j = 0; j < r.text.length; j++) owner[p++] = i; });
      const next = list.map(() => '');
      let hits = 0;
      for (let i = 0; i < joined.length;) {
        if (joined.startsWith(find, i)) { next[owner[i]] += repls[k]; i += find.length; hits++; } else { next[owner[i]] += joined[i]; i++; }
      }
      list.forEach((r, i) => { if (r.text !== next[i]) { r.text = next[i]; r.changed = true; } });
      counts[k] += copies.has(b) ? 0 : hits * weight(b);
    });
  }
  // 바뀐 조각만 다시 쓴다
  let out = ''; let pos = 0;
  for (const r of runs) {
    if (!r.changed) continue;
    let open = r.open;
    if (spec.preserve && !/xml:space=/.test(open) && (/^\s|\s$/.test(r.text) || r.text.includes(BREAK))) open = open.replace(/>$/, ' xml:space="preserve">');
    const body = r.text.includes(BREAK) ? r.text.split(BREAK).map(encode).join(spec.newline(xml, r.at)) : encode(r.text);
    out += xml.slice(pos, r.at) + open + body + r.close;
    pos = r.end;
  }
  return { xml: out + xml.slice(pos), counts, changed: pos > 0 };
}

// PowerPoint 줄바꿈은 글 조각(a:r) 밖에 둔다: 조각을 닫고 <a:br> 뒤에 같은 서식으로 다시 연다. 날짜·쪽 번호 필드 안이면 빈칸으로
function pptxNewline(xml, at) {
  const start = xml.lastIndexOf('<a:r>', at);
  const head = start < 0 ? '' : xml.slice(start + 5, at);
  if (start < 0 || head.includes('</a:r>')) return ' ';
  const rPr = head.match(/<a:rPr\b[^>]*\/>|<a:rPr\b[\s\S]*?<\/a:rPr>/)?.[0] ?? '';
  return `</a:t></a:r><a:br>${rPr}</a:br><a:r>${rPr}<a:t>`;
}

const docxNames = async (zip, path) => (await docxParts(zip, path)).map((p) => p.name);
const PPTX_PARTS = (zip) => Object.keys(zip.files).filter((f) => /^ppt\/(slides\/slide|notesSlides\/notesSlide)\d+\.xml$/.test(f));
const DOCX_TEXT = { block: 'w:p', text: 'w:t', sep: 'w:(?:tab|ptab|br|cr|noBreakHyphen)', preserve: true,
  newline: () => '</w:t><w:br/><w:t xml:space="preserve">' };
const PPTX_TEXT = { block: 'a:p', text: 'a:t', sep: 'a:br', newline: pptxNewline };

async function replaceInZip(path, files, spec, pairs, output) {
  const zip = await loadZip(path);
  const counts = pairs.map(() => 0);
  let changed = false;
  for (const f of await files(zip, path)) {
    const r = replaceInXml(await zip.file(f).async('string'), spec, pairs);
    r.counts.forEach((n, i) => { counts[i] += n; });
    if (r.changed) { zip.file(f, r.xml); changed = true; }
  }
  await saveChanged(zip, path, output, changed);
  return counts;
}

// ── xlsx 부품 ────────────────────────────────────────────

// 루트 요소의 접두어 ('x:' 등, 보통은 없음)
const prefixOf = (xml, root) => xml.match(new RegExp(`<(\\w+:)?${root}[\\s>]`))?.[1] ?? '';
const attr = (tag, name) => tag.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1];

/** 시트 목록 [{ name, part, kind: 'worksheet'|'chartsheet'|... }] (통합 문서 순서) */
async function xlsxSheets(zip, path) {
  const wb = await partText(zip, 'xl/workbook.xml', path);
  const rels = await partText(zip, 'xl/_rels/workbook.xml.rels', path);
  const target = {};
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], 'Id'); const t = attr(m[0], 'Target') ?? ''; const type = attr(m[0], 'Type') ?? '';
    target[id] = { part: t.startsWith('/') ? t.slice(1) : `xl/${t}`.replace(/\/[^/]+\/\.\.\//g, '/'), kind: type.split('/').pop() };
  }
  const p = prefixOf(wb, 'workbook');
  return [...wb.matchAll(new RegExp(`<${p}sheet\\b[^>]*>`, 'g'))].map((m) => {
    const id = m[0].match(/\sr:id="([^"]*)"|\s\w+:id="([^"]*)"/);
    const t = target[id?.[1] ?? id?.[2]] ?? {};
    return { name: decode(attr(m[0], 'name') ?? ''), part: t.part, kind: t.kind };
  });
}

// 공유 문자열 번호별로 그것을 쓰는 셀 수
function sharedRefs(sheetXmls) {
  const refs = new Map();
  for (const xml of sheetXmls) {
    for (const m of xml.matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
      if (!/\st="s"/.test(m[1]) || !m[2]) continue;
      const v = m[2].match(/<(?:\w+:)?v>(\d+)<\/(?:\w+:)?v>/);
      if (v) refs.set(Number(v[1]), (refs.get(Number(v[1])) ?? 0) + 1);
    }
  }
  return refs;
}

// 다음에 Excel로 열 때 수식을 모두 다시 계산하게 한다 (계산 순서 캐시도 버림)
async function forceRecalc(zip, path, { dropChain = false } = {}) {
  let wb = await partText(zip, 'xl/workbook.xml', path);
  const p = prefixOf(wb, 'workbook');
  const calc = wb.match(new RegExp(`<${p}calcPr\\b[^>]*?/?>`));
  if (calc) {
    const tag = /\sfullCalcOnLoad="/.test(calc[0]) ? calc[0].replace(/\sfullCalcOnLoad="[^"]*"/, ' fullCalcOnLoad="1"')
      : calc[0].replace(/\s*(\/?)>$/, ' fullCalcOnLoad="1"$1>');
    wb = wb.replace(calc[0], tag);
  } else {
    // calcPr는 정해진 순서 자리에 넣어야 한다 (뒤에 올 요소 앞, 없으면 끝)
    const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing',
      'fileRecoveryPr', 'webPublishObjects', 'extLst'].map((t) => wb.search(new RegExp(`<${p}${t}[\\s>/]`))).filter((i) => i >= 0);
    const at = after.length ? Math.min(...after) : wb.lastIndexOf(`</${p}workbook>`);
    wb = `${wb.slice(0, at)}<${p}calcPr fullCalcOnLoad="1"/>${wb.slice(at)}`;
  }
  zip.file('xl/workbook.xml', wb);
  if (dropChain && zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
    const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    zip.file('xl/_rels/workbook.xml.rels', rels.replace(/<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*\/>/g, ''));
    const ct = await zip.file('[Content_Types].xml').async('string');
    zip.file('[Content_Types].xml', ct.replace(/<Override\b[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/g, ''));
  }
}

async function replaceInXlsx(path, pairs, output) {
  const zip = await loadZip(path);
  const sheets = (await xlsxSheets(zip, path)).filter((s) => s.kind === 'worksheet' && s.part && zip.file(s.part));
  const xmls = await Promise.all(sheets.map((s) => zip.file(s.part).async('string')));
  const counts = pairs.map(() => 0);
  let changed = false;
  const add = (r) => { r.counts.forEach((n, i) => { counts[i] += n; }); changed ||= r.changed; };
  const sst = 'xl/sharedStrings.xml';
  if (zip.file(sst)) {
    const xml = await zip.file(sst).async('string');
    const p = prefixOf(xml, 'sst');
    const refs = sharedRefs(xmls);
    const r = replaceInXml(xml, { block: `${p}si`, text: `${p}t`, skip: `${p}rPh`, preserve: true }, pairs, (n) => refs.get(n) ?? 0);
    add(r);
    if (r.changed) zip.file(sst, r.xml);
  }
  // 셀 안에 직접 든 글자 (inlineStr)
  sheets.forEach((s, i) => {
    const p = prefixOf(xmls[i], 'worksheet');
    const r = replaceInXml(xmls[i], { block: `${p}is`, text: `${p}t`, skip: `${p}rPh`, preserve: true }, pairs);
    add(r);
    if (r.changed) zip.file(s.part, r.xml);
  });
  if (counts.some(Boolean)) await forceRecalc(zip, path);
  await saveChanged(zip, path, output, changed);
  return counts;
}

/** 찾아 바꾸기 → 쌍마다 바꾼 수 [n, ...] */
export async function replaceInFile(path, ext, pairs, output = path) {
  if (ext === 'docx') return replaceInZip(path, docxNames, DOCX_TEXT, pairs, output);
  if (ext === 'pptx') return replaceInZip(path, PPTX_PARTS, PPTX_TEXT, pairs, output);
  if (ext === 'xlsx') return replaceInXlsx(path, pairs, output);
  throw new Error(`파일 엔진이 지원하지 않는 형식: .${ext}`);
}

// ── {{자리표시자}} ────────────────────────────────────────
export const PLACEHOLDER = /\{\{\s*([^{}]+?)\s*\}\}/g;

// 바꾸기와 같은 단위(문단마다 이어 붙인 글자)에서 찾아야 그대로 바꿀 수 있다
const blockTexts = (xml, spec) => [...scanRuns(xml, spec).byBlock.values()].flatMap((list) => list.map((r) => r.text).join('').split(SEP));

async function searchableTexts(path, ext) {
  if (ext === 'csv') return [(await readCsv(path)).text];
  const zip = await loadZip(path);
  const texts = [];
  const scan = async (files, spec) => { for (const f of files) texts.push(...blockTexts(await zip.file(f).async('string'), spec)); };
  if (ext === 'docx') await scan(await docxNames(zip, path), DOCX_TEXT);
  else if (ext === 'pptx') await scan(PPTX_PARTS(zip), PPTX_TEXT);
  else if (ext === 'xlsx') {
    if (zip.file('xl/sharedStrings.xml')) {
      const xml = await zip.file('xl/sharedStrings.xml').async('string');
      const p = prefixOf(xml, 'sst');
      texts.push(...blockTexts(xml, { block: `${p}si`, text: `${p}t`, skip: `${p}rPh` }));
    }
    for (const s of await xlsxSheets(zip, path)) {
      if (s.kind !== 'worksheet' || !zip.file(s.part)) continue;
      const xml = await zip.file(s.part).async('string');
      const p = prefixOf(xml, 'worksheet');
      texts.push(...blockTexts(xml, { block: `${p}is`, text: `${p}t`, skip: `${p}rPh` }));
    }
  } else throw new Error(`파일 엔진이 지원하지 않는 형식: .${ext}`);
  return texts;
}

/** {{이름}} 자리표시자 목록 (본문·머리글·바닥글·각주·슬라이드 노트 포함) → [{ name, value, kind, raw: [실제 표기...] }] */
export async function placeholders(path, ext) {
  const found = new Map();
  for (const t of await searchableTexts(path, ext)) {
    for (const m of t.matchAll(PLACEHOLDER)) {
      if (!found.has(m[1])) found.set(m[1], new Set());
      found.get(m[1]).add(m[0]);
    }
  }
  return [...found].map(([name, raw]) => ({ name, value: '', kind: 'placeholder', raw: [...raw] }));
}

// ── xlsx 셀 쓰기 ─────────────────────────────────────────

const colNum = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };

function parseAddr(addr) {
  const m = String(addr).replace(/\$/g, '').toUpperCase().match(/^([A-Z]{1,3})(\d{1,7})$/);
  if (!m || colNum(m[1]) > 16384 || Number(m[2]) < 1 || Number(m[2]) > 1048576) throw new Error(`셀 주소가 올바르지 않습니다: ${addr} (예: A1, B12)`);
  return { col: colNum(m[1]), row: Number(m[2]), ref: `${m[1]}${Number(m[2])}` };
}

function cellXml(p, ref, style, value) {
  const s = style ? ` s="${style}"` : '';
  if (value === null || value === undefined || value === '') return `<${p}c r="${ref}"${s}/>`;
  if (typeof value === 'number' && Number.isFinite(value)) return `<${p}c r="${ref}"${s}><${p}v>${value}</${p}v></${p}c>`;
  if (typeof value === 'boolean') return `<${p}c r="${ref}"${s} t="b"><${p}v>${value ? 1 : 0}</${p}v></${p}c>`;
  const str = cleanText(value);
  if (str.startsWith('=') && str.length > 1) return `<${p}c r="${ref}"${s}><${p}f>${encode(str.slice(1))}</${p}f></${p}c>`;
  const keep = /^\s|\s$/.test(str) ? ' xml:space="preserve"' : '';
  return `<${p}c r="${ref}"${s} t="inlineStr"><${p}is><${p}t${keep}>${encode(str)}</${p}t></${p}is></${p}c>`;
}

// 시트 XML 하나에 셀 값을 쓴다 (행·셀이 없으면 순서에 맞춰 만든다)
function setCellInSheet(xml, addr, value) {
  const p = prefixOf(xml, 'worksheet');
  const { col, row, ref } = parseAddr(addr);
  if (new RegExp(`<${p}sheetData\\s*/>`).test(xml)) xml = xml.replace(new RegExp(`<${p}sheetData\\s*/>`), `<${p}sheetData></${p}sheetData>`);
  const dataOpen = xml.match(new RegExp(`<${p}sheetData\\b[^>]*>`));
  const dataEnd = xml.indexOf(`</${p}sheetData>`);
  if (!dataOpen || dataEnd < 0) throw new Error('시트 구조를 읽을 수 없습니다');
  const dataStart = dataOpen.index + dataOpen[0].length;
  const data = xml.slice(dataStart, dataEnd);

  const rowRe = new RegExp(`<${p}row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${p}row>)`, 'g');
  let newData;
  let found = null; let insertAt = data.length;
  const odd = () => new Error('이 엑셀 파일은 행·셀 번호가 빠져 있어 프로그램 없이 셀을 쓸 수 없습니다 (Excel이 있으면 engine "app")');
  for (const m of data.matchAll(rowRe)) {
    const r = Number(attr(m[1], 'r'));
    if (!r) throw odd();
    if (r === row) { found = m; break; }
    if (r > row) { insertAt = m.index; break; }
  }
  if (!found) {
    newData = `${data.slice(0, insertAt)}<${p}row r="${row}">${cellXml(p, ref, null, value)}</${p}row>${data.slice(insertAt)}`;
  } else {
    const attrs = found[1].replace(/\sspans="[^"]*"/, ''); // 칸 범위 힌트는 바뀔 수 있어 뺀다
    const cells = found[2] ?? '';
    const cellRe = new RegExp(`<${p}c\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${p}c>)`, 'g');
    let cell = null; let at = cells.length;
    for (const m of cells.matchAll(cellRe)) {
      const c = attr(m[1], 'r');
      if (!c) throw odd();
      const n = colNum(c.replace(/\d+/g, ''));
      if (n === col) { cell = m; break; }
      if (n > col) { at = m.index; break; }
    }
    let body;
    if (cell) {
      if (/<(?:\w+:)?f\b[^>]*\bt="(?:shared|array)"[^>]*\bref="/.test(cell[2] ?? '')) {
        throw new Error(`${ref} 셀은 여러 셀이 함께 쓰는 수식의 기준 셀이라 프로그램 없이 바꿀 수 없습니다 (Excel이 있으면 engine 'app')`);
      }
      body = cells.slice(0, cell.index) + cellXml(p, ref, attr(cell[1], 's'), value) + cells.slice(cell.index + cell[0].length);
    } else {
      // 새 셀은 그 행의 서식을 따른다
      const rowStyle = /\scustomFormat="1"/.test(found[1]) ? attr(found[1], 's') : null;
      body = cells.slice(0, at) + cellXml(p, ref, rowStyle, value) + cells.slice(at);
    }
    newData = `${data.slice(0, found.index)}<${p}row${attrs}>${body}</${p}row>${data.slice(found.index + found[0].length)}`;
  }
  xml = xml.slice(0, dataStart) + newData + xml.slice(dataEnd);

  // 사용 범위(dimension) 넓히기
  const dim = xml.match(new RegExp(`<${p}dimension\\b[^>]*\\sref="([^"]*)"[^>]*/>`));
  if (dim) {
    const [a, b = a] = dim[1].split(':');
    try {
      const x = parseAddr(a); const y = parseAddr(b);
      const ref2 = `${colName(Math.min(x.col, col))}${Math.min(x.row, row)}:${colName(Math.max(y.col, col))}${Math.max(y.row, row)}`;
      xml = xml.replace(dim[0], dim[0].replace(/\sref="[^"]*"/, ` ref="${ref2}"`));
    } catch { /* 이상한 범위는 그대로 */ }
  }
  return xml;
}

/** 엑셀 셀 쓰기 (파일 엔진). 차트·그림·피벗 등은 그대로 남는다 */
/** 병합돼 가려진 셀: 쓸 셀 주소들 가운데 → [{ addr, top: 보이는(왼쪽 위) 셀 }] */
export async function coveredCells(path, addrs, sheet) {
  const zip = await loadZip(path);
  const all = await xlsxSheets(zip, path);
  const ws = sheet ? all.find((s) => s.name === sheet) : all.find((s) => s.kind === 'worksheet');
  if (!ws?.part || !zip.file(ws.part)) return [];
  const at = (a) => {
    const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(a.trim());
    return m && [[...m[1].toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0), Number(m[2])];
  };
  const merged = [...(await zip.file(ws.part).async('string')).matchAll(/<(?:\w+:)?mergeCell\s[^>]*ref="([^":]+):([^"]+)"/g)]
    .map((m) => ({ top: m[1], from: at(m[1]), to: at(m[2]) })).filter((r) => r.from && r.to);
  return addrs.flatMap((addr) => {
    const c = at(addr);
    const r = c && merged.find(({ from, to }) => c[0] >= from[0] && c[0] <= to[0] && c[1] >= from[1] && c[1] <= to[1]);
    return r && (c[0] !== r.from[0] || c[1] !== r.from[1]) ? [{ addr, top: r.top }] : [];
  });
}

export async function setXlsxCells(path, cells, { sheet, output = path } = {}) {
  const zip = await loadZip(path);
  const all = await xlsxSheets(zip, path);
  const ws = sheet ? all.find((s) => s.name === sheet) : all.find((s) => s.kind === 'worksheet');
  if (!ws) throw new Error(`시트 없음: ${sheet ?? '(일반 시트가 없습니다)'}`);
  if (ws.kind !== 'worksheet' || !ws.part || !zip.file(ws.part)) throw new Error(`셀을 쓸 수 없는 시트입니다(차트 시트 등): ${ws.name}`);
  let xml = await zip.file(ws.part).async('string');
  for (const [addr, value] of Object.entries(cells)) xml = setCellInSheet(xml, addr, value);
  zip.file(ws.part, xml);
  await forceRecalc(zip, path, { dropChain: true });
  await saveZip(zip, output);
  return Object.keys(cells).length;
}
