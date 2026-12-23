// ooxmlmask.mjs — docx·pptx·xlsx·hwpx 꾸러미의 모든 부품에서 글을 읽고, 고른 값을 가리고, 남은 곳을 찾는다 (개인정보 가리기용).
//   본문 읽기에 나오지 않는 곳: 링크 주소, 지운 글, 필드, 메모와 쓴 사람, 문서 속성, 차트·피벗에 저장된 값, 바탕 슬라이드, 안에 든 문서 파일 …
//   부품을 하나하나 아는 대신, 글이 든 요소와 이름 있는 속성을 모두 훑는다. 문서 안의 문서·개체·글 파일도 내용으로 알아보고 연다 (partkind.mjs, hwpmask.mjs).
//   압축을 풀면 한도(unpack.mjs)를 넘거나 너무 깊이 든 것은 열지 않고 이름만 알린다.
//   시트 이름은 가리지 못한다 (남은 곳으로 알린다). 열지 못한 부품(xlsb·pdf·암호가 걸린 것 …)은 확인하지 못한 것으로 알린다.
import { readFileSync } from 'node:fs';
import { attrOf, decodeXml, encodeXml, relsOf, setAttr } from './excel-keep.mjs';
import { isCfb, readCfb, writeCfb } from './cfb.mjs';
import { utf16Text } from './csvtext.mjs';
import { cfbFits, checkCfb, cutPreview, maskCfb, scanCfb } from './hwpmask.mjs';
import { HEAD, hasOpaque, isPicture, kindOf, linesOf, pictureName, starBytes, starEdits, tailOf, utf8Xml, viewsOf } from './partkind.mjs';
import { makeFinder, sciNumbers, unescapeUrl } from './piifind.mjs';
import { blockTexts, loadZip, openZip, recalcBook, scanRuns, sharedRefs, syncTables, writeDocument, writeRuns } from './officefile.mjs';
import { Budget } from './unpack.mjs';
import { areaOf, eachCell, readBook } from './xlsxread.mjs';

export const PACKAGE_EXTS = new Set(['docx', 'docm', 'pptx', 'pptm', 'xlsx', 'xlsm', 'hwpx']);

const XML_PART = /\.(?:xml|vml|hpf|rdf)$/i;
const THUMBNAIL = /^(?:docProps\/thumbnail|Preview\/PrvImage)\.\w+$/i;
const PREVIEW = /^Preview\/PrvText\.txt$/i; // hwpx: 문서 앞부분의 글
// 찾을 때 보지 않는 부품: 서식·설정만 들었다 (가리기와 확인은 여기도 한다)
const NO_TEXT = /(?:^|\/)(?:\[Content_Types\]|theme\d*|styles\w*|fontTable|settings|webSettings|numbering|presProps|viewProps|tableStyles|calcChain)\.xml$/i;

// 여러 조각으로 나뉘어 저장되는 글: 문단(칸·메모)마다 이어 붙여 본다
const SPLIT = [
  { block: 'w:p', text: 'w:t', sep: 'w:(?:tab|ptab|br|cr|noBreakHyphen)', preserve: true },
  { block: 'w:p', text: 'w:delText', preserve: true },
  { block: 'w:p', text: 'w:instrText', preserve: true },
  { block: 'a:p', text: 'a:t', sep: 'a:br' },
  ...['', 'x:'].flatMap((p) => ['si', 'comment', 'is'].map((b) => ({ block: p + b, text: `${p}t`, skip: `${p}rPh`, preserve: true }))),
];
const specsOf = (xml) => SPLIT.filter((s) => xml.includes(`<${s.text}`) && xml.includes(`<${s.block}`));
const SPLIT_TEXT = new Set(SPLIT.map((s) => s.text));

const TAG = /<(\/?)([^\s<>/!?]+)((?:\s+[^\s=<>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>([^<]*)/g;
const ATTR = /([^\s=<>/]+)(\s*=\s*)("[^"]*"|'[^']*')/g;
const encodeText = (s) => encodeXml(s).replace(/&quot;/g, '"');
const local = (name) => name.slice(name.indexOf(':') + 1);
// 사람이 읽거나 적는 글이 드는 속성
const TEXT_ATTR = new Set(['descr', 'title', 'name', 'tooltip', 'author', 'alias', 'tag', 'val', 'v', 'display', 'displayName', 'displayText', 'value', 'caption', 'prompt', 'promptTitle',
  'error', 'errorTitle', 'userId', 'initials', 'instr', 'href', 'src', 'url', 'alt', 'string', 'text', 'lastEditedBy', 'description', 'address', 'uri', 'comment']);
const isFormula = (name) => /^(?:f|fmla|formula\d?|definedName|\w+Formula)$/.test(local(name));
const LITERAL = /"(?:[^"]|"")*"/g;
/** 숫자 하나뿐인가(좌표·크기·값). 0으로 시작하는 긴 숫자는 전화번호, 날짜로 시작하는 13자리는 주민등록번호일 수 있다 */
const plainNumber = (s) => /^\s*-?\d+(?:\.\d+)?\s*$/.test(s) && !/^\s*(?:0\d{9,10}|\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])[1-8]\d{6})\s*$/.test(s);
const worthIt = (s) => s.includes('@') || /\d{2}/.test(s);
const isExternal = (attrs) => /\sTargetMode\s*=\s*["']External["']/.test(attrs);
const targetOf = (attrs) => /\sTarget\s*=\s*("[^"]*"|'[^']*')/.exec(attrs)?.[1].slice(1, -1);

async function open(buf, budget) {
  try { const zip = await openZip(buf, budget); zip.lenient = true; return zip; } catch { return null; } // 암호가 걸렸거나 꾸러미가 아닌 것
}
const files = (zip) => Object.values(zip.files).filter((f) => !f.dir && !zip.shut.has(f.name));
/** XML이 아닌 부품의 내용 | null(한도를 넘김) */
async function bytes(f, budget) {
  // 그림은 앞부분만: 압축하지 않은 스캔 그림 여럿이 한도를 다 쓰지 않게
  if (pictureName(f.name)) { const head = await budget.head(f, HEAD); if (isPicture(head, f.name)) return head; }
  return whole(f, budget);
}
async function whole(f, budget) {
  try { return await budget.read(f); } catch (e) { if (e.code !== 'TOO_BIG') throw e; return null; }
}
const addAll = (to, list) => { for (const x of list) to.push(x); }; // push(...list)는 수십만 개면 멈춘다
/** 문서 전체를 한도 안에서 풀 수 있는가. 다른 엔진(rhwp)에 넘기기 전에 본다: 엔진에는 한도가 없다 */
export async function fitsLimits(path) {
  const buf = readFileSync(path); const budget = new Budget(buf.length);
  if (isCfb(buf)) return cfbFits(readCfb(buf), budget);
  if (kindOf(buf).kind !== 'zip') return true;
  const zip = await open(buf, budget); if (!zip) return true; // 깨진 파일은 엔진이 알린다
  if (zip.shut.size) return false;
  for (const f of files(zip)) if (!isXmlPart(f.name) && !await whole(f, budget)) return false;
  return true;
}
const HWPX_SECTION = /^Contents\/(?:section|masterpage)\d*\.xml$/i;
// 칸이 많은 부품: 글은 SPLIT으로 충분하고, 전체를 펼치면 느리다
const BIG = /^xl\/(?:worksheets\/[^/]+|sharedStrings|calcChain)\.xml$/i;
const isXmlPart = (name) => XML_PART.test(name) || /\.rels$/i.test(name);
/** xlsb: 칸이 이진으로 들어 있어 읽지 못한다 */
const isXlsb = (zip) => !!zip.file('xl/workbook.bin');

const PIECE = 4 << 20;
/** 큰 XML을 문단·줄(가장 바깥 것)이 끝나는 곳에서 나눈다: 조각 하나씩 보면 메모리가 파일 크기만큼만 든다. 이어 붙이면 원래 글이다 */
function* piecesOf(xml, part) {
  if (xml.length <= PIECE * 2 || !/<(?:w:p|hp:p|a:p|row)[\s>]/.test(xml) || /\/(?:charts|diagrams)\/|^xl\/(?!worksheets\/)/.test(part)) { yield xml; return; }
  const el = /<(w:p|hp:p|a:p|row)[\s>]/.exec(xml)[1];
  let from = 0; let depth = 0;
  for (const m of xml.matchAll(new RegExp(`<(/?)${el}(?=[\\s>/])(?:"[^"]*"|[^">])*>`, 'g'))) {
    if (!m[1]) { if (!m[0].endsWith('/>')) depth++; continue; }
    const end = m.index + m[0].length;
    if (--depth === 0 && end - from > PIECE) { yield xml.slice(from, end); from = end; }
  }
  yield xml.slice(from);
}

// ── 찾기 ──

/** 부품마다 든 글 → { texts: [{ part, text, extra?: 펼쳐서 이은 글 }], unread: Set(열지 못한 부품) }. 조각은 줄로 나뉜다 (서로 이어 읽지 않게 탭을 붙인다) */
export async function scanFile(path) {
  const buf = readFileSync(path); const out = { texts: [], unread: new Set(), budget: new Budget(buf.length) };
  if (isCfb(buf)) await scanCfb(readCfb(buf), '', out); else { const zip = await loadZip(path, out.budget); zip.lenient = true; await scanZip(zip, out); }
  return out;
}

/** 부품 하나에서 찾기. name: 알릴 이름, file: 종류를 짐작할 파일 이름 */
export async function scanAny(name, buf, out, file = name) {
  const k = kindOf(buf, file);
  if (k.kind === 'zip') {
    try {
      await out.budget.box(async () => {
        const z = await open(buf.subarray(k.skip), out.budget);
        if (!z || isXlsb(z)) out.unread.add(name);
        if (z) await scanZip(z, out, `${name}/`, isXlsb(z));
      });
    } catch (e) { if (e.code !== 'TOO_BIG') throw e; out.unread.add(name); }
  } else if (k.kind === 'cfb') {
    try { await out.budget.box(() => scanCfb(readCfb(buf.subarray(k.skip)), name, out)); } catch { out.unread.add(name); }
  } else if (k.text !== undefined) {
    if (hasOpaque(k)) out.unread.add(name);
    const text = linesOf(k, worthIt).join('\t\n');
    if (text) out.texts.push({ part: name, text });
  } else if (k.kind === 'binary') {
    out.unread.add(name);
    const tail = tailOf(buf); if (tail) await scanAny(name, tail, { ...out, unread: new Set() }, '');
  }
}

async function scanZip(zip, all, at = '', quiet = false) {
  const out = all.texts;
  for (const n of zip.shut) all.unread.add(at + n);
  for (const f of files(zip)) {
    const lines = []; const extra = [];
    if (!isXmlPart(f.name)) {
      if (THUMBNAIL.test(f.name)) continue;
      const b = await bytes(f, all.budget);
      if (!b) { all.unread.add(at + f.name); continue; }
      if (!PREVIEW.test(f.name)) { await scanAny(at + f.name, b, quiet ? { ...all, unread: new Set() } : all); continue; }
      const t = b.toString('utf8');
      addAll(lines, t.split(/\r?\n/).slice(0, t.length >= 1000 ? -1 : undefined)); // 글 중간에서 끊기므로 마지막 줄은 믿지 않는다
    }
    if (/\.rels$/i.test(f.name)) {
      for (const m of (await f.async('string')).matchAll(TAG)) if (isExternal(m[3])) lines.push(unescapeUrl(decodeXml(targetOf(m[3]) ?? '')));
    } else if (XML_PART.test(f.name) && !NO_TEXT.test(f.name)) {
      for (const xml of piecesOf(await f.async('string'), f.name)) {
        const flat = BIG.test(f.name) ? [] : linesOf({ kind: 'xml', text: xml }, (l) => worthIt(l) && !plainNumber(l) && !/^\s*\{[\w-]+\}\s*$/.test(l));
        addAll(HWPX_SECTION.test(f.name) ? lines : extra, flat);
        for (const s of specsOf(xml)) addAll(lines, blockTexts(xml, s));
        for (const m of xml.matchAll(TAG)) {
          const [, close, name, attrs, , raw] = m;
          if (attrs && worthIt(attrs)) {
            for (const a of attrs.matchAll(ATTR)) {
              const v = decodeXml(a[3].slice(1, -1));
              if (TEXT_ATTR.has(local(a[1])) && worthIt(v) && !plainNumber(v)) lines.push(v);
            }
          }
          if (!raw || !worthIt(raw) || (!close && SPLIT_TEXT.has(name))) continue;
          const v = decodeXml(raw);
          if (!close && isFormula(name)) addAll(lines, v.match(LITERAL) ?? []);
          else if (!plainNumber(v) && !/^\s*\{[\w-]+\}\s*$/.test(v)) lines.push(v);
        }
      }
    }
    for (const l of lines.filter((x) => /%[2-7][0-9a-f]/i.test(x))) extra.push(unescapeUrl(l));
    const text = lines.filter(worthIt).join('\t\n');
    if (text || extra.length) out.push({ part: at + f.name, text, extra: extra.join('\t\n') });
  }
  // 병합에 가려진 칸의 숫자 (글은 위에서 이미 읽었다)
  const book = await bookOf(zip);
  for (const s of book?.sheets ?? []) {
    const text = (s.covered ?? []).filter((x) => x.number).map((x) => x.text).join('\t\n');
    if (text) out.push({ part: at + s.part, text });
  }
}

async function bookOf(zip) {
  if (!zip.file('xl/workbook.xml')) return null;
  try { return await readBook(zip, { details: true }); } catch { return null; }
}

// ── 가리기 ──

/**
 * 파일의 모든 부품에서 값을 가려 output에 쓴다. pairs: [[값, 가린 글]]
 * → { counts: Map(값 → 바꾼 수), formulas: 가린 글로 바꾼 수식 칸 수, unknown: 저장된 결과가 없어 확인하지 못한 수식 칸 수 }
 */
export async function maskFile(path, pairs, output) {
  const buf = readFileSync(path);
  const job = { masked: new Map(pairs), find: makeFinder(pairs), counts: new Map(), formulas: 0, unknown: 0, budget: new Budget(buf.length) };
  job.hit = (value, n = 1) => count(job, value, n);
  if (isCfb(buf)) { const cfb = readCfb(buf); await maskCfb(cfb, '', job); writeDocument(writeCfb(cfb), output); } else {
    const zip = await loadZip(path, job.budget); zip.lenient = true;
    await maskZip(zip, job);
    writeDocument(await pack(zip), output);
  }
  return { counts: job.counts, formulas: job.formulas, unknown: job.unknown };
}
async function pack(zip) {
  // 한글 파일은 형식 이름을 압축하지 않은 첫 부품으로 둔다
  if (zip.file('mimetype')) zip.file('mimetype', await zip.file('mimetype').async('nodebuffer'), { compression: 'STORE' });
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
const count = (job, value, n = 1) => job.counts.set(value, (job.counts.get(value) ?? 0) + n);

/** 부품 하나를 가린다 → 새 바이트 | null(바꿀 것이 없거나 열 수 없음. 열지 못한 것의 이름은 checkFile이 알린다) */
export async function maskAny(file, buf, job) {
  const k = kindOf(buf, file); const inside = buf.subarray(k.skip ?? 0);
  // 앞에 붙은 4바이트가 길이면 새 길이로
  const wrap = (b) => { if (!k.skip) return b; const h = Buffer.from(buf.subarray(0, 4)); if (h.readUInt32LE(0) === inside.length) h.writeUInt32LE(b.length, 0); return Buffer.concat([h, b]); };
  if (k.kind === 'zip' || k.kind === 'cfb') {
    try {
      return await job.budget.box(async () => {
        if (k.kind === 'zip') { const z = await open(inside, job.budget); return z && await maskZip(z, job) ? wrap(await pack(z)) : null; }
        let cfb; try { cfb = readCfb(inside); } catch { return null; }
        return await maskCfb(cfb, '', job) ? wrap(writeCfb(cfb)) : null;
      });
    } catch (e) { if (e.code !== 'TOO_BIG') throw e; return null; }
  }
  if (k.kind === 'xml') { const r = maskXml(k.text, job, file); return r.xml === k.text ? null : encodeXmlPart(r.xml, k); }
  return k.text === undefined ? null : starBytes(buf, k, job.find, job.hit);
}
/** 가린 XML → 바이트. UTF-8이 아니던 것은 UTF-8로 적고 선언도 고친다 */
function encodeXmlPart(xml, { encoding, bom }) {
  xml = utf8Xml(xml, { encoding });
  return Buffer.from((encoding === 'utf8' && bom) || encoding === 'utf8bom' ? `\ufeff${xml}` : xml, 'utf8');
}

function swap(text, job) {
  let out = ''; let pos = 0;
  for (const h of job.find(text)) {
    out += text.slice(pos, h.at) + h.text;
    pos = h.at + h.length;
    count(job, h.value);
  }
  return out + text.slice(pos);
}

async function maskZip(zip, job) {
  let changed = await maskNumbers(zip, job);
  let recalc = changed;
  for (const f of files(zip)) if (THUMBNAIL.test(f.name)) { await dropThumbnail(zip, f.name); changed = true; } // 첫 쪽이 그림으로 찍혀 있다
  if (await maskPivots(zip, job)) changed = true;
  for (const f of files(zip)) {
    const rels = /\.rels$/i.test(f.name);
    if (PREVIEW.test(f.name)) {
      const was = (await bytes(f, job.budget))?.toString('utf8'); if (was === undefined) continue; const k = { kind: 'text', text: was };
      const next = cutPreview(starText(was, starEdits(viewsOf(k), job.find, () => {})));
      if (next !== was) { zip.file(f.name, next); changed = true; }
      continue;
    }
    if (!rels && !XML_PART.test(f.name)) {
      const b = await bytes(f, job.budget); const next = b && await maskAny(f.name, b, job);
      if (next) { zip.file(f.name, next); changed = true; }
      continue;
    }
    const xml = await f.async('string');
    // 공유 문자열은 그것을 쓰는 칸 수로 센다
    const refs = f.name === 'xl/sharedStrings.xml' ? sharedRefs(await Promise.all(files(zip).filter((x) => /^xl\/worksheets\/[^/]+\.xml$/.test(x.name)).map((x) => x.async('string')))) : null;
    const r = rels ? { xml: maskRels(xml, job) } : maskPieces(xml, job, f.name, refs ? (n) => refs.get(n) || 1 : undefined);
    if (r.xml === xml) continue;
    zip.file(f.name, r.xml);
    changed = true; recalc ||= !!r.recalc;
  }
  if (changed && zip.file('xl/workbook.xml')) { await syncTables(zip, ''); if (recalc) await recalcBook(zip, '', { dropChain: true }); } // 수식이 없어진 칸이 계산 순서에 남으면 Excel이 파일을 고친다
  return changed;
}

/** 링크 주소: 보통 글이면 그대로, %40처럼 바꿔 적은 것이면 풀어서 가린 뒤 다시 바꿔 적는다 */
function maskRels(xml, job) {
  return xml.replace(TAG, (tag, _c, _n, attrs) => {
    if (!isExternal(attrs)) return tag;
    const raw = targetOf(attrs); const target = decodeXml(raw ?? '');
    if (!target || !worthIt(target)) return tag;
    let next = swap(target, job);
    if (job.find(unescapeUrl(next)).length) {
      // 주소의 '?' 앞뒤와 '&' 조각마다 따로 (고칠 것이 없는 조각은 적힌 그대로)
      next = next.split(/([?&=,;])/).map((p) => { const plain = unescapeUrl(p); const out = swap(plain, job); return out === plain ? p : encodeURI(out); }).join('');
    }
    return next === target ? tag : tag.replace(raw, () => encodeXml(next));
  });
}

function maskPieces(xml, job, part, weight) {
  const out = []; let recalc = false;
  for (const p of piecesOf(xml, part)) { const r = maskXml(p, job, part, weight); out.push(r.xml); recalc ||= r.recalc; }
  return { xml: out.join(''), recalc };
}
function maskXml(xml, job, part, weight = () => 1) {
  let formula = false;
  // 조각으로 나뉜 글은 문단째 찾아, 가린 글은 첫 조각에 넣고 뒤 조각에서는 그 부분만 뺀다
  let cells = false;
  for (const s of specsOf(xml)) {
    const { runs, byBlock, copies } = scanRuns(xml, s);
    for (const [b, list] of byBlock) {
      const joined = list.map((r) => r.text).join('');
      const hits = worthIt(joined) ? job.find(joined) : [];
      if (!hits.length) continue;
      let at = 0;
      for (const r of list) {
        const end = at + r.text.length;
        let next = ''; let pos = at;
        for (const h of hits) {
          const stop = h.at + h.length;
          if (stop <= at || h.at >= end) continue;
          next += joined.slice(pos, Math.max(pos, h.at)) + (h.at >= at ? h.text : '');
          pos = Math.min(end, stop);
        }
        next += joined.slice(pos, end);
        if (next !== r.text) { r.text = next; r.changed = true; }
        at = end;
      }
      if (!copies.has(b)) for (const h of hits) count(job, h.value, weight(b));
    }
    const r = writeRuns(xml, runs, s);
    if (r.changed) { xml = r.xml; cells ||= /(?:si|is)$/.test(s.block); }
  }
  const sheet = /^xl\/worksheets\//.test(part); let levels = false;
  let strings = false; // 차트의 글 저장값(strCache) 안, 외부 연결의 글 칸
  let out = xml.replace(TAG, (tag, close, name, attrs, _s, raw) => {
    const el = local(name);
    if (el === 'strCache' || el === 'strLit' || el === 'strDim') strings = !close;
    else if (el === 'cell' && !close) strings = /\st="str"/.test(attrs);
    else if (el === 'numDim') levels = !close;
    let head = tag.slice(0, tag.length - raw.length); let text = raw;
    if (attrs && worthIt(attrs)) {
      const next = attrs.replace(ATTR, (a, key, eq, q) => {
        const v = decodeXml(q.slice(1, -1)); const k = local(key);
        // 시트 이름에는 *를 쓸 수 없고 수식이 그 이름을 쓴다. 숫자뿐인 것은 글이 드는 속성일 때만
        if (!worthIt(v) || (el === 'sheet' && k === 'name') || k === 'sheet' || k === 'location') return a;
        if (NUMBER.test(v) && !(TEXT_ATTR.has(k) && k !== 'v' && k !== 'val') && !/^(?:filter|customFilter|s)$/.test(el)) {
          const same = job.find.number(v);
          if (!same) return a;
          count(job, same); return `${key}${eq}"0"`; // 숫자만 올 수 있는 자리
        }
        const n = swap(v, job);
        return n === v ? a : `${key}${eq}"${encodeXml(n)}"`;
      });
      if (next !== attrs) head = head.replace(attrs, () => next);
    }
    if (raw && NUMBER.test(raw) && !close && (el === 'v' ? !strings : NUMERIC.test(el) || (levels && el === 'pt'))) {
      const same = !sheet && job.find.number(raw); // 시트의 칸은 maskNumbers가 가렸다
      if (same) { count(job, same); text = '0'; }
    } else if (raw && worthIt(raw) && !(!close && SPLIT_TEXT.has(name))) {
      const v = decodeXml(raw);
      const n = !close && isFormula(name) ? maskFormula(v, job) : swap(v, job);
      if (n !== v) { text = encodeText(n); if (isFormula(name)) formula = true; }
    }
    return head + text;
  });
  // 서식·하이픈 요소로 나뉜 글, 설명(comment)·CDATA에 남은 것은 글자만 덮는다
  if (!BIG.test(part)) out = starText(out, starEdits(viewsOf({ kind: 'xml', text: out }), job.find, job.hit));
  return { xml: out, recalc: formula || cells };
}

const NUMBER = /^\s*-?\d+(?:\.\d+)?(?:E\+?\d+)?\s*$/i;
// 글이 숫자여야 하는 요소
const NUMERIC = /^(?:u?i[1248]|u?int|r[48]|decimal|cy|integerParam|posOffset)$/;
/** 수식: 따옴표 안의 글은 가린 글로, 숫자는 0으로 */
const maskFormula = (f, job) => f.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? swap(p, job) : p.replace(/(?<![\w.$:!'\]])\d{8,}(?![\w.:(!'])/g, (n) => {
  const same = job.find.number(n);
  if (same) count(job, same);
  return same ? '0' : n;
}))).join('');
const starText = (text, edits) => { let out = ''; let pos = 0; for (const e of edits) { out += text.slice(pos, e.at) + e.text; pos = e.at + e.length; } return out + text.slice(pos); };

/**
 * 피벗의 저장값: 숫자 칸은 숫자만 올 수 있어 0부터 쓰지 않은 수로 바꾼다 (공유 항목은 서로 달라야 한다). 최솟값·최댓값도 맞추고, 열 때 새로 고치게 한다
 */
async function maskPivots(zip, job) {
  let changed = false;
  const names = files(zip).map((f) => f.name).filter((n) => /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(n));
  for (const name of names) {
    let hit = false; const seen = new Map(); const cols = new Set(); // 열 → 남은 숫자들 [최소, 최대], 가린 숫자가 있는 열
    const note = (i, v) => { const n = Number(v); const r = seen.get(i) ?? [n, n]; seen.set(i, [Math.min(r[0], n), Math.max(r[1], n)]); };
    const same = (v) => { const x = NUMBER.test(v) ? job.find.number(v) : undefined; if (x) { count(job, x); hit = true; } return x; };
    const recs = (await relsOf(zip, name)).find((r) => r.type === 'pivotCacheRecords')?.part;
    if (recs && zip.file(recs)) {
      const xml = await zip.file(recs).async('string'); let i = 0;
      const out = xml.replace(/<((?:\w+:)?)(r|[a-z])\b([^>]*?)(\/?)>/g, (tag, _p, el, attrs) => {
        if (el === 'r') { i = 0; return tag; }
        const at = i++;
        if (el !== 'n') return tag;
        const v = attrOf(tag, 'v') ?? '';
        if (same(v)) { note(at, 0); cols.add(at); return tag.replace(/(\sv=)"[^"]*"/, '$1"0"'); }
        note(at, v); return tag;
      });
      if (out !== xml) zip.file(recs, out);
    }
    const xml = await zip.file(name).async('string'); let i = -1;
    let out = xml.replace(/<((?:\w+:)?)cacheField\b[^>]*?(?:(?<=\/)>|>[\s\S]*?<\/\1cacheField>)/g, (field) => {
      i++;
      return field.replace(/<((?:\w+:)?)sharedItems\b[^>]*?(?:(?<=\/)>|>[\s\S]*?<\/\1sharedItems>)/, (items) => {
        const used = new Set([...items.matchAll(/<(?:\w+:)?([ns])\s[^>]*?\bv="([^"]*)"/g)].map((m) => m[1] + m[2].toLowerCase()));
        items = items.replace(/<(?:\w+:)?([ns])\s[^>]*>/g, (tag, el) => {
          const raw = attrOf(tag, 'v') ?? '';
          if (el === 'n') {
            if (!same(raw)) { note(i, raw); return tag; }
            let n = 0; while (used.has(`n${n}`)) n++;
            used.add(`n${n}`); note(i, n); cols.add(i);
            return tag.replace(/(\sv=)"[^"]*"/, `$1"${n}"`);
          }
          const masked = swap(raw, job);
          if (masked === raw) return tag;
          hit = true; let next = masked; for (let n = 2; used.has(`s${next.toLowerCase()}`); n++) next = `${masked} (${n})`;
          used.add(`s${next.toLowerCase()}`);
          return tag.replace(/(\sv=)"[^"]*"/, (_m, a) => `${a}"${encodeXml(next)}"`);
        });
        return items.replace(/\s(minValue|maxValue)="([^"]*)"/g, (a, k, v) => (same(v) || cols.has(i) ? ` ${k}="${seen.get(i)?.[k === 'minValue' ? 0 : 1] ?? 0}"` : a));
      }).replace(/\s(?:startNum|endNum)="([^"]*)"/g, (a, v) => (same(v) ? '' : a));
    });
    if (!hit) continue;
    out = out.replace(/<(?:\w+:)?pivotCacheDefinition\b[^>]*>/, (tag) => setAttr(tag, 'refreshOnLoad', '1'));
    zip.file(name, out); changed = true;
  }
  return changed;
}

/**
 * 숫자로 저장돼 서식으로만 번호처럼 보이는 칸(01012345678, 900101-1234567)과 결과가 개인정보인 수식 칸은 가린 글로 바꾼다.
 * 수식을 두면 Excel이 다시 계산해 가린 번호가 다시 나온다 (=TEXT(A1,"000-0000-0000"), ="010-"&A2&"-"&B2)
 */
async function maskNumbers(zip, job) {
  let changed = false;
  for (const s of (await bookOf(zip))?.sheets ?? []) {
    const hits = new Set();
    // 서식이 달라 보이지 않는 같은 번호도 (앞자리 0이 없는 전화번호, 수식이 보고 있는 숫자)
    const number = (x) => job.find.number(x.text) ?? (x.value === undefined ? undefined : job.find.number(String(x.value)));
    for (const x of [...s.cells, ...(s.covered ?? [])]) {
      if (x.formula != null && x.result === undefined) job.unknown++;
      else if (x.text && (x.number || x.formula != null || x.arrayed) && (number(x) || (worthIt(x.text) && job.find(x.text).length))) hits.add(`${x.r},${x.c}`);
    }
    if (!hits.size) continue;
    const xml = await zip.file(s.part).async('string');
    const shown = new Map([...s.cells, ...(s.covered ?? [])].map((x) => [`${x.r},${x.c}`, x]));
    const cells = []; const groups = new Map(); const areas = [];
    eachCell(xml, (cell) => {
      const f = /<((?:\w+:)?)f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/.exec(cell.body);
      if (f) {
        cell.f = { tag: f[0], p: f[1], type: /\st="(\w+)"/.exec(f[2])?.[1], si: /\ssi="(\d+)"/.exec(f[2])?.[1], text: f[3] };
        const ref = /\sref="([^"]*)"/.exec(f[2])?.[1];
        if (cell.f.type === 'shared' && f[3]) groups.set(cell.f.si, { r: cell.r, c: cell.c, f: decodeXml(f[3]), split: hits.has(`${cell.r},${cell.c}`) });
        if ((cell.f.type === 'array' || cell.f.type === 'dataTable') && ref) areas.push(areaOf(ref));
      }
      cells.push(cell);
    });
    // 배열 수식은 칸 하나만 바꿀 수 없다: 걸린 칸이 있으면 모두 지금 값으로 남긴다
    const inArea = (a, r, c) => r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2;
    const frozen = areas.filter((a) => a && [...hits].some((k) => inArea(a, ...k.split(',').map(Number))));
    const { _formula } = groups.size ? await import('./excel.mjs') : {};
    const edits = [];
    for (const { r, c, attrs, body, at, end, f } of cells) {
      const inFrozen = frozen.some((a) => inArea(a, r, c));
      if (inFrozen || (f && hits.has(`${r},${c}`))) job.formulas++;
      const key = `${r},${c}`; const p = /^<((?:\w+:)?)c/.exec(xml.slice(at, at + 40))?.[1] ?? '';
      if (hits.has(key)) {
        const x = shown.get(key); const same = number(x);
        if (same) count(job, same);
        const text = same ? job.masked.get(same) : swap(x.text, job);
        edits.push([at, end, `<${p}c${attrs.replace(/\s+(?:t|cm)="\w+"/g, '').replace(/\s*\/?$/, '')} t="inlineStr"><${p}is><${p}t xml:space="preserve">${encodeText(text)}</${p}t></${p}is></${p}c>`]);
      } else if (f && inFrozen) {
        edits.push([at, end, xml.slice(at, end).replace(f.tag, '').replace(/^(<[^>]*?)\scm="\d+"/, '$1')]);
      } else if (f?.type === 'shared' && !f.text && groups.get(f.si)?.split) {
        // 함께 쓰던 수식의 기준 칸이 없어졌으니 칸마다 따로 적는다
        const m = groups.get(f.si);
        edits.push([at, end, xml.slice(at, end).replace(f.tag, () => `<${f.p}f>${encodeText(_formula.slideFormula(m.f, r - m.r, c - m.c))}</${f.p}f>`)]);
      }
    }
    let out = ''; let pos = 0;
    for (const [a, b, t] of edits) { out += xml.slice(pos, a) + t; pos = b; }
    if (edits.length) zip.file(s.part, out + xml.slice(pos));
    changed = true;
  }
  return changed;
}

async function dropThumbnail(zip, name) {
  zip.remove(name);
  const esc = name.replace(/[.]/g, '\\.');
  // hwpx: 부품 목록에 적힌 것
  const hpf = await zip.file('Contents/content.hpf')?.async('string');
  if (hpf) {
    const item = new RegExp(`<opf:item\\b[^>]*\\shref="(?:\\.\\./)?${esc}"[^>]*?(?:/>|>\\s*</opf:item>)`, 'gi');
    if (item.test(hpf)) zip.file('Contents/content.hpf', hpf.replace(item, ''));
  }
  for (const [part, re] of [['META-INF/container.xml', new RegExp(`<ocf:rootfile\\b[^>]*\\sfull-path="${esc}"[^>]*/>`, 'gi')], ['META-INF/manifest.xml', new RegExp(`<odf:file-entry\\b[^>]*\\sfull-path="${esc}"[^>]*/>`, 'gi')], ['_rels/.rels', new RegExp(`<Relationship\\b[^>]*Target="/?${esc}"[^>]*/>`, 'gi')], ['[Content_Types].xml', new RegExp(`<Override\\b[^>]*PartName="/${esc}"[^>]*/>`, 'gi')]]) {
    const xml = await zip.file(part)?.async('string');
    if (xml && re.test(xml)) zip.file(part, xml.replace(re, ''));
  }
}

// ── 남은 곳 ──

/**
 * 값이 아직 든 부품과 열지 못한 부품 → { left: Map(값 → [부품 이름]), unread: [부품 이름] }. 태그 안팎을 가리지 않고 날 글로 본다.
 * 열지 못한 이진 부품은 글자 그대로 보이는 것만 찾고 unread에 넣는다 (그림·글꼴은 넣지 않는다)
 */
export async function checkFile(path, pairs) {
  const found = new Map(); const buf = readFileSync(path);
  const ctx = { find: makeFinder(pairs), unread: new Set(), budget: new Budget(buf.length), left: (value, part) => { if (!found.has(value)) found.set(value, new Set()); found.get(value).add(part); } };
  if (isCfb(buf)) await checkCfb(readCfb(buf), '', ctx, { top: true });
  else {
    const zip = kindOf(buf).kind === 'zip' && await open(buf, ctx.budget);
    if (zip) await checkZip(zip, ctx); else await checkAny('본문', buf, ctx, path);
  }
  return { left: new Map([...found].map(([v, set]) => [v, [...set]])), unread: [...ctx.unread] };
}

/** 부품 하나를 확인한다. name: 알릴 이름, file: 종류를 짐작할 파일 이름 */
export async function checkAny(name, buf, ctx, file = name) {
  const k = kindOf(buf, file);
  const look = (text) => { for (const { value } of ctx.find(text)) ctx.left(value, name); };
  if (k.kind === 'zip') {
    try {
      await ctx.budget.box(async () => {
        const z = await open(buf.subarray(k.skip), ctx.budget); const shut = !z || isXlsb(z);
        if (shut) ctx.unread.add(name);
        if (z) await checkZip(z, shut ? { ...ctx, unread: new Set() } : ctx, `${name}/`);
      });
    } catch (e) { if (e.code !== 'TOO_BIG') throw e; ctx.unread.add(name); }
  } else if (k.kind === 'cfb') {
    try { await ctx.budget.box(() => checkCfb(readCfb(buf.subarray(k.skip)), name, ctx)); } catch { ctx.unread.add(name); }
  } else if (k.text !== undefined) {
    look(k.kind === 'xml' ? decodeXml(k.text) : k.text);
    for (const v of viewsOf(k)) look(v.text);
    if (hasOpaque(k)) ctx.unread.add(name);
    if (buf.includes(0)) { look(utf16Text(buf)); look(utf16Text(buf, 1)); }
  } else if (k.kind !== 'none') {
    if (k.kind === 'binary') ctx.unread.add(name);
    const b = k.kind === 'media' && !/\.[ew]mf$/i.test(file) ? buf.subarray(0, HEAD) : buf;
    look(b.toString('latin1')); look(utf16Text(b)); look(utf16Text(b, 1));
    const tail = k.kind === 'binary' && tailOf(buf); if (tail) await checkAny(name, tail, { ...ctx, unread: new Set() }, '');
    if (k.kind === 'binary') for (const [n, value] of ctx.find.doubles) if (b.includes(n)) ctx.left(value, name);
  }
}

async function checkZip(zip, ctx, at = '') {
  for (const n of zip.shut) { ctx.unread.add(at + n); for (const { value } of ctx.find(n)) ctx.left(value, at + n); }
  for (const f of files(zip)) {
    const name = at + f.name;
    const look = (text) => { for (const { value } of ctx.find(text)) ctx.left(value, name); };
    look(f.name);
    const rels = /\.rels$/i.test(f.name);
    if (!isXmlPart(f.name)) { const b = await bytes(f, ctx.budget); if (b) await checkAny(name, b, ctx); else ctx.unread.add(name); continue; }
    for (const xml of piecesOf(await f.async('string'), f.name)) {
      const text = decodeXml(xml);
      look(text);
      if (/%[2-7][0-9a-f]/i.test(text)) look(unescapeUrl(text));
      for (const n of sciNumbers(text)) { const value = ctx.find.number(n); if (value) ctx.left(value, name); }
      for (const s of specsOf(xml)) for (const t of blockTexts(xml, s)) look(t);
      if (!rels && !BIG.test(f.name)) for (const v of viewsOf({ kind: 'xml', text: xml })) look(v.text);
    }
  }
}
