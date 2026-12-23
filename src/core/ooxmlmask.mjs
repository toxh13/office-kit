// ooxmlmask.mjs — docx·pptx·xlsx·hwpx 꾸러미의 모든 부품에서 글을 읽고, 고른 값을 가리고, 남은 곳을 찾는다 (개인정보 가리기용).
//   본문 읽기에 나오지 않는 곳: 링크 주소, 지운 글, 필드, 메모와 쓴 사람, 문서 속성, 차트·피벗에 저장된 값, 바탕 슬라이드, 안에 든 문서 파일 …
//   부품을 하나하나 아는 대신, 글이 든 요소와 이름 있는 속성을 모두 훑는다. 시트 이름과 OLE 개체(.bin)는 가리지 못한다 (남은 곳으로 알린다).
import JSZip from 'jszip';
import { decodeXml, encodeXml } from './excel-keep.mjs';
import { utf16Text } from './csvtext.mjs';
import { blockTexts, loadZip, recalcBook, saveZip, scanRuns, sharedRefs, syncTables, writeRuns } from './officefile.mjs';
import { areaOf, eachCell, readBook } from './xlsxread.mjs';

export const PACKAGE_EXTS = new Set(['docx', 'docm', 'pptx', 'pptm', 'xlsx', 'xlsm', 'hwpx']);

const XML_PART = /\.(?:xml|vml|hpf|rdf)$/i;
const NESTED = /\.(?:doc|ppt|xls)[xm]$/i;
const BINARY = /\.(?:bin|ole|js|doc|xls|ppt|msg|rtf|txt|csv)$/i;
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
/** 번호 하나뿐인 숫자(좌표·크기·값)인가. 0으로 시작하는 긴 숫자는 전화번호일 수 있다 */
const plainNumber = (s) => /^\s*-?\d+(?:\.\d+)?\s*$/.test(s) && !/^\s*0\d{9,10}\s*$/.test(s);
const worthIt = (s) => s.includes('@') || /\d{2}/.test(s);
const unescapeUrl = (s) => { try { return decodeURIComponent(s); } catch { return s.replace(/%40/g, '@'); } };

const isExternal = (attrs) => /\sTargetMode\s*=\s*["']External["']/.test(attrs);
const targetOf = (attrs) => /\sTarget\s*=\s*("[^"]*"|'[^']*')/.exec(attrs)?.[1].slice(1, -1);

async function open(file) {
  try { return await JSZip.loadAsync(await file.async('nodebuffer')); } catch { return null; } // 암호가 걸렸거나 꾸러미가 아닌 것
}
const files = (zip) => Object.values(zip.files).filter((f) => !f.dir);
/** hwpx 구역의 글: 문단·링크 주소마다 한 줄 (글자 모양이 바뀌는 자리에서 나뉜 글을 이어 본다) */
const hwpxLines = (xml) => decodeXml(xml.replace(/<\/?hp:(?:p|stringParam|script)\b[^>]*>/g, '\t\n').replace(/<hp:(?:tab|lineBreak|fwSpace|nbSpace)\b[^>]*>/g, ' ').replace(/<[^>]*>/g, ''));
const HWPX_SECTION = /^Contents\/(?:section|masterpage)\d*\.xml$/i;

// ── 찾기 ──

/** 부품마다 든 글 → [{ part, text }]. 조각은 줄로 나뉜다 (서로 이어 읽지 않게 탭을 붙인다) */
export async function packageTexts(path) { return textsOf(await loadZip(path)); }

async function textsOf(zip, at = '') {
  const out = [];
  for (const f of files(zip)) {
    const lines = [];
    if (NESTED.test(f.name)) { const z = await open(f); if (z) out.push(...await textsOf(z, `${at}${f.name}/`)); continue; }
    if (/\.rels$/i.test(f.name)) {
      for (const m of (await f.async('string')).matchAll(TAG)) if (isExternal(m[3])) lines.push(unescapeUrl(decodeXml(targetOf(m[3]) ?? '')));
    } else if (PREVIEW.test(f.name)) {
      const t = await f.async('string');
      lines.push(...t.split(/\r?\n/).slice(0, t.length >= 1000 ? -1 : undefined)); // 글 중간에서 끊기므로 마지막 줄은 믿지 않는다
    } else if (XML_PART.test(f.name) && !NO_TEXT.test(f.name)) {
      const xml = await f.async('string');
      if (HWPX_SECTION.test(f.name)) lines.push(...hwpxLines(xml).split('\t\n'));
      for (const s of specsOf(xml)) lines.push(...blockTexts(xml, s));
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
        if (!close && isFormula(name)) lines.push(...(v.match(LITERAL) ?? []));
        else if (!plainNumber(v) && !/^\s*\{[\w-]+\}\s*$/.test(v)) lines.push(v);
      }
    }
    const text = lines.filter(worthIt).join('\t\n');
    if (text) out.push({ part: at + f.name, text });
  }
  // 병합에 가려진 칸의 숫자 (글은 위에서 이미 읽었다)
  const book = await bookOf(zip);
  for (const s of book?.sheets ?? []) {
    const text = (s.covered ?? []).filter((x) => x.number).map((x) => x.text).join('\t\n');
    if (text) out.push({ part: at + s.part, text });
  }
  return out;
}

async function bookOf(zip) {
  if (!zip.file('xl/workbook.xml')) return null;
  try { return await readBook(zip, { details: true }); } catch { return null; }
}

// ── 여러 값을 한 번에 찾기 ──

const lower = (s) => { const x = s.toLowerCase(); return x.length === s.length ? x : s.replace(/[A-Z]/g, (c) => c.toLowerCase()); };
/**
 * 값들 → (글) → [{ value, at }]. 앞뒤로 숫자·글자가 이어지는 것(더 긴 번호·주소의 일부)은 빼고, 긴 값부터. 영문 대소문자는 가리지 않는다.
 * loose: 앞뒤를 보지 않는다 (이진 파일은 글 바로 앞에 글자 수가 숫자·글자로 붙어 보일 수 있다)
 */
export function makeFinder(values, { loose = false } = {}) {
  const known = new Map(); // 값 → 앞뒤 조건
  const lengths = new Map(); // 앞 세 글자 → 그렇게 시작하는 값들의 길이 (긴 것부터)
  for (const value of values) {
    const v = lower(value); const word = /[a-z]/.test(v); const key = v.slice(0, 3);
    if (known.has(v)) continue;
    known.set(v, loose ? { value } : { value, before: /^\d/.test(v) && !word ? /\d/ : /^\w/.test(v) ? /[\w.+-]/ : null, after: word ? /\w/ : /\d/ });
    lengths.set(key, [...new Set([...(lengths.get(key) ?? []), v.length])].sort((a, b) => b - a));
  }
  return (text) => {
    const t = lower(text); const hits = [];
    for (let i = 0; i + 3 <= t.length; i++) {
      for (const n of lengths.get(t.substr(i, 3)) ?? []) {
        const x = i + n <= t.length && known.get(t.substr(i, n));
        if (!x || (x.before && i > 0 && x.before.test(t[i - 1])) || (x.after && i + n < t.length && x.after.test(t[i + n]))) continue;
        hits.push({ value: x.value, at: i }); i += n - 1;
        break;
      }
    }
    return hits;
  };
}

// ── 가리기 ──

/**
 * 꾸러미의 모든 부품에서 값을 가려 output에 쓴다. pairs: [[값, 가린 글]], preview: hwpx 미리 보기에 넣을 글
 * → { counts: Map(값 → 바꾼 수), formulas: 가린 글로 바꾼 수식 칸 수, unknown: 저장된 결과가 없어 확인하지 못한 수식 칸 수 }
 */
export async function maskPackage(path, pairs, output, { preview = '' } = {}) {
  const zip = await loadZip(path);
  const job = { masked: new Map(pairs), find: makeFinder(pairs.map(([v]) => v)), counts: new Map(), phones: phoneDigits(pairs), formulas: 0, unknown: 0, preview };
  await maskZip(zip, job);
  // 한글 파일은 형식 이름을 압축하지 않은 첫 부품으로 둔다
  if (zip.file('mimetype')) zip.file('mimetype', await zip.file('mimetype').async('nodebuffer'), { compression: 'STORE' });
  await saveZip(zip, output);
  return { counts: job.counts, formulas: job.formulas, unknown: job.unknown };
}
// 숫자로 저장돼 앞자리 0이 없는 전화번호 (수식이 0을 채워 보인다) → 값
const phoneDigits = (pairs) => new Map(pairs.map(([v]) => [v.replace(/\D/g, ''), v]).filter(([d]) => /^0\d{8,10}$/.test(d)).map(([d, v]) => [d.slice(1), v]));
const count = (job, value, n = 1) => job.counts.set(value, (job.counts.get(value) ?? 0) + n);

function swap(text, job) {
  let out = ''; let pos = 0;
  for (const { value, at } of job.find(text)) {
    out += text.slice(pos, at) + job.masked.get(value);
    pos = at + value.length;
    count(job, value);
  }
  return out + text.slice(pos);
}

async function maskZip(zip, job) {
  let changed = await maskNumbers(zip, job);
  let recalc = changed;
  for (const f of files(zip)) {
    if (THUMBNAIL.test(f.name)) { await dropThumbnail(zip, f.name); changed = true; continue; } // 첫 쪽이 그림으로 찍혀 있다
    if (PREVIEW.test(f.name)) { zip.file(f.name, job.preview.slice(0, Math.max(40, (await f.async('string')).length))); changed = true; continue; }
    if (NESTED.test(f.name)) {
      const z = await open(f);
      if (z && await maskZip(z, job)) { zip.file(f.name, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })); changed = true; }
      continue;
    }
    const rels = /\.rels$/i.test(f.name);
    if (!rels && !XML_PART.test(f.name)) continue;
    const xml = await f.async('string');
    // 공유 문자열은 그것을 쓰는 칸 수로 센다
    const refs = f.name === 'xl/sharedStrings.xml' ? sharedRefs(await Promise.all(files(zip).filter((x) => /^xl\/worksheets\/[^/]+\.xml$/.test(x.name)).map((x) => x.async('string')))) : null;
    const r = rels ? { xml: maskRels(xml, job) } : maskXml(xml, job, f.name, refs ? (n) => refs.get(n) || 1 : undefined);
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
          const stop = h.at + h.value.length;
          if (stop <= at || h.at >= end) continue;
          next += joined.slice(pos, Math.max(pos, h.at)) + (h.at >= at ? job.masked.get(h.value) : '');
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
  const sheet = /^xl\/worksheets\//.test(part);
  let numbers = false; // 차트의 숫자 저장값(numCache) 안
  const out = xml.replace(TAG, (tag, close, name, attrs, _s, raw) => {
    const el = local(name);
    if (el === 'numCache' || el === 'numLit') numbers = !close;
    let head = tag.slice(0, tag.length - raw.length); let text = raw;
    if (attrs && worthIt(attrs)) {
      const next = attrs.replace(ATTR, (a, key, eq, q) => {
        const v = decodeXml(q.slice(1, -1)); const k = local(key);
        // 시트 이름에는 *를 쓸 수 없고 수식이 그 이름을 쓴다. 숫자뿐인 것은 글이 드는 속성일 때만
        if (!worthIt(v) || (el === 'sheet' && k === 'name') || k === 'sheet' || k === 'location' || (/^\d+$/.test(v) && (!TEXT_ATTR.has(k) || k === 'v' || k === 'val'))) return a;
        const n = swap(v, job);
        return n === v ? a : `${key}${eq}"${encodeXml(n)}"`;
      });
      if (next !== attrs) head = head.replace(attrs, () => next);
    }
    if (raw && worthIt(raw) && !(!close && SPLIT_TEXT.has(name)) && !(el === 'v' && (sheet || numbers) && /^\s*\d+\s*$/.test(raw))) {
      const v = decodeXml(raw);
      const n = !close && isFormula(name) ? v.replace(LITERAL, (q) => swap(q, job)) : swap(v, job);
      if (n !== v) { text = encodeText(n); if (isFormula(name)) formula = true; }
    }
    return head + text;
  });
  return { xml: out, recalc: formula || cells };
}

/**
 * 숫자로 저장돼 서식으로만 번호처럼 보이는 칸(01012345678, 900101-1234567)과 결과가 개인정보인 수식 칸은 가린 글로 바꾼다.
 * 수식을 두면 Excel이 다시 계산해 가린 번호가 다시 나온다 (=TEXT(A1,"000-0000-0000"), ="010-"&A2&"-"&B2)
 */
async function maskNumbers(zip, job) {
  let changed = false;
  for (const s of (await bookOf(zip))?.sheets ?? []) {
    const hits = new Set();
    // 앞자리 0만 없는 같은 번호도 (수식이 보고 있는 숫자)
    const phone = (x) => (/^\d{8,10}$/.test(x.text) ? job.phones.get(x.text) : undefined);
    for (const x of [...s.cells, ...(s.covered ?? [])]) {
      if (x.formula != null && x.result === undefined) job.unknown++;
      else if (x.text && worthIt(x.text) && (x.number || x.formula != null || x.arrayed) && (job.find(x.text).length || phone(x))) hits.add(`${x.r},${x.c}`);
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
        const x = shown.get(key); const same = job.find(x.text).length ? null : phone(x);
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

/** 값이 아직 든 부품 → Map(값 → [부품 이름]). 태그 안팎을 가리지 않고 날 글로 본다. OLE 개체 같은 이진 부품도 */
export async function findInPackage(path, values) {
  const found = new Map();
  await leftIn(await loadZip(path), makeFinder(values), found, '');
  return new Map([...found].map(([v, set]) => [v, [...set]]));
}

async function leftIn(zip, find, found, at) {
  for (const f of files(zip)) {
    const name = at + f.name;
    const look = (text) => { for (const { value } of find(text)) { if (!found.has(value)) found.set(value, new Set()); found.get(value).add(name); } };
    if (NESTED.test(f.name)) { const z = await open(f); if (z) await leftIn(z, find, found, `${name}/`); continue; }
    if (BINARY.test(f.name)) {
      const buf = await f.async('nodebuffer');
      look(buf.toString('latin1')); look(utf16Text(buf)); look(utf16Text(buf, 1));
    } else if (/\.rels$/i.test(f.name)) {
      const xml = decodeXml(await f.async('string'));
      look(xml); look(unescapeUrl(xml));
    } else if (XML_PART.test(f.name)) {
      const xml = await f.async('string');
      look(decodeXml(xml));
      for (const s of specsOf(xml)) for (const text of blockTexts(xml, s)) look(text);
      if (HWPX_SECTION.test(f.name)) look(hwpxLines(xml));
    } else if (PREVIEW.test(f.name)) {
      look(await f.async('string'));
    }
  }
}
