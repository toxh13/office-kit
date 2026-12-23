// pdftools.mjs — PDF 합치기 · 쪽 뽑기 · 쪽 지우기 · 돌리기 (pdf-lib, MIT — 인터넷·프로그램 없이).
//   원본은 바꾸지 않고 output에 새로 쓴다. 쪽 번호는 1부터, "1-3,5,8-" 같은 꼴 ("8-"은 8쪽부터 끝까지).
//   쪽 지우기는 그 문서에서 쪽만 빼므로 입력 칸·책갈피·제목이 남는다. 뽑기도 나머지 쪽을 빼는 방식이고(고르지 않은 쪽의 글이 링크·입력 칸을 타고 남지 않게)
//   입력 칸·제목만 남긴다. 합치기는 새 문서로 옮긴다. 빠지는 것은 notes로 알린다.
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { PDFArray, PDFDict, PDFDocument, PDFInvalidObject, PDFName, PDFNull, PDFNumber, PDFPageTree, PDFRef, PDFStream, degrees as deg } from 'pdf-lib';
import { writeFileAtomic } from './atomic.mjs';

const MAX_INPUTS = 200;

function pdfError(path, e) {
  const msg = String(e?.message ?? e);
  if (e?.name === 'EncryptedPDFError' || /encrypt/i.test(msg)) return new Error(`암호가 걸린 PDF는 다룰 수 없습니다: ${path}`);
  if (/No PDF header|Failed to parse|Expected/i.test(msg)) return new Error(`PDF 파일이 아니거나 손상됐습니다: ${path}`);
  return new Error(`PDF를 읽지 못했습니다 (${path}): ${msg}`);
}

async function load(path) {
  let bytes;
  try { bytes = readFileSync(path); } catch { throw new Error(`파일을 찾을 수 없습니다: ${path}`); }
  try { return await PDFDocument.load(bytes, { updateMetadata: false }); } catch (e) { throw pdfError(path, e); }
}

async function save(doc, output, notes = []) {
  const bytes = await doc.save({ useObjectStreams: true });
  writeFileAtomic(output, bytes);
  return { output, pages: doc.getPageCount(), bytes: bytes.length, notes };
}

/**
 * 쪽 지정 → 0부터 센 쪽 번호 배열 (적은 순서 그대로, 같은 쪽 여러 번 가능). spec 비면 모든 쪽
 * "1-3,5" / "2" / "7-" / "-3"(1~3) / "all"
 */
export function parsePages(spec, total) {
  const s = String(spec ?? '').replace(/\s+/g, '').replace(/쪽/g, '');
  if (!s || /^(all|전체|모두)$/i.test(s)) return Array.from({ length: total }, (_, i) => i);
  const out = [];
  for (const part of s.split(',')) {
    if (!part) continue;
    const m = /^(\d*)-(\d*)$/.exec(part) ?? /^(\d+)$/.exec(part);
    if (!m) throw new Error(`쪽 번호를 알아볼 수 없습니다: "${part}" (예: 1-3,5,8-)`);
    const range = m.length === 3;
    const a = range ? (m[1] ? Number(m[1]) : 1) : Number(m[1]);
    const b = range ? (m[2] ? Number(m[2]) : total) : a;
    if (a < 1 || b < 1 || a > total || b > total) throw new Error(`쪽 번호가 범위를 벗어났습니다: "${part}" (1~${total}쪽)`);
    const step = a <= b ? 1 : -1;
    for (let p = a; step > 0 ? p <= b : p >= b; p += step) out.push(p - 1);
  }
  if (!out.length) throw new Error('쪽을 하나 이상 골라 주세요');
  return out;
}

const sameAsInput = (output, inputs) => inputs.some((p) => resolve(p).toLowerCase() === resolve(output).toLowerCase());
function checkOutput(output, inputs) {
  if (!output || !/\.pdf$/i.test(output)) throw new Error('결과는 .pdf 파일로 저장합니다');
  if (sameAsInput(output, inputs)) throw new Error('원본과 다른 이름으로 저장하세요 (원본은 그대로 둡니다)');
}

const N = (s) => PDFName.of(s);
const dictOf = (d, key) => { const v = d?.lookup(N(key)); return v instanceof PDFDict ? v : null; };
const arrayOf = (d, key) => { const v = d?.lookup(N(key)); return v instanceof PDFArray ? v : null; };

const titleOf = (doc) => { try { return doc.getTitle(); } catch { return undefined; } }; // 깨진 제목
/** 결과에 따라오지 않는 것 → 알릴 글 */
function lostNotes(sources, { form = true } = {}) {
  const has = (test) => sources.some((d) => test(d.catalog));
  return [
    form && has((c) => arrayOf(dictOf(c, 'AcroForm'), 'Fields')?.size()) && '원본의 입력 칸(양식)은 결과에서 채울 수 없습니다. 적혀 있던 값은 그대로 보입니다',
    has((c) => dictOf(c, 'Outlines')?.has(N('First'))) && '원본의 책갈피(목차)는 결과에 넣지 못했습니다',
    has((c) => dictOf(c, 'Names')?.has(N('EmbeddedFiles'))) && '원본의 첨부 파일은 결과에 넣지 못했습니다',
  ].filter(Boolean);
}

/** 이름표가 붙은 자리(named destination) → 자리 배열 */
function namedDests(catalog) {
  const map = new Map();
  const put = (key, v) => { const d = v instanceof PDFDict ? v.lookup(N('D')) : v; if (d instanceof PDFArray) map.set(key, d); };
  for (const [k, v] of dictOf(catalog, 'Dests')?.entries() ?? []) put(k.decodeText(), catalog.context.lookup(v));
  const seen = new Set();
  const walk = (node) => {
    if (!node || seen.has(node)) return;
    seen.add(node);
    const names = arrayOf(node, 'Names');
    for (let i = 0; names && i + 1 < names.size(); i += 2) put(names.lookup(i).decodeText?.(), names.lookup(i + 1));
    const kids = arrayOf(node, 'Kids');
    for (let i = 0; kids && i < kids.size(); i++) { const k = kids.lookup(i); if (k instanceof PDFDict) walk(k); }
  };
  walk(dictOf(dictOf(catalog, 'Names'), 'Dests'));
  return map;
}

/** 지운 쪽으로 가는 책갈피를 뺀다 (아래에 남는 책갈피가 있으면 자리만 지운다) */
function pruneOutline(catalog, gone) {
  const root = dictOf(catalog, 'Outlines');
  if (!root) return;
  const names = namedDests(catalog);
  const toGone = (item) => {
    let d = item.lookup(N('Dest')) ?? dictOf(item, 'A')?.lookup(N('D'));
    if (d && !(d instanceof PDFArray)) d = names.get(d.decodeText?.());
    return d instanceof PDFArray && d.size() > 0 && gone.has(d.get(0));
  };
  const seen = new Set();
  /** → [펼쳤을 때 보이는 책갈피 수, 남은 책갈피 수] */
  const walk = (parent) => {
    const kept = []; let shown = 0;
    for (let ref = parent.get(N('First')); ref instanceof PDFRef && !seen.has(ref);) {
      seen.add(ref);
      const item = catalog.context.lookup(ref);
      if (!(item instanceof PDFDict)) break;
      const next = item.get(N('Next'));
      const count = item.lookup(N('Count'));
      const open = count instanceof PDFNumber && count.asNumber() > 0;
      const [inside, left] = walk(item);
      if (!toGone(item) || left) {
        if (toGone(item)) { item.delete(N('Dest')); item.delete(N('A')); }
        if (left) item.set(N('Count'), PDFNumber.of(open ? inside : -inside)); else item.delete(N('Count'));
        kept.push([ref, item]);
        shown += 1 + (open ? inside : 0);
      }
      ref = next;
    }
    const link = (dict, key, ref) => (ref ? dict.set(N(key), ref) : dict.delete(N(key)));
    kept.forEach(([, item], i) => { link(item, 'Prev', kept[i - 1]?.[0]); link(item, 'Next', kept[i + 1]?.[0]); });
    link(parent, 'First', kept[0]?.[0]); link(parent, 'Last', kept.at(-1)?.[0]);
    return [shown, kept.length];
  };
  const [shown, left] = walk(root);
  if (left) root.set(N('Count'), PDFNumber.of(shown)); else catalog.delete(N('Outlines'));
}

/** 지운 쪽에 있던 입력 칸을 양식에서 뺀다. annots: 지운 쪽의 주석 ref, kept: 남는 쪽의 주석 ref (주면 여기 없는 칸은 모두 뺀다) */
function pruneForm(catalog, annots, kept) {
  const form = dictOf(catalog, 'AcroForm');
  if (!form) return;
  form.delete(N('XFA')); // 쪽 구성이 따로 든 옛 양식: 남기면 지운 쪽이 다시 보인다
  const seen = new Set();
  const prune = (owner, key) => {
    const list = arrayOf(owner, key);
    if (!list || seen.has(list)) return false;
    seen.add(list);
    for (let i = list.size() - 1; i >= 0; i--) {
      const ref = list.get(i); const field = list.lookup(i);
      const group = field instanceof PDFDict && arrayOf(field, 'Kids');
      if (annots.has(ref) || (group ? prune(field, 'Kids') : kept && !kept.has(ref))) { annots.add(ref); list.remove(i); }
    }
    return list.size() === 0;
  };
  prune(form, 'Fields');
  const order = arrayOf(form, 'CO');
  for (let i = (order?.size() ?? 0) - 1; i >= 0; i--) if (annots.has(order.get(i))) order.remove(i);
}

/** 지운 것을 가리키는 자리를 비우고, 더는 쓰이지 않는 것(지운 쪽의 글·그림)을 파일에서 없앤다 */
function sweep(doc, gone) {
  const { context } = doc;
  const used = new Set();
  const stack = Object.values(context.trailerInfo).filter(Boolean);
  const swap = (v, clear) => { if (v instanceof PDFRef && gone.has(v)) clear(); else stack.push(v); };
  while (stack.length) {
    const v = stack.pop();
    if (v instanceof PDFRef) {
      if (!used.has(v)) { used.add(v); stack.push(context.lookup(v)); }
    } else if (v instanceof PDFDict) {
      for (const [k, x] of v.entries()) swap(x, () => v.delete(k));
    } else if (v instanceof PDFArray) {
      for (let i = 0; i < v.size(); i++) swap(v.get(i), () => v.set(i, PDFNull));
    } else if (v instanceof PDFStream) stack.push(v.dict);
    else if (v instanceof PDFInvalidObject) { // 읽지 못한 것: 그 안에 적힌 번호는 쓰이는 것으로 본다
      const raw = new Uint8Array(v.sizeInBytes()); v.copyBytesInto(raw, 0);
      for (const m of Buffer.from(raw).toString('latin1').matchAll(/(\d+)\s+(\d+)\s+R\b/g)) stack.push(PDFRef.of(Number(m[1]), Number(m[2])));
    }
  }
  for (const [ref] of context.enumerateIndirectObjects()) if (!used.has(ref)) context.delete(ref);
}

/** 합치기: inputs 순서대로 → { output, pages, bytes, notes } */
export async function mergePdfs(inputs, output) {
  inputs = [].concat(inputs ?? []).map((p) => resolve(p));
  if (inputs.length < 2) throw new Error('합칠 PDF를 둘 이상 골라 주세요');
  if (inputs.length > MAX_INPUTS) throw new Error(`한 번에 ${MAX_INPUTS}개까지 합칠 수 있습니다`);
  output = resolve(output);
  checkOutput(output, inputs);
  const out = await PDFDocument.create();
  const sources = [];
  for (const p of inputs) {
    const src = await load(p);
    sources.push(src);
    for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
  }
  const title = titleOf(sources[0]);
  if (title) out.setTitle(title);
  return save(out, output, lostNotes(sources));
}

/** 쪽을 꼭 골라야 하는 작업: 비우면 모든 쪽으로 보지 않고 멈춘다 */
function pickPages(spec, total) {
  if (!String(spec ?? '').replace(/[\s,쪽]/g, '')) throw new Error('쪽을 하나 이상 골라 주세요');
  return parsePages(spec, total);
}

const annotsOf = (page) => (arrayOf(page.node, 'Annots')?.asArray() ?? []).filter((r) => r instanceof PDFRef);
const INHERITED = ['Resources', 'MediaBox', 'CropBox', 'Rotate'];
/** 뽑은 문서에 남길 문서 설정. 나머지(책갈피·첨부·스크립트·읽기 구조·속성)에는 고르지 않은 쪽의 글이 들 수 있다 */
const KEEP_CATALOG = new Set(['Type', 'Version', 'Pages', 'AcroForm', 'Lang', 'ViewerPreferences', 'OCProperties']);

/** 같은 쪽을 한 번 더: 내용은 함께 쓰고, 쪽과 주석만 따로 만든다 (입력 칸은 첫 쪽에만 이어지고 여기에는 보이기만 한다) */
function copyPage(context, page) {
  const node = page.node.clone(context); const ref = context.register(node);
  const list = arrayOf(page.node, 'Annots');
  if (list) {
    node.set(N('Annots'), context.obj(list.asArray().flatMap((a) => {
      const was = context.lookup(a);
      if (!(was instanceof PDFDict)) return [];
      const d = was.clone(context);
      for (const k of ['Parent', 'Popup', 'IRT', 'T']) d.delete(N(k));
      d.set(N('P'), ref);
      return [context.register(d)];
    })));
  }
  return ref;
}

/** 쪽 뽑기 (나누기): 고른 쪽만, 적은 순서대로 */
export async function extractPages(input, spec, output) {
  input = resolve(input); output = resolve(output);
  checkOutput(output, [input]);
  const doc = await load(input); const { catalog, context } = doc;
  const idx = pickPages(spec, doc.getPageCount());
  const notes = lostNotes([doc], { form: false }); const title = titleOf(doc);
  const pages = doc.getPages(); const keep = new Set(idx); const rest = pages.filter((_p, i) => !keep.has(i));
  const gone = new Set(rest.map((p) => p.ref)); const annots = new Set(rest.flatMap(annotsOf));
  pruneForm(catalog, annots, new Set([...keep].flatMap((i) => annotsOf(pages[i]))));
  for (const [k] of catalog.entries()) if (!KEEP_CATALOG.has(k.decodeText())) catalog.delete(k);
  context.trailerInfo.Info = undefined;
  if (title) doc.setTitle(title);

  // 쪽 묶음을 새로 짠다. 위 묶음에서 물려받던 크기·방향 등은 쪽에 적어 둔다
  const tree = context.nextRef(); const used = new Set();
  for (const i of keep) {
    const { node } = pages[i];
    for (const k of INHERITED) { const v = node.getInheritableAttribute(N(k)); if (v && !node.has(N(k))) node.set(N(k), v); }
    node.delete(N('B')); node.delete(N('StructParents')); // 이어 읽기·읽기 구조는 문서 설정과 함께 빠졌다
  }
  const kids = idx.map((i) => { if (used.has(i)) return copyPage(context, pages[i]); used.add(i); return pages[i].ref; });
  for (const ref of kids) context.lookup(ref).set(N('Parent'), tree);
  context.assign(tree, PDFPageTree.withContext(context));
  const root = context.lookup(tree);
  root.set(N('Kids'), context.obj(kids)); root.set(N('Count'), PDFNumber.of(kids.length));
  catalog.set(N('Pages'), tree);
  sweep(doc, new Set([...gone, ...annots]));
  return { ...await save(doc, output, notes), pages: kids.length };
}

/** 쪽 지우기: 고른 쪽을 뺀 나머지 */
export async function deletePages(input, spec, output) {
  input = resolve(input); output = resolve(output);
  checkOutput(output, [input]);
  const src = await load(input);
  const total = src.getPageCount();
  const drop = new Set(pickPages(spec, total));
  if (drop.size >= total) throw new Error('모든 쪽을 지울 수는 없습니다');
  const pages = src.getPages();
  const gone = new Set([...drop].map((i) => pages[i].ref));
  const annots = new Set([...drop].flatMap((i) => annotsOf(pages[i])));
  pruneOutline(src.catalog, gone);
  pruneForm(src.catalog, annots);
  for (const i of [...drop].sort((a, b) => b - a)) src.removePage(i);
  // 쪽 차례로 적힌 것(쪽 이름표·읽기 구조)은 어긋나고, 읽기 구조에는 지운 쪽의 글이 남을 수 있어 뺀다
  for (const key of ['PageLabels', 'StructTreeRoot', 'MarkInfo', 'Threads']) src.catalog.delete(N(key));
  sweep(src, new Set([...gone, ...annots]));
  return save(src, output);
}

/** 돌리기: 고른 쪽(비면 모든 쪽)을 90·180·270도 (시계 방향) */
export async function rotatePages(input, degrees, spec, output) {
  input = resolve(input); output = resolve(output);
  checkOutput(output, [input]);
  const d = Number(degrees);
  if (![90, 180, 270, -90].includes(d)) throw new Error('90, 180, 270도만 돌릴 수 있습니다');
  const doc = await load(input);
  const idx = new Set(parsePages(spec, doc.getPageCount()));
  doc.getPages().forEach((page, i) => {
    if (!idx.has(i)) return;
    page.setRotation(deg((((page.getRotation().angle + d) % 360) + 360) % 360));
  });
  return save(doc, output);
}

/** 쪽 수 */
export async function pdfPageCount(path) {
  return (await load(resolve(path))).getPageCount();
}
