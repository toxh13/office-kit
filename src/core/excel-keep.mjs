// excel-keep.mjs — 파일 엔진(excel.mjs)이 exceljs가 버리거나 바꾸는 시트 내용을 원문 XML로 지키는 도구.
// exceljs에는 그 내용을 뺀 사본을 읽히고(stripForExceljs), 저장할 때 원문을 새 위치에 맞춰 다시 넣는다(restoreSheet).
//   그대로: 시트 속성·보기·암호, 쪽 설정·머리글, 쪽 나누기, 무시한 오류, 링크, 메모, 그림, 배경
import { basename, dirname } from 'node:path';

// ── XML ──────────────────────────────────────────────────

export const decodeXml = (s) => s.replace(/&(amp|lt|gt|quot|apos);|&#(\d+);|&#x([0-9a-f]+);/gi,
  (m, n, d, h) => ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[n] ?? String.fromCodePoint(d ? Number(d) : parseInt(h, 16))));
export const encodeXml = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const SINGLE = /<[\w:.-]+(?:\s+[^\s=<>/]+\s*=\s*(?:"[^"]*"|'[^']*'))+\s*\/?>/g;
/** 작은따옴표로 적은 속성(<c r='A1'>)을 큰따옴표로. 이 폴더의 정규식은 큰따옴표만 본다 */
export const evenQuotes = (xml) => (xml.includes("='") || /=\s+'/.test(xml) ? xml.replace(SINGLE, (tag) => (tag.includes("'") ? tag.replace(/"[^"]*"|\s*=\s*'([^']*)'/g, (m, v) => (v === undefined ? m : `="${v.replace(/"/g, '&quot;')}"`)) : tag)) : xml);
/** 저장된 결과를 믿을 수 없는 통합 문서: 계산하지 않는 프로그램(XlsxWriter 등)은 수식의 결과를 0으로 적고 열 때 다시 계산하라고 해 둔다. Excel이 저장했던 것은 calcId가 더 크다.
 * 171027은 exceljs가 늘 적는 번호이기도 하다: 0.2까지의 파일 엔진은 이 번호로 저장하면서 옛 결과 0·FALSE를 남겼다 (지금은 191029로 적는다) */
export function staleZeros(workbookXml) {
  const calc = /<(?:\w+:)?calcPr\b[^>]*>/.exec(workbookXml ?? '')?.[0] ?? '';
  return /\sfullCalcOnLoad="(?:1|true)"/.test(calc) && !(Number(attrOf(calc, 'calcId')) > 125000 && attrOf(calc, 'calcId') !== '171027');
}
/** <v>false</v>로 적은 참·거짓 칸을 0·1로 (exceljs는 1로 읽는다) */
export const plainBooleans = (xml) => (/>\s*(?:true|false)\s*<\//.test(xml) ? xml.replace(/(<(?:\w+:)?c\b[^>]*\st="b"[^>]*>(?:(?!<\/(?:\w+:)?c>)[\s\S])*?<(?:\w+:)?v\b[^>]*>)\s*(true|false)\s*</g, (_m, a, v) => `${a}${v === 'true' ? 1 : 0}<`) : xml);
/** 옛 결과를 비웠을 때의 안내 */
export const CLEARED_NOTE = '파일 엔진은 계산하지 않아 수식 칸에 저장돼 있던 옛 결과를 비웠습니다 — Excel에서 열 때 다시 계산됩니다';
/** 결과가 여러 칸에 놓이는 수식(배열·데이터 표)의 범위 글 | undefined. attrs: <f>의 속성 */
export const spillOf = (attrs) => (/\st="(?:array|dataTable)"/.test(attrs) ? /\sref="([^"]*)"/.exec(attrs)?.[1] : undefined);
export const attrOf = (tag, name) => { const m = new RegExp(`\\s${name}="([^"]*)"`).exec(tag); return m ? decodeXml(m[1]) : undefined; };
/** 태그의 속성 하나 바꾸기 (null이면 빼기, 없으면 넣기) */
export function setAttr(tag, name, value) {
  const re = new RegExp(`\\s${name}="[^"]*"`);
  if (value === null) return tag.replace(re, '');
  const put = ` ${name}="${encodeXml(value)}"`;
  return re.test(tag) ? tag.replace(re, () => put) : tag.replace(/\s*(\/?)>/, (_m, end) => `${put}${end}>`);
}
const resolvePart = (base, target) => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = dirname(base).split('/').filter((p) => p && p !== '.');
  for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
  return parts.join('/');
};
export const relsPath = (part) => `${dirname(part)}/_rels/${basename(part)}.rels`.replace(/^\.\//, '');
export async function relsOf(zip, part) {
  const f = zip.file(relsPath(part));
  if (!f) return [];
  const xml = await f.async('string');
  return [...xml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => ({
    id: attrOf(m[0], 'Id'), type: (attrOf(m[0], 'Type') ?? '').split('/').pop(), target: attrOf(m[0], 'Target') ?? '',
    external: attrOf(m[0], 'TargetMode') === 'External',
  })).map((r) => ({ ...r, part: r.external ? null : resolvePart(part, r.target) }));
}

// 워크시트 안 요소의 순서 (스키마). 어긋나면 Excel이 파일을 고친다
const ORDER = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios',
  'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks',
  'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
  'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];

/** 시트 XML → { root, items: [{ tag, xml }], ns } — sheetData는 한 덩어리, 나머지는 맨 위 요소마다 */
export function splitSheet(text) {
  const xml = text.includes('<!--') ? text.replace(/<!--[\s\S]*?-->/g, '') : text;
  const root = /<((?:\w+:)?)worksheet\b[^>]*>/.exec(xml);
  if (!root) return null;
  const items = [];
  const open = /\s*<([\w:]+)\b[^>]*?(\/?)>/y;
  let i = root.index + root[0].length;
  for (;;) {
    open.lastIndex = i;
    const m = open.exec(xml);
    if (!m) break;
    let end = open.lastIndex;
    if (!m[2]) {
      const close = `</${m[1]}>`;
      const at = xml.indexOf(close, end);
      if (at < 0) return null;
      end = at + close.length;
    }
    items.push({ tag: m[1].startsWith(root[1]) ? m[1].slice(root[1].length) : m[1], xml: xml.slice(i, end).trimStart() });
    i = end;
  }
  if (!xml.slice(i).trimStart().startsWith('</')) return null;
  return { before: xml.slice(0, root.index), root: root[0], ns: root[1], items };
}
export function joinSheet(s) {
  const rank = (t) => { const i = ORDER.indexOf(t); return i < 0 ? ORDER.length : i; };
  const sorted = s.items.map((x, i) => ({ ...x, i })).sort((a, b) => rank(a.tag) - rank(b.tag) || a.i - b.i);
  return `${s.before}${s.root}${sorted.map((x) => x.xml).join('')}</${s.ns}worksheet>`;
}
export const itemsOf = (s, tag) => (s?.items ?? []).filter((x) => x.tag === tag).map((x) => x.xml);
/** 요소 바꾸기 (빈 값이면 빼기) */
export function putItem(s, tag, xml) {
  s.items = s.items.filter((x) => x.tag !== tag);
  if (xml) s.items.push({ tag, xml });
}

// 원문 조각을 exceljs가 쓴 시트에 넣을 수 있게: 이름공간 접두사(x: 등)를 빼고, 편집 기록용 속성(xr:uid)은 뺀다
function plain(xml, ns) {
  const x = ns ? xml.replace(new RegExp(`<(/?)${ns}`, 'g'), '<$1') : xml;
  // 관계 번호의 접두사도 프로그램마다 다르다 → 새 시트가 쓰는 r:로
  return x.replace(/\sxr\d*:\w+="[^"]*"/g, '').replace(/\s\w+:id="/g, ' r:id="');
}

// ── exceljs에 읽힐 사본 ──────────────────────────────────

const STRIP = new Set(['sheetProtection', 'dataValidations', 'hyperlinks', 'rowBreaks', 'colBreaks', 'ignoredErrors', 'drawing', 'legacyDrawing', 'picture']);

/** 시트에서 우리가 따로 지키는 내용을 뺀다 (exceljs가 잘못 읽거나, 칸마다 풀어 느려지거나, 값까지 바꾸므로) */
export async function stripForExceljs(zip) {
  for (const part of Object.keys(zip.files).filter((x) => /^xl\/worksheets\/[^/]+\.xml$/.test(x))) {
    const s = splitSheet(await zip.file(part).async('string'));
    if (s?.items.some((x) => STRIP.has(x.tag))) {
      s.items = s.items.filter((x) => !STRIP.has(x.tag));
      zip.file(part, joinSheet(s));
    }
    const rp = relsPath(part);
    if (!zip.file(rp)) continue;
    const xml = await zip.file(rp).async('string');
    zip.file(rp, xml.replace(/<Relationship\b[^>]*?(?:\/>|>\s*<\/Relationship>)/g, (r) => ((attrOf(r, 'Type') ?? '').endsWith('/table') ? r : '')));
  }
  for (const f of Object.keys(zip.files)) if (/^xl\/(drawings|media)\/|^xl\/(comments\/)?comments?\d*\.xml$/.test(f)) zip.remove(f);
}

// ── 저장할 때 다시 넣기 ──────────────────────────────────

/** 원래 꾸러미의 부품을 (필요하면 고쳐서) 새 꾸러미로 옮기고 콘텐츠 형식을 맞춘다 */
export class PartCopier {
  constructor(from, to) { this.from = from; this.to = to; this.done = new Set(); }
  async types() {
    this.srcTypes ??= await this.from.file('[Content_Types].xml').async('string');
    return this.srcTypes;
  }
  async copy(part, text) {
    if (this.done.has(part)) return;
    this.done.add(part);
    this.to.file(part, text ?? await this.from.file(part).async('nodebuffer'));
    const src = await this.types();
    const ext = part.split('.').pop();
    const own = [...src.matchAll(/<Override\b[^>]*>/g)].map((m) => m[0]).find((t) => attrOf(t, 'PartName') === `/${part}`);
    const def = [...src.matchAll(/<Default\b[^>]*>/g)].map((m) => m[0]).find((t) => attrOf(t, 'Extension')?.toLowerCase() === ext.toLowerCase());
    let ct = await this.to.file('[Content_Types].xml').async('string');
    if (own) { if (!ct.includes(`PartName="/${part}"`)) ct = ct.replace('</Types>', () => `<Override PartName="/${encodeXml(part)}" ContentType="${encodeXml(attrOf(own, 'ContentType') ?? '')}"/></Types>`); }
    else if (def && !new RegExp(`Extension="${ext}"`, 'i').test(ct)) ct = ct.replace(/(<Types\b[^>]*>)/, (m) => `${m}<Default Extension="${ext}" ContentType="${encodeXml(attrOf(def, 'ContentType') ?? '')}"/>`);
    this.to.file('[Content_Types].xml', ct);
    // 그 부품이 쓰는 그림 등
    const rp = relsPath(part);
    if (!this.from.file(rp)) return;
    this.to.file(rp, await this.from.file(rp).async('string'));
    for (const r of await relsOf(this.from, part)) if (r.part && this.from.file(r.part)) await this.copy(r.part);
  }
}

// 메모(글 + 상자)를 새 위치로. 남은 메모가 없으면 null
function moveNotes(xml, vml, place) {
  let left = 0;
  const kept = new Map(); // 원래 'r,c' → 새 { row, col } | null
  const out = xml.replace(/<((?:\w+:)?)comment\b[^>]*?(?:\/>|>[\s\S]*?<\/\1comment>)/g, (whole) => {
    const tag = /^<[^>]*>/.exec(whole)[0];
    const at = place.cell(attrOf(tag, 'ref') ?? '', 'note');
    if (at?.from) kept.set(`${at.from.row - 1},${at.from.col - 1}`, at.to);
    if (!at?.to) return '';
    left++;
    return setAttr(tag, 'ref', at.ref) + whole.slice(tag.length);
  });
  if (!left) return null;
  // 접두사는 만든 프로그램마다 다르다 (Excel은 v:·x:, openpyxl은 ns0:·ns2: 등). 상자가 어긋나면 Excel이 열지 못한다
  const box = vml.replace(/<((?:\w+:)?shape)(?=[\s>])[^>]*>[\s\S]*?<\/\1>/g, (shape) => {
    const r = /<((?:\w+:)?Row)>\s*(\d+)\s*<\/\1>/.exec(shape); const c = /<((?:\w+:)?Column)>\s*(\d+)\s*<\/\1>/.exec(shape);
    if (!r || !c) return shape;
    const to = kept.get(`${r[2]},${c[2]}`);
    if (!to) return '';
    const dr = to.row - 1 - r[2]; const dc = to.col - 1 - c[2];
    return shape.replace(r[0], `<${r[1]}>${to.row - 1}</${r[1]}>`).replace(c[0], `<${c[1]}>${to.col - 1}</${c[1]}>`)
      .replace(/<((?:\w+:)?Anchor)>([^<]*)<\/\1>/, (_m, tag, a) => `<${tag}>${a.split(',').map((v, i) => { const n = Number(v); return i % 4 === 0 ? Math.max(0, n + dc) : i % 4 === 2 ? Math.max(0, n + dr) : n; }).join(', ')}</${tag}>`);
  });
  return { xml: out, vml: box };
}

// 그림 자리: 칸에 붙은 것(twoCell·oneCell)은 행·열을 따라가고 절대 위치는 그대로
function moveDrawing(xml, place) {
  return xml.replace(/<((?:\w+:)?)(twoCellAnchor|oneCellAnchor)\b[^>]*>[\s\S]*?<\/\1\2>/g, (whole, ns) => {
    const editAs = attrOf(/^<[^>]*>/.exec(whole)[0], 'editAs');
    if (editAs === 'absolute') return whole;
    const from = {}; // from이 움직인 만큼 (크기를 바꾸지 않는 그림은 to도 그만큼)
    return whole.replace(new RegExp(`<${ns}(from|to)>([\\s\\S]*?)</${ns}\\1>`, 'g'), (_m, end, inner) => {
      let x = inner;
      for (const axis of ['col', 'row']) {
        x = x.replace(new RegExp(`<${ns}${axis}>\\s*(\\d+)\\s*</${ns}${axis}>(\\s*<${ns}${axis}Off>)[^<]*`), (m, n, off) => {
          const cur = Number(n);
          const at = end === 'to' && editAs === 'oneCell' ? { n: cur + (from[axis] ?? 0) } : place.anchor(axis, cur);
          if (end === 'from') from[axis] = at.n - cur;
          return at.gone ? `<${ns}${axis}>${at.n}</${ns}${axis}>${off}0` : m.replace(/>\s*\d+\s*</, `>${at.n}<`);
        });
      }
      return `<${ns}${end}>${x}</${ns}${end}>`;
    });
  });
}

function moveBreaks(xml, axis, place) {
  const seen = new Set();
  const brks = [];
  for (const [tag] of xml.matchAll(/<(?:\w+:)?brk\b[^>]*>/g)) {
    const id = place.brk(axis, Number(attrOf(tag, 'id')));
    if (!id || seen.has(id)) continue;
    seen.add(id);
    brks.push(setAttr(tag, 'id', id));
  }
  if (!brks.length) return '';
  const name = axis === 'row' ? 'rowBreaks' : 'colBreaks';
  return `<${name} count="${brks.length}" manualBreakCount="${brks.filter((b) => /\sman="(1|true)"/.test(b)).length}">${brks.join('')}</${name}>`;
}

// 원문 그대로 쓰는 요소 (작업이 바꾸지 않는 것). 원문에 없으면 exceljs가 붙인 것도 뺀다
const VERBATIM = ['sheetFormatPr', 'sheetProtection', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter'];
// 시트 보기에서 exceljs가 버리는 속성 (틀 고정을 바꾼 시트에 되살린다)
const VIEW_ATTRS = ['showZeros', 'showFormulas', 'defaultGridColor', 'colorId', 'showOutlineSymbols', 'showWhiteSpace', 'rightToLeft', 'zoomScaleSheetLayoutView', 'zoomScalePageLayoutView'];

/**
 * 시트 하나 되살리기. orig: 원문 조각(splitSheet), out: exceljs가 쓴 조각, origPart/outPart: 부품 이름,
 * place: 작업 뒤 새 위치({ cell, sqref, anchor, brk }), keep: { views(틀 고정을 안 바꿈), filtered(필터 조건이 남음), selected }
 */
export async function restoreSheet({ orig, out, origPart, outPart, place, copier, keep }) {
  const ns = orig.ns;
  const first = (tag) => { const x = itemsOf(orig, tag)[0]; return x === undefined ? '' : plain(x, ns); };
  const rels = await relsOf(copier.from, origPart);
  const added = [];
  const link = (rel) => {
    const target = rel.external ? rel.target : `../${rel.part.replace(/^xl\//, '')}`;
    let hit = added.find((a) => a.type === rel.type && a.target === target);
    if (!hit) { hit = { id: `rIdOk${added.length + 1}`, type: rel.type, target, external: rel.external }; added.push(hit); }
    return hit.id;
  };
  const relBy = (id) => rels.find((r) => r.id === id);

  for (const tag of VERBATIM) putItem(out, tag, first(tag).replace(/^<pageSetup\b[^>]*>/, (t) => setAttr(t, 'r:id', null))
    .replace(/^<sheetFormatPr\b[^>]*>/, (t) => (attrOf(t, 'defaultRowHeight') === undefined ? setAttr(t, 'defaultRowHeight', '15') : t))); // 없으면 Excel이 열지 못한다
  let pr = first('sheetPr');
  if (pr && !keep.filtered) pr = pr.replace(/^<sheetPr\b[^>]*>/, (t) => setAttr(t, 'filterMode', null));
  putItem(out, 'sheetPr', pr);

  const views = first('sheetViews');
  if (views) {
    const select = (t) => setAttr(t, 'tabSelected', keep.selected ? '1' : null);
    if (keep.views) putItem(out, 'sheetViews', views.replace(/<sheetView\b[^>]*>/, select));
    else {
      const old = /<sheetView\b[^>]*>/.exec(views)?.[0] ?? '';
      const now = itemsOf(out, 'sheetViews')[0];
      if (now) putItem(out, 'sheetViews', now.replace(/<sheetView\b[^>]*>/, (t) => VIEW_ATTRS.reduce((x, a) => (attrOf(old, a) !== undefined && attrOf(x, a) === undefined ? setAttr(x, a, attrOf(old, a)) : x), t)));
    }
  }

  putItem(out, 'rowBreaks', moveBreaks(first('rowBreaks'), 'row', place));
  putItem(out, 'colBreaks', moveBreaks(first('colBreaks'), 'col', place));
  const ignored = [...first('ignoredErrors').matchAll(/<ignoredError\b[^>]*>/g)].map(([t]) => { const q = place.sqref(attrOf(t, 'sqref') ?? ''); return q ? setAttr(t, 'sqref', q) : ''; }).join('');
  putItem(out, 'ignoredErrors', ignored && `<ignoredErrors>${ignored}</ignoredErrors>`);

  const links = [...first('hyperlinks').matchAll(/<hyperlink\b[^>]*>/g)].map(([t]) => {
    const ref = place.cell(attrOf(t, 'ref') ?? '', 'link')?.ref;
    const rel = relBy(attrOf(t, 'r:id'));
    if (!ref || (attrOf(t, 'r:id') && !rel)) return '';
    const tag = setAttr(t.replace(/\s*\/?>$/, '/>'), 'ref', ref);
    return rel ? setAttr(tag, 'r:id', link(rel)) : tag;
  }).join('');
  putItem(out, 'hyperlinks', links && `<hyperlinks>${links}</hyperlinks>`);

  const text = async (rel) => (rel?.part && copier.from.file(rel.part) ? copier.from.file(rel.part).async('string') : '');
  const relEl = (tag, rel) => putItem(out, tag, `<${tag} r:id="${link(rel)}"/>`);
  const drawing = relBy(attrOf(first('drawing'), 'r:id'));
  if (drawing?.part && copier.from.file(drawing.part)) { await copier.copy(drawing.part, moveDrawing(await text(drawing), place)); relEl('drawing', drawing); }
  const picture = relBy(attrOf(first('picture'), 'r:id'));
  if (picture?.part && copier.from.file(picture.part)) { await copier.copy(picture.part); relEl('picture', picture); }
  const comments = rels.find((r) => r.type === 'comments'); const legacy = relBy(attrOf(first('legacyDrawing'), 'r:id'));
  if (comments && legacy) {
    const moved = moveNotes(await text(comments), await text(legacy), place);
    if (moved) {
      await copier.copy(comments.part, moved.xml); link(comments);
      await copier.copy(legacy.part, moved.vml); relEl('legacyDrawing', legacy);
    }
  }

  // 원문 조각이 쓰는 이름공간 (확장 요소 등)
  const body = out.items.filter((x) => x.tag !== 'sheetData').map((x) => x.xml).join('');
  for (const [decl, prefix] of orig.root.matchAll(/\sxmlns:(\w+)="[^"]*"/g)) {
    if (!out.root.includes(`xmlns:${prefix}=`) && new RegExp(`[<\\s/]${prefix}:`).test(body)) out.root = out.root.replace(/>$/, () => `${decl}>`);
  }

  if (added.length) {
    const rp = relsPath(outPart);
    const base = copier.to.file(rp) ? await copier.to.file(rp).async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    const xml = added.map((a) => `<Relationship Id="${a.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${a.type}" Target="${encodeXml(a.target)}"${a.external ? ' TargetMode="External"' : ''}/>`).join('');
    copier.to.file(rp, /<Relationships\b[^>]*\/>/.test(base) ? base.replace(/(<Relationships\b[^>]*?)\s*\/>/, (_m, o) => `${o}>${xml}</Relationships>`) : base.replace('</Relationships>', () => `${xml}</Relationships>`));
  }
}
