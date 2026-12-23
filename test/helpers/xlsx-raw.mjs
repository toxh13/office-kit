// xlsx-raw.mjs — 시험용: 손으로 쓴 XML로 xlsx 만들기 (exceljs가 만들지 못하는 내용을 넣을 때), 꾸러미 부품 읽기
import { readFileSync, writeFileSync } from 'node:fs';
import JSZip from 'jszip';

const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const NS = `xmlns="${MAIN}" xmlns:r="${REL}"`;
export const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64');

// 칸 서식 번호: 0 일반, 1 날짜, 2 주민번호 모양(000000-0000000), 3 날짜·시각, 4 큰 금액, 5 앞의 0(00000000000)
export const styles = ({ xf = '', dxfs = '' } = {}) => `<styleSheet ${NS}><numFmts count="2"><numFmt numFmtId="164" formatCode="000000\\-0000000"/><numFmt numFmtId="165" formatCode="00000000000"/></numFmts>`
  + '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
  + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
  + `<cellXfs>${[0, 14, 164, 22, 3, 165].map((n) => `<xf numFmtId="${n}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('')}${xf}</cellXfs>${dxfs}</styleSheet>`;

/**
 * 시트: { name, data(행 XML), before, after(sheetData 앞·뒤 XML), tables: [표 XML], rels: [[종류, 대상, 바깥?]] (rId1부터), state }
 * 그 밖: names(이름 정의 XML), wb(통합 문서 속성 등 sheets 앞), wbAfter(sheets 뒤), styles, types(콘텐츠 형식 XML), parts: { 경로: 내용 }
 */
export async function makeXlsx(file, sheets, { names = '', wb = '', wbAfter = '', styles: st = styles(), types = '', parts = {}, wbRels = '' } = {}) {
  const z = new JSZip();
  let ct = ''; let rels = ''; let list = ''; let tn = 0;
  const relXml = (x) => `${H}<Relationships xmlns="${PKG}/relationships">${x}</Relationships>`;
  sheets.forEach((s, i) => {
    const n = i + 1;
    ct += `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="${SML}worksheet+xml"/>`;
    rels += `<Relationship Id="rId${n}" Type="${REL}/worksheet" Target="worksheets/sheet${n}.xml"/>`;
    list += `<sheet name="${s.name}" sheetId="${n}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${n}"/>`;
    let sr = (s.rels ?? []).map(([type, target, external], k) => `<Relationship Id="rId${k + 1}" Type="${REL}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`).join('');
    let tp = '';
    for (const t of s.tables ?? []) {
      tn++;
      z.file(`xl/tables/table${tn}.xml`, H + t);
      ct += `<Override PartName="/xl/tables/table${tn}.xml" ContentType="${SML}table+xml"/>`;
      sr += `<Relationship Id="rT${tn}" Type="${REL}/table" Target="../tables/table${tn}.xml"/>`;
      tp += `<tablePart r:id="rT${tn}"/>`;
    }
    if (sr) z.file(`xl/worksheets/_rels/sheet${n}.xml.rels`, relXml(sr));
    z.file(`xl/worksheets/sheet${n}.xml`, `${H}<worksheet ${NS}>${s.before ?? ''}<sheetData>${s.data ?? ''}</sheetData>${s.after ?? ''}${tp ? `<tableParts count="${s.tables.length}">${tp}</tableParts>` : ''}</worksheet>`);
  });
  z.file('[Content_Types].xml', `${H}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
    + '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
    + `<Override PartName="/xl/workbook.xml" ContentType="${SML}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${SML}styles+xml"/>${ct}${types}</Types>`);
  z.file('_rels/.rels', relXml(`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`));
  z.file('xl/workbook.xml', `${H}<workbook ${NS}>${wb}<sheets>${list}</sheets>${names ? `<definedNames>${names}</definedNames>` : ''}${wbAfter}</workbook>`);
  z.file('xl/_rels/workbook.xml.rels', relXml(`${rels}<Relationship Id="rId900" Type="${REL}/styles" Target="styles.xml"/>${wbRels}`));
  z.file('xl/styles.xml', H + st);
  for (const [name, x] of Object.entries(parts)) z.file(name, x);
  writeFileSync(file, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  return file;
}

export const str = (r, t, s) => `<c r="${r}"${s ? ` s="${s}"` : ''} t="inlineStr"><is><t xml:space="preserve">${t}</t></is></c>`;
export const num = (r, v, s) => `<c r="${r}"${s ? ` s="${s}"` : ''}><v>${v}</v></c>`;
export const fml = (r, f, v = 1, attrs = '') => `<c r="${r}"><f${attrs}>${f}</f><v>${v}</v></c>`;
export const row = (r, ...c) => `<row r="${r}">${c.join('')}</row>`;
export const STYLE_INFO = '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>';
export const table = (id, name, ref, cols, { style = STYLE_INFO, filter = '' } = {}) => `<table xmlns="${MAIN}" id="${id}" name="${name}" displayName="${name}" ref="${ref}" totalsRowShown="0">`
  + `<autoFilter ref="${ref}"${filter ? `>${filter}</autoFilter>` : '/>'}<tableColumns count="${cols.length}">${cols.map((c, i) => `<tableColumn id="${i + 1}" name="${c}"/>`).join('')}</tableColumns>${style}</table>`;

/** 꾸러미 부품 글 (없으면 undefined). name을 빼면 부품 이름 목록 */
export async function zipPart(file, name) {
  const z = await JSZip.loadAsync(readFileSync(file));
  if (!name) return Object.keys(z.files).filter((n) => !z.files[n].dir);
  return z.file(name)?.async('string');
}

/** Excel이 열기를 거부하거나 고치게 만드는 짜임새 문제 → 목록 (없으면 []): 없는 부품을 가리키는 참조, 행 높이 없는 sheetFormatPr, 머리글뿐인 표, 칸과 어긋난 메모 상자 */
export async function bookProblems(file) {
  const z = await JSZip.loadAsync(readFileSync(file));
  const bad = [];
  const read = (n) => z.file(n)?.async('string');
  const get = (tag, a) => new RegExp(`\\s${a}="([^"]*)"`).exec(tag)?.[1];
  for (const [tag] of (await read('[Content_Types].xml')).matchAll(/<Override\b[^>]*>/g)) if (!z.file(get(tag, 'PartName').slice(1))) bad.push(`콘텐츠 형식: 없는 부품 ${get(tag, 'PartName')}`);
  const targets = new Map();
  for (const n of Object.keys(z.files).filter((x) => x.endsWith('.rels'))) {
    const base = n.replace(/_rels\/([^/]*)\.rels$/, '$1');
    const ids = new Map(); targets.set(base, ids);
    for (const [tag] of (await read(n)).matchAll(/<Relationship\b[^>]*>/g)) {
      ids.set(get(tag, 'Id'), get(tag, 'Target'));
      if (get(tag, 'TargetMode') === 'External') continue;
      const part = decodeURI(new URL(get(tag, 'Target'), `zip:///${base}`).pathname).slice(1);
      ids.set(get(tag, 'Id'), part);
      if (!z.file(part)) bad.push(`${n}: 없는 부품 ${part}`);
    }
  }
  for (const n of Object.keys(z.files).filter((x) => /^xl\/(?:workbook|worksheets\/[^/]+)\.xml$/.test(x))) {
    const xml = await read(n);
    for (const [, id] of xml.matchAll(/\sr:id="([^"]*)"/g)) if (!targets.get(n)?.has(id)) bad.push(`${n}: 없는 관계 ${id}`);
    const fmt = /<(?:\w+:)?sheetFormatPr\b[^>]*>/.exec(xml)?.[0];
    if (fmt && !get(fmt, 'defaultRowHeight')) bad.push(`${n}: 행 높이 없는 sheetFormatPr`);
    const rels = [...(targets.get(n)?.values() ?? [])];
    const notes = await read(rels.find((x) => /comments?\d*\.xml$/.test(x)) ?? '-'); const vml = await read(rels.find((x) => /\.vml$/.test(x)) ?? '-');
    if (notes && vml) {
      const refs = [...notes.matchAll(/<(?:\w+:)?comment\b[^>]*\sref="([^"]*)"/g)].map((m) => m[1]).sort();
      const boxes = [...vml.matchAll(/<(?:\w+:)?Row>\s*(\d+)[\s\S]*?<(?:\w+:)?Column>\s*(\d+)/g)].map((m) => `${String.fromCharCode(65 + Number(m[2]))}${Number(m[1]) + 1}`).sort();
      if (refs.join() !== boxes.join()) bad.push(`${n}: 메모 ${refs} ≠ 상자 ${boxes}`);
    }
  }
  for (const n of Object.keys(z.files).filter((x) => /^xl\/tables\/[^/]+\.xml$/.test(x))) {
    const tag = /<table\b[^>]*>/.exec(await read(n))[0];
    const [a, b = a] = get(tag, 'ref').split(':').map((x) => Number(x.replace(/\D/g, '')));
    const need = 1 + (get(tag, 'headerRowCount') === '0' ? 0 : 1) + Number(get(tag, 'totalsRowCount') ?? 0);
    if (b - a + 1 < need) bad.push(`${n}: 데이터 행 없는 표 ${get(tag, 'ref')}`);
  }
  // 계산 순서에 적힌 칸은 수식이 있어야 한다
  const chain = await read('xl/calcChain.xml');
  if (chain) {
    const ids = [...(await read('xl/workbook.xml')).matchAll(/<sheet\b[^>]*>/g)].map((m) => [get(m[0], 'sheetId'), targets.get('xl/workbook.xml').get(get(m[0], 'r:id'))]);
    let at = null;
    for (const [tag] of chain.matchAll(/<c\b[^>]*>/g)) {
      at = get(tag, 'i') ?? at;
      const xml = await read(ids.find(([id]) => id === at)?.[1] ?? '-') ?? '';
      if (!new RegExp(`<c r="${get(tag, 'r')}"[^>]*>\\s*<f`).test(xml)) bad.push(`calcChain: 수식 없는 칸 ${get(tag, 'r')}`);
    }
  }
  return bad;
}
