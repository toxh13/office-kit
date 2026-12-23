// 개인정보 가리기 자체 점검: 형식마다 같은 전화번호·주민등록번호를 떠올릴 수 있는 모든 곳에 하나씩 넣고 가린 뒤,
// 끝까지 풀어(제품의 확인과 따로) 숫자를 찾는다. 남은 것은 결과가 이름을 말한 곳(남은 자리나 열지 못한 개체)이어야 한다.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { deflateRawSync } from 'node:zlib';
import JSZip from 'jszip';
import { createDocument, Hwp } from '../src/core/index.mjs';
import { maskDocument } from '../src/core/pii.mjs';
import { readCfb } from '../src/core/cfb.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import * as X from './helpers/hwpx.mjs';
import { makeCfb, unpackAll } from './helpers/leaks.mjs';
import { makeDocx, para, run } from './helpers/ooxml.mjs';
import { bookProblems, fml, makeXlsx, num, PNG, row, str, table } from './helpers/xlsx-raw.mjs';

const tmp = tempDir();
const P = '010-1234-5678'; const R = '900101-1234567'; const PN = '1012345678'; const RN = '9001011234567'; const BOTH = `${P} / ${R}`;
const u16 = (s) => Buffer.from(s, 'utf16le');
const cp949 = Buffer.concat([Buffer.from([0xc0, 0xcc, 0xb8, 0xa7, 0x20]), Buffer.from(BOTH), Buffer.from([0x20, 0xb3, 0xa1])]); // '이름 … 끝'
const garbage = (s) => Buffer.concat([Buffer.from([1, 2, 3, 0, 0, 7, 0xff]), u16(s), Buffer.from([0, 0, 1])]);
const zipOf = async (parts) => { const z = new JSZip(); for (const [k, v] of Object.entries(parts)) z.file(k, v); return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }); };
const native = (name, data) => { const s = (t) => Buffer.from(`${t}\0`, 'latin1'); const n = (x) => { const b = Buffer.alloc(4); b.writeUInt32LE(x); return b; };
  const body = Buffer.concat([Buffer.from([2, 0]), s(name), s(`C:\\${name}`), Buffer.from([0, 0, 3, 0]), n(name.length + 1), s(name), n(data.length), data]); return Buffer.concat([n(body.length), body]); };

/** 어느 형식에나 넣는 '안에 든 파일' → { 이름: 바이트 } */
let inner;
async function innerFiles() {
  if (inner) return inner;
  const at = (n) => tmp.path(`in-${n}`); const read = (n) => readFileSync(at(n));
  await makeXlsx(at('a.xlsx'), [{ name: 'S', data: row(1, str('A1', BOTH), num('B1', PN, 5), num('C1', RN, 2), num('D1', RN)) }]);
  await makeDocx(at('a.docx'), para(run(`${BOTH} `), run('010-12'), run('34-5678')));
  await X.makeHwpx(at('a.hwpx'), { body: BOTH });
  const h = Hwp.create(); h.addParagraph(BOTH); h.save(at('a.hwp')); h.close();
  const xlsx = read('a.xlsx');
  inner = {
    'a.xlsx': xlsx, 'a.docx': read('a.docx'), 'a.hwpx': read('a.hwpx'), 'a.hwp': read('a.hwp'),
    'nest.docx': await zipOf({ '[Content_Types].xml': '<Types/>', 'word/document.xml': '<w:document/>', 'word/embeddings/in.docx': read('a.docx') }),
    'package.bin': makeCfb({ '\u0001CompObj': Buffer.from([1, 0, 0]), Package: xlsx }), 'native.bin': makeCfb({ '\u0001Ole10Native': native('a.txt', cp949) }),
    'native-xlsx.bin': makeCfb({ '\u0001Ole10Native': native('a.xlsx', xlsx) }), 'contents.bin': makeCfb({ CONTENTS: u16(BOTH) }), 'prefix.bin': Buffer.concat([(() => { const b = Buffer.alloc(4); b.writeUInt32LE(xlsx.length); return b; })(), xlsx]),
    'a.html': `<html><body>010-<b>1234</b>-5678 ${R} <a href="tel:01012345678">전화</a></body></html>`, 'a.rtf': `{\\rtf1 010-12{\\b 34}-5678\\par 900101\\_1234567}`,
    'a.mht': `MIME-Version: 1.0\r\nContent-Type: text/html\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n<p>010-12=\r\n34-5678 900101=2D1234567</p>`,
    'cp949.txt': cp949, 'utf16.txt': Buffer.concat([Buffer.from([0xff, 0xfe]), u16(BOTH)]), 'be.csv': Buffer.concat([Buffer.from([0xfe, 0xff]), u16(BOTH).swap16()]), 'a.json': JSON.stringify({ p: P, n: Number(PN), r: Number(RN) }),
    'a.xlsb': await zipOf({ 'xl/workbook.bin': Buffer.from([1, 2, 3]), 'xl/sharedStrings.bin': garbage(BOTH) }), 'a.pdf': Buffer.concat([Buffer.from('%PDF-1.4\n'), garbage(''), Buffer.from(BOTH)]),
    'unknown.bin': garbage(BOTH), 'unknown.dat': Buffer.concat([Buffer.from([0, 1, 2, 0xff]), Buffer.from(BOTH)]), 'odd.bin': Buffer.concat([Buffer.alloc(9), xlsx]),
    'old.xls': makeCfb({ Workbook: Buffer.concat([garbage(BOTH), (() => { const b = Buffer.alloc(16); b.writeDoubleLE(Number(PN)); b.writeDoubleLE(Number(RN), 8); return b; })()]) }), 'old.doc': makeCfb({ WordDocument: garbage(BOTH) }),
    'locked.xlsx': makeCfb({ EncryptionInfo: Buffer.from([4, 0, 4, 0]), EncryptedPackage: Buffer.from([9, 8, 7, 0, 1]) }), 'vba.bin': makeCfb({ 'VBA/Module1': garbage(P) }),
    'photo.png': Buffer.concat([PNG, Buffer.from(BOTH)]), 'photo.emf': Buffer.concat([Buffer.from([1, 0, 0, 0]), u16(BOTH)]),
  };
  return inner;
}
const xmlUtf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), u16(`<?xml version="1.0" encoding="UTF-16"?><a><b>${P}</b><c n="${RN}"/></a>`)]);
const xmlEuc = Buffer.concat([Buffer.from('<?xml version="1.0" encoding="EUC-KR"?><a>'), cp949, Buffer.from('</a>')]);

// ── 끝까지 풀어서 숫자 찾기 ──
const NUMS = [PN, RN];
function digitsIn(text) {
  text = text.normalize('NFKC');
  const plain = text.replace(/%([2-7][0-9a-f])/gi, (_m, h) => String.fromCharCode(parseInt(h, 16))).replace(/&#(x?)([0-9a-f]+);/gi, (_m, x, d) => String.fromCodePoint(parseInt(d, x ? 16 : 10) % 0x10ffff));
  const shapes = [plain, plain.replace(/<w:noBreakHyphen\/>/g, '-').replace(/<[^>]*>/g, ''), plain.replace(/=\r?\n/g, '').replace(/=2D/g, '-').replace(/\\_/g, '-').replace(/\{\\b |[{}]/g, '')].map((s) => s.replace(/[-.\s()\u00ad\u2010-\u2015]/g, ''));
  for (const s of [...shapes]) shapes.push(s.replace(/[^\d*]/g, (c) => (c === '\0' ? '' : c)));
  for (const m of text.matchAll(/\d\.\d+E\+?\d+/gi)) shapes.push(String(Number(m[0])));
  return NUMS.flatMap((n) => new Array(Math.max(...shapes.map((s) => s.split(n).length - 1))).fill(n)); // 나온 만큼
}
async function leaks(file) {
  const out = new Map();
  for (const { name, text } of await unpackAll(readFileSync(file))) for (const n of [...digitsIn(text), ...digitsIn(name)]) out.set(name, [...(out.get(name) ?? []), n]);
  return out;
}

/** 자리마다 파일을 만들어 가리고 확인한다. places: { 자리: 파일을 만드는 함수(경로) } → 이름을 말한 자리들 */
async function sweep(t, ext, base, places) {
  const names = Object.keys(places); const told = [];
  assert.ok(names.length >= 15);
  const src0 = tmp.path(`base.${ext}`); await base(src0); const count = (m) => [...m.values()].flat().length; const before = count(await leaks(src0));
  for (const [i, name] of names.entries()) {
    const src = tmp.path(`${ext}-${i}.${ext}`); const out = tmp.path(`${ext}-${i}-m.${ext}`);
    await places[name](src);
    const planted = await leaks(src);
    assert.ok(count(planted) > before || /암호/.test(name), `${name}: 심은 번호가 파일에 있어야 한다`);
    const r = await maskDocument(src, { output: out });
    assert.ok(r.replaced > 0, name);
    const named = [...r.remaining.map((x) => x.where.split(', ')).flat(), ...(r.uncheckedParts ?? [])];
    for (const [part, n] of await leaks(out)) {
      assert.ok(named.some((w) => part === w || part.startsWith(`${w}/`) || w.startsWith(`${part}/`)), `${name}: ${part}에 ${n}이 남았는데 결과가 말하지 않는다 (${named.join(', ')})`);
    }
    if (named.length) told.push(`${name} → ${named.join(', ')}`); 
  }
  t.diagnostic(`${ext}: ${names.length}곳 — ${names.join(' · ')}`);
  t.diagnostic(`${ext}: 결과가 이름을 말한 곳 ${told.length} — ${told.join(' | ')}`);
  return told;
}
/** 꾸러미의 부품을 더하거나(문자열·바이트) 고친다(함수) */
const withParts = (base, parts) => async (file) => {
  await base(file); const z = await JSZip.loadAsync(readFileSync(file));
  for (const [k, v] of Object.entries(parts)) z.file(k, typeof v === 'function' ? v(await z.file(k)?.async('string') ?? '') : v);
  writeFileSync(file, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
};
const embedded = async (base, dir) => Object.fromEntries(Object.entries(await innerFiles()).map(([n, b]) => [`안에 든 ${n}${/locked/.test(n) ? ' (암호)' : ''}`, withParts(base, { [`${dir}/${n}`]: b })]));
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (...list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([type, target], i) => `<Relationship Id="rX${i}" Type="${REL}/${type}" Target="${target}" TargetMode="External"/>`).join('')}</Relationships>`;
const chart = `<c:chartSpace xmlns:c="c" ${A}><c:title><a:p><a:r><a:t>010-1234</a:t></a:r><a:r><a:t>-5678</a:t></a:r></a:p></c:title><c:numCache><c:pt idx="0"><c:v>${PN}</c:v></c:pt><c:pt idx="1"><c:v>9.001011234567E12</c:v></c:pt></c:numCache><c:strCache><c:pt idx="0"><c:v>${BOTH}</c:v></c:pt></c:strCache></c:chartSpace>`;
const common = {
  '문서 속성': { 'docProps/core.xml': `<cp:coreProperties xmlns:cp="c" xmlns:dc="d"><dc:title>${P}</dc:title><dc:creator>${R}</dc:creator></cp:coreProperties>` },
  '사용자 속성 (숫자)': { 'docProps/custom.xml': `<Properties><property name="${P}"><vt:i8>${RN}</vt:i8></property><property name="n"><vt:r8>${PN}</vt:r8></property></Properties>` },
  '회사 이름': { 'docProps/app.xml': `<Properties><Company>${BOTH}</Company></Properties>` },
  'customXml': { 'customXml/item1.xml': `<a t="${P}"><b>${RN}</b></a>` }, 'customXml UTF-16': { 'customXml/item2.xml': xmlUtf16 }, 'customXml EUC-KR': { 'customXml/item3.xml': xmlEuc },
  'XML 설명과 CDATA': { 'customXml/item4.xml': `<a><!-- ${P} --><![CDATA[${R}]]></a>` }, 'XML 숫자 참조': { 'customXml/item5.xml': `<a>&#48;10-1234-5678 900101&#x2d;1234567</a>` },
};
const commonOf = (base) => Object.fromEntries(Object.entries(common).map(([k, parts]) => [k, withParts(base, parts)]));
const BODY = `전화 ${P} 번호 ${R}`;

test('docx', async (t) => {
  const make = (extra = '', opts = {}) => (file) => makeDocx(file, para(run(BODY)) + extra, opts); const base = make();
  const part = (name, xml) => withParts(base, { [name]: xml }); const wpart = (name, tag, xml) => part(`word/${name}.xml`, `<w:${tag} ${W}>${xml}</w:${tag}>`);
  await sweep(t, 'docx', base, {
    '본문 (나뉜 조각)': make(para(run('010-'), run('1234'), run('-5678'), run(' 9001'), run('01-1234567'))), '표': make(`<w:tbl><w:tr><w:tc>${para(run(BOTH))}</w:tc></w:tr></w:tbl>`),
    '글상자': make(`<w:p><w:r><w:pict><v:shape xmlns:v="v" alt="${P}"><v:textpath string="${R}"/><v:textbox><w:txbxContent>${para(run(BOTH))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`),
    '지운 글': make(`<w:p><w:del w:id="1" w:author="${P}"><w:r><w:delText>${R}</w:delText></w:r></w:del></w:p>`), '필드': make(`<w:p><w:r><w:instrText> HYPERLINK "tel:01012345678" \\o "900101%2D1234567" </w:instrText></w:r></w:p>`),
    '단순 필드': make(`<w:p><w:fldSimple w:instr="MERGEFIELD ${P}">${run(R)}</w:fldSimple></w:p>`), '줄바꿈 없는 하이픈': make('<w:p><w:r><w:t>010</w:t><w:noBreakHyphen/><w:t>1234</w:t><w:noBreakHyphen/><w:t>5678</w:t></w:r></w:p>'),
    '전각·점·빈칸': make(para(run('０１０－１２３４－５６７８ 010.1234.5678 010 1234 5678 9001011234567'))), '그림 설명': make(`<w:p><w:r><wp:docPr xmlns:wp="w" id="1" name="${P}" descr="${R}"/></w:r></w:p>`),
    '입력 칸': make(`<w:sdt><w:sdtPr><w:alias w:val="${P}"/><w:tag w:val="${R}"/><w:dropDownList><w:listItem w:displayText="${P}" w:value="${RN}"/></w:dropDownList></w:sdtPr><w:sdtContent>${para(run('x'))}</w:sdtContent></w:sdt>`),
    '수식': make(`<w:p><m:oMath xmlns:m="m"><m:r><m:t>${BOTH}</m:t></m:r></m:oMath></w:p>`), '머리글': wpart('header1', 'hdr', para(run(BOTH))), '바닥글': wpart('footer1', 'ftr', para(run(BOTH))), '각주': wpart('footnotes', 'footnotes', `<w:footnote>${para(run(BOTH))}</w:footnote>`), '미주': wpart('endnotes', 'endnotes', `<w:endnote>${para(run(BOTH))}</w:endnote>`),
    '메모와 쓴 사람': wpart('comments', 'comments', `<w:comment w:id="0" w:author="${P}" w:initials="${PN}">${para(run(R))}</w:comment>`), '사람 목록': part('word/people.xml', `<w15:people xmlns:w15="w"><w15:person w15:author="${P}"><w15:presenceInfo w15:userId="${R}"/></w15:person></w15:people>`),
    '용어집': wpart('glossary/document', 'glossaryDocument', para(run(BOTH))), '문서 변수': wpart('settings', 'settings', `<w:docVars><w:docVar w:name="a" w:val="${BOTH}"/></w:docVars>`), '스타일 이름': wpart('styles', 'styles', `<w:style w:styleId="a"><w:name w:val="${BOTH}"/></w:style>`), '번호 모양': wpart('numbering', 'numbering', `<w:lvl><w:lvlText w:val="${BOTH}"/></w:lvl>`),
    '링크 주소': part('word/_rels/document.xml.rels', rels(['hyperlink', 'tel:01012345678'], ['hyperlink', `https://x.kr/?n=900101%2D1234567&amp;p=${P}`])), '차트': part('word/charts/chart1.xml', chart), '스마트아트': part('word/diagrams/data1.xml', `<dgm:dataModel xmlns:dgm="d" ${A}><a:p><a:r><a:t>${BOTH}</a:t></a:r></a:p></dgm:dataModel>`),
    '부품 이름': part(`word/media/${P}.png`, PNG), '메일 병합 원본': part('word/recipientData.xml', `<w:recipients ${W}><w:recipientData><w:uniqueTag w:val="${BOTH}"/></w:recipientData></w:recipients>`), ...commonOf(base), ...await embedded(base, 'word/embeddings'),
  });
});

test('pptx', async (t) => {
  await createDocument(tmp.path('t.pptx'), `# 제목\n\n${BODY}`); const bytes = readFileSync(tmp.path('t.pptx')); const base = async (file) => writeFileSync(file, bytes);
  const z = await JSZip.loadAsync(bytes); const slide = Object.keys(z.files).find((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n) && n) ; const find = (re) => Object.keys(z.files).find((n) => re.test(n));
  const ap = (...x) => `<a:p>${x.map((s) => `<a:r><a:t>${s}</a:t></a:r>`).join('')}</a:p>`; const sp = (inside, name = 's', descr = '') => `<p:sp><p:nvSpPr><p:cNvPr id="99" name="${name}" descr="${descr}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>${inside}</p:txBody></p:sp>`;
  const put = (name, x) => withParts(base, { [name]: (s) => s.replace('</p:spTree>', () => `${x}</p:spTree>`) }); const part = (name, xml) => withParts(base, { [name]: xml }); const NSP = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ${A}`;
  await sweep(t, 'pptx', base, {
    '글상자': put(slide, sp(ap(BOTH))), '나뉜 조각': put(slide, sp(ap('010-', '1234', '-5678', ' 900101-', '1234567'))), '도형 이름·설명': put(slide, sp(ap('x'), P, R)), '필드': put(slide, sp(`<a:p><a:fld id="{1}" type="slidenum"><a:t>${BOTH}</a:t></a:fld></a:p>`)),
    '표': put(slide, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="98" name="t"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="t"><a:tbl><a:tr h="1"><a:tc><a:txBody>${ap(BOTH)}</a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`),
    '슬라이드 이름': withParts(base, { [slide]: (s) => s.replace(/<p:cSld\b[^>]*>/, `<p:cSld name="${BOTH}">`) }), '바탕 슬라이드': put(find(/slideMasters\/[^/]+\.xml$/), sp(ap(BOTH))), '레이아웃': put(find(/slideLayouts\/[^/]+\.xml$/), sp(ap(BOTH))),
    '노트': part('ppt/notesSlides/notesSlide9.xml', `<p:notes ${NSP}><p:cSld><p:spTree>${sp(ap(BOTH))}</p:spTree></p:cSld></p:notes>`), '노트 바탕': part('ppt/notesMasters/notesMaster9.xml', `<p:notesMaster ${NSP}>${sp(ap(BOTH))}</p:notesMaster>`), '유인물 바탕': part('ppt/handoutMasters/handoutMaster1.xml', `<p:handoutMaster ${NSP}>${sp(ap(BOTH))}</p:handoutMaster>`),
    '옛 메모': part('ppt/comments/comment1.xml', `<p:cmLst ${NSP}><p:cm authorId="0"><p:text>${BOTH}</p:text></p:cm></p:cmLst>`), '메모 쓴 사람': part('ppt/commentAuthors.xml', `<p:cmAuthorLst ${NSP}><p:cmAuthor id="0" name="${P}" initials="${R}"/></p:cmAuthorLst>`), '새 메모': part('ppt/comments/modernComment_1.xml', `<p188:cmLst xmlns:p188="p" ${A}><p188:cm><p188:txBody>${ap('010-1234', '-5678 ', R)}</p188:txBody></p188:cm></p188:cmLst>`),
    '태그': part('ppt/tags/tag1.xml', `<p:tagLst ${NSP}><p:tag name="A" val="${BOTH}"/></p:tagLst>`), '구역 이름': withParts(base, { 'ppt/presentation.xml': (s) => s.replace('</p:presentation>', `<p:extLst><p:ext uri="s"><p14:sectionLst xmlns:p14="p"><p14:section name="${BOTH}"/></p14:sectionLst></p:ext></p:extLst></p:presentation>`) }),
    '차트': part('ppt/charts/chart1.xml', chart), '스마트아트': part('ppt/diagrams/data1.xml', `<dgm:dataModel xmlns:dgm="d" ${A}>${ap(BOTH)}</dgm:dataModel>`), '링크 주소': part('ppt/slides/_rels/slide9.xml.rels', rels(['hyperlink', 'tel:+82-10-1234-5678'], ['hyperlink', `file:///C:/${R}.txt`])), ...commonOf(base), ...await embedded(base, 'ppt/embeddings'),
  });
});

test('xlsx', async (t) => {
  const head = row(1, str('A1', BODY)); const book = (data = '', s = {}, o = {}) => (file) => makeXlsx(file, [{ name: 'S', data: head + data, ...s }], o); const base = book();
  const part = (name, xml) => book('', {}, { parts: { [name]: xml } }); const M = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  const pivot = (fields, rec) => ({ 'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition ${M} recordCount="1"><cacheFields count="2">${fields}</cacheFields></pivotCacheDefinition>`, 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`, 'xl/pivotCache/pivotCacheRecords1.xml': `<pivotCacheRecords ${M} count="1">${rec}</pivotCacheRecords>` });
  const places = {
    '글 칸': book(row(2, str('A2', P), str('B2', R))), '숫자 칸 (번호 서식)': book(row(2, num('A2', PN, 5), num('B2', RN, 2))), '숫자 칸 (서식 없음)': book(row(2, num('A2', PN), num('B2', RN))), '1.0E+9로 적은 숫자': book(row(2, num('A2', '1.012345678E9'), num('B2', '9.001011234567E12'))),
    '수식의 글': book(row(2, fml('A2', `LEN("${P}")`, 13), fml('B2', `LEN("${R}")`, 14))), '수식의 숫자': book(row(2, fml('A2', `IF(C1=${PN},${RN},0)`, 0))), '수식의 결과': book(row(2, `<c r="A2" t="str"><f>"010"&amp;"-1234-"&amp;5678</f><v>${P}</v></c>`, fml('B2', '9001011000000+234567', RN))),
    '병합에 가려진 칸': book(row(2, str('A2', 'x'), num('B2', PN, 5), str('C2', R)), { after: '<mergeCells count="1"><mergeCell ref="A2:C2"/></mergeCells>' }), '머리글·바닥글': book('', { after: `<headerFooter><oddHeader>&amp;C${P}</oddHeader><oddFooter>${R}</oddFooter></headerFooter>` }),
    '유효성 검사': book('', { after: `<dataValidations count="1"><dataValidation type="list" sqref="B1" prompt="${P}" error="${R}"><formula1>"${P},${RN}"</formula1></dataValidation></dataValidations>` }), '조건부 서식': book('', { after: `<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1=${PN}</formula></cfRule><cfRule type="containsText" operator="containsText" text="${R}" priority="2"><formula>NOT(ISERROR(SEARCH("${R}",A1)))</formula></cfRule></conditionalFormatting>` }),
    '필터': book('', { after: `<autoFilter ref="A1:B1"><filterColumn colId="0"><filters><filter val="${P}"/><filter val="${RN}"/></filters></filterColumn><filterColumn colId="1"><customFilters><customFilter val="${PN}"/></customFilters></filterColumn></autoFilter>` }), '이름 정의': book('', {}, { names: `<definedName name="n" comment="${P}">"${R}"</definedName><definedName name="m">${PN}</definedName>` }),
    '링크': book('', { after: `<hyperlinks><hyperlink ref="A1" r:id="rId1" display="${P}" tooltip="${R}"/></hyperlinks>`, rels: [['hyperlink', 'tel:01012345678', true]] }), '시트 이름': (file) => makeXlsx(file, [{ name: 'S', data: head }, { name: P, data: '' }]),
    '메모': part('xl/comments1.xml', `<comments ${M}><authors><author>${P}</author></authors><commentList><comment ref="A1" authorId="0"><text><r><t>900101-</t></r><r><t>1234567</t></r></text></comment></commentList></comments>`), '메모 모양': part('xl/drawings/vmlDrawing1.vml', `<xml><v:shape xmlns:v="v" alt="${P}"><v:textbox><div>${R}</div></v:textbox></v:shape></xml>`),
    '새 메모와 사람': book('', {}, { parts: { 'xl/threadedComments/threadedComment1.xml': `<ThreadedComments><threadedComment ref="A1"><text>${BOTH}</text></threadedComment></ThreadedComments>`, 'xl/persons/person.xml': `<personList><person displayName="${P}" userId="${R}"/></personList>` } }),
    '도형 글': part('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="x" ${A}><xdr:sp textlink="A1"><xdr:cNvPr id="1" name="${P}" descr="${R}"/><xdr:txBody><a:p><a:r><a:t>010-12</a:t></a:r><a:r><a:t>34-5678</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:wsDr>`), '차트 (저장된 숫자·글)': part('xl/charts/chart1.xml', chart), '새 차트': part('xl/charts/chartEx1.xml', `<cx:chartSpace xmlns:cx="x"><cx:numDim type="val"><cx:lvl><cx:pt idx="0">${PN}</cx:pt></cx:lvl></cx:numDim><cx:strDim type="cat"><cx:lvl><cx:pt idx="0">${RN}</cx:pt></cx:lvl></cx:strDim></cx:chartSpace>`),
    '피벗 (공유 항목)': book('', {}, { parts: pivot(`<cacheField name="${P}"><sharedItems containsNumber="1" minValue="${PN}" maxValue="${PN}" count="1"><n v="${PN}"/></sharedItems></cacheField><cacheField name="b"><sharedItems count="2"><s v="${P}"/><s v="${R}"/></sharedItems></cacheField>`, '<r><x v="0"/><x v="0"/></r>') }), '피벗 (기록)': book('', {}, { parts: pivot(`<cacheField name="a"><sharedItems minValue="${PN}" maxValue="${PN}"/></cacheField><cacheField name="b"><sharedItems minValue="${RN}" maxValue="${RN}"/></cacheField>`, `<r><n v="${PN}"/><n v="9.001011234567E12"/></r>`) }),
    '피벗 표의 필터·이름': part('xl/pivotTables/pivotTable1.xml', `<pivotTableDefinition ${M} name="p" dataCaption="${P}"><pivotFields><pivotField name="${R}"><items><item n="${P}" x="0"/></items></pivotField></pivotFields><filters><filter stringValue1="${P}" name="a"><autoFilter><filterColumn><customFilters><customFilter val="${RN}"/></customFilters></filterColumn></autoFilter></filter></filters></pivotTableDefinition>`),
    '슬라이서': part('xl/slicerCaches/slicerCache1.xml', `<slicerCacheDefinition name="s" sourceName="${P}"><data><olap><selections><selection n="[a].&amp;[${R}]"/></selections></olap></data></slicerCacheDefinition>`), '외부 연결': part('xl/externalLinks/externalLink1.xml', `<externalLink ${M}><externalBook><sheetNames><sheetName val="${P}"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>${PN}</v></cell><cell r="B1" t="str"><v>${RN}</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`),
    '데이터 연결': part('xl/connections.xml', `<connections ${M}><connection id="1" name="${P}"><dbPr connection="Pwd=${R}" command="SELECT * WHERE t=${PN}"/></connection></connections>`), '표의 열 이름': book(row(3, str('A3', P), str('B3', 'b')) + row(4, str('A4', '1')), { tables: [table(1, '표1', 'A3:B4', [P, 'b'])] }),
    '사용자 글 (이진)': part('xl/customProperty1.bin', u16(BOTH)), '프린터 설정': part('xl/printerSettings/printerSettings1.bin', Buffer.concat([Buffer.from([0, 1, 0, 9]), u16(BOTH)])), '데이터 모델': part('xl/model/item.data', garbage(BOTH)), '날짜 서식의 숫자 (####로 보임)': book(row(2, num('A2', RN, 1), num('B2', PN, 1))),
    ...commonOf(base), ...await embedded(base, 'xl/embeddings'),
  };
  await sweep(t, 'xlsx', base, places);
  // 가려도 새 문제가 생기지 않는다
  for (const [i, name] of Object.keys(places).entries()) { const was = await bookProblems(tmp.path(`xlsx-${i}.xlsx`)); assert.deepEqual((await bookProblems(tmp.path(`xlsx-${i}-m.xlsx`))).filter((x) => !was.includes(x)), [], name); }
});

const hwpxBody = (o) => (file) => X.makeHwpx(file, { body: BODY, ...o });
const hp = (inner) => `<hp:ctrl>${inner}</hp:ctrl>`;
const FIELD = (name, cmd) => hp(`<hp:fieldBegin id="41" type="HYPERLINK" name="${name}" editable="0" dirty="0" zorder="-1" fieldid="42"><hp:parameters cnt="1" name=""><hp:stringParam name="Command">${cmd}</hp:stringParam></hp:parameters></hp:fieldBegin>`) + X.t('링크') + hp('<hp:fieldEnd beginIDRef="41" fieldid="42"/>');
const bodies = {
  '본문': { extra: X.t(BOTH) }, '나뉜 조각': { extra: X.t('010-') + X.t('1234') + X.t('-5678') }, '표': { extra: X.table(X.t(BOTH)) }, '머리말': { header: BOTH }, '꼬리말': { footer: BOTH }, '각주': { extra: X.note('footNote', BOTH) }, '미주': { extra: X.note('endNote', BOTH) }, '숨은 설명': { extra: X.hidden(BOTH) }, '메모': { extra: X.memo(BOTH, '갑') },
  '캡션': { extra: X.captioned(X.t('x'), X.t(BOTH)) }, '링크 필드': { extra: FIELD('', 'tel:01012345678;1;0;0;') }, '필드 이름': { extra: FIELD(BOTH, 'x') }, '머리말 안의 각주': { header: '갑', headerExtra: X.note('footNote', BOTH, 3) }, '전각·점·붙여 쓰기': { extra: X.t('０１０－１２３４－５６７８ 010.1234.5678 01012345678 9001011234567') }, '표 안의 숨은 설명': { extra: X.table(X.hidden(BOTH) + X.t('x')) },
};

test('hwpx', async (t) => {
  const base = hwpxBody(); const part = (name, xml) => withParts(base, { [name]: xml }); const S = 'Contents/section0.xml';
  const told = await sweep(t, 'hwpx', base, {
    ...Object.fromEntries(Object.entries(bodies).map(([k, o]) => [k, hwpxBody(o)])),
    '지운 글': hwpxBody({ extra: `<hp:t>${X.deleted('010-1234-')}${X.inserted('5678')} ${R}</hp:t>` }), '형광펜·빈칸 요소': hwpxBody({ extra: '<hp:t>010<hp:nbSpace/>12<hp:markpenBegin color="#FFFF00"/>34<hp:markpenEnd/><hp:fwSpace/>5678</hp:t>' }), '수식': hwpxBody({ extra: `<hp:equation id="1"><hp:script>${BOTH}</hp:script></hp:equation>` }),
    '개체 설명': hwpxBody({ extra: `<hp:rect id="1"><hp:shapeComment>${BOTH}</hp:shapeComment></hp:rect>` }), '글맵시': hwpxBody({ extra: `<hp:textart id="1" text="${BOTH}"/>` }), '덧말': hwpxBody({ extra: `<hp:dutmal><hp:mainText>${P}</hp:mainText><hp:subText>${R}</hp:subText></hp:dutmal>` }), '숫자 인자': hwpxBody({ extra: hp(`<hp:fieldBegin id="51" type="FORMULA"><hp:parameters cnt="1"><hp:integerParam name="n">${PN}</hp:integerParam></hp:parameters></hp:fieldBegin><hp:fieldEnd beginIDRef="51"/>`) }),
    '미리 보기 글': part('Preview/PrvText.txt', `${BODY}\r\n${BOTH}\r\n`), '문서 정보': withParts(base, { 'Contents/content.hpf': (s) => s.replace(/<opf:title\s*\/?>(?:[^<]*<\/opf:title>)?/, `<opf:title>${BOTH}</opf:title><opf:meta name="creator" content="text">${P}</opf:meta>`) }), '바탕쪽': part('Contents/masterpage0.xml', `<masterPage xmlns:hp="h"><hp:p><hp:run><hp:t>010-12</hp:t></hp:run><hp:run><hp:t>34-5678 ${R}</hp:t></hp:run></hp:p></masterPage>`),
    '글머리표·스타일': withParts(base, { 'Contents/header.xml': (s) => s.replace(/(<hh:style\b[^>]*\sname=")[^"]*"/, `$1${BOTH}"`) }), '스크립트': part('Scripts/headerScripts.js', Buffer.concat([Buffer.from([0xff, 0xfe]), u16(`var a = "${BOTH}";`)])), '차트': part('Chart/chart1.xml', chart), '설정': withParts(base, { 'settings.xml': (s) => `${s}<!-- ${BOTH} -->` }), '변경 이력': part('History/section0.xml', `<h><hp:t xmlns:hp="h">${BOTH}</hp:t></h>`),
    'XML UTF-16': part('customXml/a.xml', xmlUtf16), ...await embedded(base, 'BinData'),
  });
  assert.ok(!told.some((x) => x.includes(S)));
});

test('hwp', async (t) => {
  const from = (o) => async (file) => { const mid = `${file}x`; await X.makeHwpx(mid, { body: BODY, ...o }); const h = Hwp.open(mid); try { h.save(file); } finally { h.close(); } };
  const base = from(); const z = (b) => deflateRawSync(b);
  // 스트림을 더하거나 고쳐 새 복합 파일로
  const stream = (edit) => async (file) => { await base(file); const all = Object.fromEntries(readCfb(readFileSync(file)).entries.filter((e) => e.type === 2).map((e) => [e.path, e.data])); writeFileSync(file, makeCfb({ ...all, ...edit(all) })); };
  const files = await innerFiles();
  const len = (b) => { const h = Buffer.alloc(4); h.writeUInt32LE(b.length); return Buffer.concat([h, b]); };
  await sweep(t, 'hwp', base, {
    ...Object.fromEntries(Object.entries(bodies).filter(([k]) => k !== '필드 이름').map(([k, o]) => [k, from(o)])),
    '미리 보기 글': stream(() => ({ PrvText: u16(`${BODY}\r\n${BOTH}\r\n`) })), '문서 정보': stream(() => ({ '\u0005HwpSummaryInformation': Buffer.concat([Buffer.from([0xfe, 0xff, 0, 0, 31, 0, 0, 0, 27, 0, 0, 0]), u16(`${BOTH}\0`)]) })), '스크립트': stream(() => ({ 'Scripts/DefaultJScript': z(Buffer.concat([Buffer.from([30, 0, 0, 0]), u16(`var a="${BOTH}";`)])) })),
    '연결 문서': stream(() => ({ 'DocOptions/_LinkDoc': z(u16(`C:\\${BOTH}.hwp`)) })), '문서 이력': stream(() => ({ 'DocHistory/VersionLog0': z(garbage(BOTH)) })), 'XML 양식': stream(() => ({ 'XMLTemplate/Schema': z(u16(`<a>${BOTH}</a>`)) })), '참고 문헌': stream(() => ({ 'Bibliography/Bib.xml': z(xmlUtf16) })), '모르는 스트림': stream(() => ({ 'Odd/Plain': garbage(BOTH) })),
    ...Object.fromEntries(Object.entries(files).map(([n, b], i) => [`안에 든 ${n}${/locked/.test(n) ? ' (암호)' : ''}`, stream(() => ({ [`BinData/BIN0001.${n.split('.').pop() === 'bin' ? 'OLE' : n.split('.').pop()}`]: i % 2 || !/^(?:504b|d0cf)/.test(Buffer.from(b).toString('hex')) ? z(Buffer.from(b)) : z(len(b)) }))])),
  });
});
