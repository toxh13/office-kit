// xlsx-read.test.mjs — 파일 엔진의 엑셀·pptx·csv 읽기와 office_set_cells / office_replace (officefile.mjs, xlsxread.mjs)
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import JSZip from 'jszip';
import { readDocument, replaceText, setCells } from '../src/core/index.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { makeXlsx, zipPart, str, num, fml, row, styles, table } from './helpers/xlsx-raw.mjs';
import { xmlProblems } from './helpers/ooxml.mjs';
import { excelEdit, excelInspect } from '../src/core/excel.mjs';

const tmp = tempDir('officekit-xlread-');
after(() => tmp.cleanup());
let seq = 0;
const book = (sheets, opts) => makeXlsx(tmp.path(`b${++seq}.xlsx`), sheets, opts);
const read = (f) => readDocument(f, { engine: 'file' });
const rowsOf = async (f) => (await read(f)).sheets[0].rows;
const FMT = ['h:mm', 'yyyy"년" m"월" d"일"', '[h]:mm', '0##-####-####', '#,##0', '[<=9999999]000-0000;(0##) 000-0000', '00000'];

test('날짜·시각·오류·자릿수 서식은 보이는 글로', async () => {
  const st = styles({ xf: FMT.map((_f, i) => `<xf numFmtId="${200 + i}" fontId="0" fillId="0" borderId="0" xfId="0"/>`).join('') })
    .replace('<numFmts count="2">', `<numFmts count="${2 + FMT.length}">${FMT.map((f, i) => `<numFmt numFmtId="${200 + i}" formatCode="${f.replace(/"/g, '&quot;').replace(/</g, '&lt;')}"/>`).join('')}`);
  const src = await book([{
    name: '자료',
    data: row(1, num('A1', 46052, 1), num('B1', 46052.75, 3), num('C1', 0.75, 6), num('D1', 46052.5, 7), num('E1', 1.5, 8), num('F1', 46052, 3))
      + row(2, num('A2', 9001011234567, 2), num('B2', 1012345678, 5), num('C2', 1012345678, 9), num('D2', 1234567, 10), num('E2', 5551234, 11), num('F2', 311234567, 11), num('G2', 4524, 12))
      + row(3, '<c r="A3" t="e"><f>1/0</f><v>#DIV/0!</v></c>', '<c r="B3" t="b"><v>1</v></c>', '<c r="C3"><f>A1*2</f></c>', '<c r="D3" s="1"><f>A1</f><v>46052</v></c>', num('E3', '1E-3')),
  }], { styles: st });
  assert.deepEqual(await rowsOf(src), [
    ['2026-01-30', '2026-01-30 18:00', '18:00', '2026-01-30', '36:00', '2026-01-30', ''],
    ['900101-1234567', '01012345678', '010-1234-5678', '1234567', '555-1234', '(031) 123-4567', '04524'],
    ['#DIV/0!', 'true', '=A1*2', '2026-01-30', '0.001', '', ''],
  ]);
  const old = await book([{ name: '자료', data: row(1, num('A1', 0.5, 1), num('B1', 1, 1), num('C1', 60, 1), num('D1', 61, 1)) }]);
  assert.deepEqual((await rowsOf(old))[0].slice(1), ['1900-01-01', '1900-02-29', '1900-03-01']);
  const mac = await book([{ name: '자료', data: row(1, num('A1', 44590, 1)) }], { wb: '<workbookPr date1904="1"/>' });
  assert.equal((await rowsOf(mac))[0][0], '2026-01-30');
});

test('큰 시트도 빠르게, 멀리 떨어진 칸 하나 때문에 느려지지 않음', async () => {
  const big = await book([{ name: '자료', data: Array.from({ length: 20000 }, (_, r) => row(r + 1, ...'ABCDEFGHIJ'.split('').map((c, k) => (k ? num(`${c}${r + 1}`, r * k) : str(`${c}${r + 1}`, `항목 ${r}`))))).join('') }]);
  let t = Date.now();
  const rows = await rowsOf(big);
  assert.deepEqual([rows.length, rows[19999][9]], [20000, '179991']);
  assert.ok(Date.now() - t < 8000, `${Date.now() - t}ms`);
  t = Date.now();
  const far = await book([{ name: '자료', data: row(1, str('A1', '가'), num('XFD1', 7)) + row(2, num('B2', 2)) + row(1048576, str('A1048576', '끝')) }]);
  const doc = await read(far);
  assert.deepEqual(doc.sheets[0].rows, [['가', ''], ['', '2']]);
  assert.match(doc.text, /멀리 떨어진 칸 — XFD1: 7, A1048576: 끝/);
  assert.ok(Date.now() - t < 3000);
});

test('메모와 머리글은 본문 밖의 글로', async () => {
  const src = await book([{ name: '자료', data: row(1, num('A1', 1)), after: '<headerFooter><oddHeader>&amp;L&amp;"맑은 고딕,굵게"&amp;12대외비&amp;R&amp;P쪽</oddHeader></headerFooter>', rels: [['comments', '../comments1.xml']] }],
    { parts: { 'xl/comments1.xml': '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><commentList><comment ref="B2" authorId="0"><text><r><t>확인 </t></r><r><t>필요</t></r></text></comment></commentList></comments>' } });
  assert.deepEqual((await read(src)).aside, [{ where: '메모', text: '자료!B2: 확인 필요' }, { where: '머리글·바닥글', text: '자료: 대외비  쪽' }]);
});

const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
test('pptx: 슬라이드는 보이는 순서대로, 노트와 메모도', async () => {
  const z = new JSZip();
  const sp = (t, ph = '') => `<p:sp><p:nvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>${t}</a:t></a:r></a:p></p:txBody></p:sp>`;
  z.file('_rels/.rels', rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]));
  z.file('ppt/presentation.xml', `<p:presentation ${P}><p:sldIdLst><p:sldId id="258" r:id="rId3"/><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>`);
  z.file('ppt/_rels/presentation.xml.rels', rels([['rId1', 'slide', 'slides/slide1.xml'], ['rId2', 'slide', 'slides/slide2.xml'], ['rId3', 'slide', 'slides/slide3.xml']]));
  for (const n of [1, 2, 3]) z.file(`ppt/slides/slide${n}.xml`, `<p:sld ${P}><p:cSld><p:spTree>${sp(`파일 ${n}`)}</p:spTree></p:cSld></p:sld>`);
  z.file('ppt/slides/_rels/slide3.xml.rels', rels([['rId1', 'notesSlide', '../notesSlides/notesSlide1.xml'], ['rId2', 'comments', '../comments/comment1.xml']]));
  z.file('ppt/notesSlides/notesSlide1.xml', `<p:notes ${P}><p:cSld><p:spTree>${sp('천천히 말하기')}${sp('3', '<p:ph type="sldNum"/>')}</p:spTree></p:cSld></p:notes>`);
  z.file('ppt/comments/comment1.xml', `<p:cmLst ${P}><p:cm><p:text>고칠 것</p:text></p:cm></p:cmLst>`);
  const f = tmp.path('s.pptx');
  writeFileSync(f, await z.generateAsync({ type: 'nodebuffer' }));
  const doc = await read(f);
  assert.deepEqual(doc.slides, ['파일 3', '파일 1']);
  assert.deepEqual(doc.aside, [{ where: '슬라이드 노트', text: '슬라이드 1: 천천히 말하기' }, { where: '메모', text: '슬라이드 1: 고칠 것' }]);
});

test('csv: UTF-16·따옴표 안의 쉼표', async () => {
  const f = tmp.path('u.csv');
  writeFileSync(f, Buffer.from('이름\t점수\r\n가\t1\r\n', 'utf16le'));
  assert.deepEqual(await rowsOf(f), [['이름', '점수'], ['가', '1']]);
  writeFileSync(f, '"서울, 강남";10\n');
  assert.deepEqual(await rowsOf(f), [['서울, 강남', '10']]);
});

const tables = () => book([
  { name: '자료', data: row(1, str('A1', '지점'), str('B1', '금액')) + row(2, str('A2', '서울'), num('B2', 10)), tables: [table(1, '표1', 'A1:B2', ['지점', '금액'])] },
  { name: '합', data: row(1, fml('A1', 'SUM(표1[금액])', 10), '<c r="B1" t="str"><f>자료!A2&amp;&quot;점&quot;</f><v>서울점</v></c>') },
], { wbAfter: '<calcPr calcId="191029"/>' });

test('셀 쓰기: 잘못된 수식은 거절, 새 함수는 접두사, 앞의 작은따옴표는 글자 표시, 옛 수식 결과는 비움', async () => {
  const src = await tables();
  const out = tmp.path('set.xlsx');
  const opt = { engine: 'file', output: out, overwrite: true };
  await assert.rejects(setCells(src, { A5: '=SUM((1' }, opt), /괄호/);
  await setCells(src, { A5: '=IFS(B2>1,"큼")', A6: "'=글자", A7: "'0101", B2: 20 }, opt);
  const xml = await zipPart(out, 'xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="A5"><f>_xlfn\.IFS\(B2&gt;1,"큼"\)<\/f><\/c>/);
  assert.match(xml, /<c r="A6" t="inlineStr"><is><t>=글자<\/t>/);
  assert.match(xml, /<t>0101<\/t>/);
  assert.match(await zipPart(out, 'xl/worksheets/sheet2.xml'), /<c r="A1"><f>SUM\(표1\[금액\]\)<\/f><\/c><c r="B1"><f>[^<]*<\/f><\/c>/);
  assert.match(await zipPart(out, 'xl/workbook.xml'), /<calcPr calcId="191029" fullCalcOnLoad="1"\/>/);
  assert.deepEqual(await xmlProblems(out), []);
});

test('셀 쓰기·바꾸기로 표 머리글이 바뀌면 표의 열 이름과 수식도', async () => {
  const out = tmp.path('head.xlsx');
  const check = async (name) => {
    assert.match(await zipPart(out, 'xl/tables/table1.xml'), new RegExp(`<tableColumn id="2" name="${name}"/>`));
    assert.match(await zipPart(out, 'xl/worksheets/sheet2.xml'), new RegExp(`<f>SUM\\(표1\\[${name}\\]\\)</f>`));
  };
  await setCells(await tables(), { B1: '매출액' }, { engine: 'file', output: out });
  await check('매출액');
  await setCells(await tables(), { B1: 2024 }, { engine: 'file', output: out, overwrite: true });
  await check('2024');
  assert.match(await zipPart(out, 'xl/worksheets/sheet1.xml'), /<c r="B1" t="inlineStr"><is><t>2024</);
  await replaceText(await tables(), [['금액', '지점']], { engine: 'file', output: out, overwrite: true });
  await check('지점2');
  assert.match(await zipPart(out, 'xl/worksheets/sheet1.xml'), /지점2/);
});

test('Excel의 전화번호 서식([<=9999999]###-####;(0##) ####-####)은 보이는 대로 읽고, 개인정보로도 찾는다', async () => {
  const codes = ['[<=9999999]###-####;(0##) ####-####', '[<=9999999]###-####;(0##) ####-####;@', '[>=10000000000]000-0000-0000;000-000-0000'].map((c) => c.replace(/</g, '&lt;').replace(/>/g, '&gt;'));
  const st = styles({ xf: codes.map((_c, i) => `<xf numFmtId="${200 + i}" fontId="0" fillId="0" borderId="0" xfId="0"/>`).join('') })
    .replace('<numFmts count="2">', `<numFmts count="5">${codes.map((c, i) => `<numFmt numFmtId="${200 + i}" formatCode="${c}"/>`).join('')}`);
  const src = await book([{ name: '연락처', data: row(1, num('A1', 1012345678, 6), num('B1', 1234567, 6), num('C1', 1087654321, 7), num('D1', 212345678, 8)) }], { styles: st });
  assert.deepEqual(await rowsOf(src), [['(010) 1234-5678', '123-4567', '(010) 8765-4321', '021-234-5678']]);
  const { scanDocument } = await import('../src/core/pii.mjs');
  assert.deepEqual((await scanDocument(src)).items.map((x) => x.value), ['(010) 1234-5678', '(010) 8765-4321']);
});

test('t="d" 날짜 칸: 서식대로 읽고, 고쳐 저장해도 날짜가 남는다', async () => {
  const src = await book([{ name: 'S', data: row(1, '<c r="A1" s="1" t="d"><v>2026-12-23T00:00:00</v></c>', '<c r="B1" s="3" t="d"><v>2026-12-23T12:00:00Z</v></c>', '<c r="C1" t="d"><v>2026-12-23</v></c>') }]);
  assert.deepEqual(await rowsOf(src), [['2026-12-23', '2026-12-23 12:00', '2026-12-23']]);
  const out = tmp.path('td.xlsx');
  await excelEdit(src, [{ op: 'set_cells', cells: { D1: 1 } }], { output: out, engine: 'file' });
  const xml = await zipPart(out, 'xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="A1" s="1"><v>46379<\/v><\/c><c r="B1" s="\d+"><v>46379\.5<\/v><\/c><c r="C1"[^>]*><v>46379<\/v>/);
});

test('office_set_cells: 큰 시트에 많은 칸도 빠르게, 새 행·새 칸·있던 칸을 순서대로', async () => {
  const n = 20000;
  const src = await book([{ name: 'S', data: Array.from({ length: n }, (_, i) => row(i * 2 + 1, num(`B${i * 2 + 1}`, i))).join('') }]);
  const out = tmp.path('many.xlsx');
  const cells = Object.fromEntries(Array.from({ length: 1000 }, (_, i) => [`${'ABC'[i % 3]}${i * 40 + 1 + (i % 2)}`, `v${i}`]));
  const t = performance.now();
  await setCells(src, { ...cells, ZZ50000: 1 }, { engine: 'file', output: out });
  assert.ok(performance.now() - t < 6000, `${Math.round(performance.now() - t)}ms`);
  const xml = await zipPart(out, 'xl/worksheets/sheet1.xml');
  const refs = [...xml.matchAll(/<row r="(\d+)"/g)].map((m) => Number(m[1]));
  assert.ok(refs.every((r, i) => !i || r > refs[i - 1]), '행 순서');
  assert.equal(refs.length, n + 500 + 1);
  assert.match(xml, /<row r="1"><c r="A1" t="inlineStr">[\s\S]*?<\/c><c r="B1"><v>0<\/v><\/c><\/row>/);
  assert.match(xml, /<row r="42"><c r="B42" t="inlineStr"/);
});

test('csv: 제목 줄에 구분자가 없거나 쉼표가 섞여도 줄마다 고른 구분자를 찾는다', async () => {
  const { guessSeparator } = await import('../src/core/csvtext.mjs');
  assert.equal(guessSeparator('2026년 매출 현황\n이름;금액\n가;1,5\n나;2,5\n'), ';');
  assert.equal(guessSeparator('부서, 이름\t금액\n가\t1\n나\t2'), '\t');
  assert.equal(guessSeparator('a,b\n"x;y;z",1\n'), ',');
  assert.equal(guessSeparator('a;b,c;d\n1;2;3\n'), ';');
  assert.equal(guessSeparator('한 줄'), ',');
});

test('작은따옴표로 적은 속성: 값이 제자리에 읽히고, 고쳐 저장해도 그대로다', async () => {
  const p = tmp.path('q.xlsx');
  await makeXlsx(p, [{ name: 'S', data: `<row r='1'><c r='A1'><v>1</v></c><c r='D1' s='5'><v>1012345678</v></c></row><row r='3'><c r='C3' t='inlineStr'><is><t xml:space='preserve'>c3 a='b' "x"</t></is></c><c r='D3'><f>'S'!A1+1</f><v>2</v></c></row>` }]);

  assert.match((await readDocument(p)).text, /1\t\t\t01012345678\n\s*\n\t\tc3 a='b' "x"\t2/);
  const r = await excelEdit(p, [{ op: 'set_cells', cells: { B1: 5 } }], { output: tmp.path('q2.xlsx'), engine: 'file' });
  assert.match((await readDocument(tmp.path('q2.xlsx'))).text, /1\t5\t\t01012345678\n\s*\n\t\tc3 a='b' "x"\t='S'!A1\+1/); assert.ok(r);
});

test('계산하지 않고 0을 적어 둔 수식(XlsxWriter)은 0이 아니라 결과가 없는 수식으로 읽는다', async () => {
  const p = tmp.path('w.xlsx'); const data = row(1, num('A1', 5), fml('B1', 'A1*2', 0), fml('C1', 'A1*3', 15), fml('D1', '1&gt;2', 0));
  await makeXlsx(p, [{ name: 'S', data }], { wbAfter: '<calcPr calcId="124519" fullCalcOnLoad="1"/>' });
  assert.match((await readDocument(p)).text, /5\t=A1\*2\t15\t=1>2/);
  assert.doesNotMatch(JSON.stringify(await excelInspect(p, { engine: 'file' })), /"(?:value|result|text)":"?0\b/);
  await makeXlsx(p, [{ name: 'S', data }], { wbAfter: '<calcPr calcId="191029" fullCalcOnLoad="1"/>' });
  assert.match((await readDocument(p)).text, /5\t0\t15\t0/);
});
