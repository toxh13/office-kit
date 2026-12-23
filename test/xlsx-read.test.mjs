// xlsx-read.test.mjs — 파일 엔진의 엑셀·pptx·csv 읽기와 office_set_cells / office_replace (officefile.mjs, xlsxread.mjs)
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import JSZip from 'jszip';
import { readDocument, replaceText, setCells } from '../src/core/index.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { makeXlsx, zipPart, str, num, fml, row, styles, table } from './helpers/xlsx-raw.mjs';
import { xmlProblems } from './helpers/ooxml.mjs';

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
