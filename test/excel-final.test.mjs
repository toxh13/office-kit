// excel-final.test.mjs — 파일 엔진으로 고친 통합 문서를 실제 Excel이 여는지: 짜임새(bookProblems)와 행·열을 지운 뒤의 규칙·표·수식
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { readFileSync, writeFileSync } from 'node:fs';
import { excelEdit, fileFormula, _formula } from '../src/core/excel.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { styles, bookProblems, fml, makeXlsx, num, row, str, table, zipPart } from './helpers/xlsx-raw.mjs';

const tmp = tempDir('officekit-xlfinal-');
after(() => tmp.cleanup());
let seq = 0;
const book = (sheets, opts) => makeXlsx(tmp.path(`b${++seq}.xlsx`), sheets, opts);
/** 고친 뒤 짜임새에 문제가 없는지까지 본다 */
async function edit(src, ops) {
  const out = tmp.path(`o${++seq}.xlsx`);
  const r = await excelEdit(src, [].concat(ops), { output: out, engine: 'file' });
  assert.deepEqual(await bookProblems(out), []);
  return { out, r, sheet: await zipPart(out, 'xl/worksheets/sheet1.xml'), part: (n) => zipPart(out, n) };
}
const refused = (src, ops, re) => assert.rejects(excelEdit(src, [].concat(ops), { output: tmp.path(`x${++seq}.xlsx`), engine: 'file' }), re);
const del = (at, count = 1) => ({ op: 'delete_rows', at, count });
const ins = (at, count = 1) => ({ op: 'insert_rows', at, count });
const rows = (n, f) => Array.from({ length: n }, (_, i) => f(i + 1)).join('');

test('테마가 없는 통합 문서(웹 시스템이 만든 파일): 없는 테마를 가리키지 않는다', async () => {
  const src = await book([{ name: 'S', data: row(1, num('A1', 1)) + row(2, num('A2', 2)) }]);
  for (const op of [{ op: 'set_cells', cells: { B1: 3 } }, del(1), { op: 'add_sheet', name: '새' }]) {
    const e = await edit(src, op);
    assert.doesNotMatch(await e.part('[Content_Types].xml'), /theme/);
    assert.doesNotMatch(await e.part('xl/_rels/workbook.xml.rels'), /theme/);
  }
});

test('테마의 부품 이름이 달라도 원래 테마가 남는다', async () => {
  const src = await book([{ name: 'S', data: row(1, num('A1', 1)) }], { parts: { 'xl/theme/theme.xml': '<a:theme xmlns:a="a" name="회사 테마"/>' },
    types: '<Override PartName="/xl/theme/theme.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    wbRels: '<Relationship Id="rId901" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme.xml"/>' });
  const e = await edit(src, { op: 'set_cells', cells: { B1: 3 } });
  assert.match(await e.part('xl/theme/theme1.xml'), /회사 테마/);
});

test('sheetFormatPr: 없던 시트에 넣지 않고, 행 높이가 빠진 것은 채운다', async () => {
  const data = rows(5, (r) => row(r, num(`A${r}`, r)));
  for (const op of [del(1), ins(2), { op: 'delete_columns', at: 'A', count: 1 }, { op: 'freeze', cell: 'A2' }]) assert.doesNotMatch((await edit(await book([{ name: 'S', data }]), op)).sheet, /sheetFormatPr/);
  assert.match((await edit(await book([{ name: 'S', data, before: '<sheetFormatPr customHeight="1"/>' }]), del(1))).sheet, /<sheetFormatPr customHeight="1" defaultRowHeight="15"\/>/);
});

test('수식: 범위의 앞 주소도 옮긴다 (A2:INDEX(…), 시트!A2:시트!B5)', () => {
  const { shiftFormula, slideFormula } = _formula;
  const mv = (at, count) => _formula.mover('row', at, count, false);
  const f = (x) => shiftFormula(x, 'S', 'S', mv(1, 2));
  assert.equal(f('SUM(A2:INDEX(A:A,5))'), 'SUM(A4:INDEX(A:A,5))');
  assert.equal(f('SUM($B$2:OFFSET($B$2,3,0))'), 'SUM($B$4:OFFSET($B$4,3,0))');
  assert.equal(f('SUM(A2:LOG10(5))'), 'SUM(A4:LOG10(5))');
  assert.equal(f('SUM(INDEX(A:A,2):B5)'), 'SUM(INDEX(A:A,2):B7)');
  assert.equal(shiftFormula('SUM(Sheet1!A2:Sheet1!B5)', 'S', 'Sheet1', mv(1, 2)), 'SUM(Sheet1!A4:B7)');
  assert.equal(shiftFormula("SUM('시 트'!A2:'시 트'!B5)", 'S', '시 트', _formula.mover('row', 2, 1, true)), "SUM('시 트'!A2:B4)");
  assert.equal(shiftFormula('SUM(Sheet1!A2:Sheet1!B5)', 'S', 'Sheet2', mv(1, 2)), 'SUM(Sheet1!A2:Sheet1!B5)');
  assert.equal(slideFormula('SUM(A2:INDEX(A:A,5))', 1, 0), 'SUM(A3:INDEX(A:A,5))');
  assert.equal(f('A2:B3+A:A'), 'A4:B5+A:A');
});

test('조건부 서식·입력 제한: 범위의 첫 행·첫 열을 지워도 규칙이 살아 있다', async () => {
  const src = () => book([{ name: 'S', data: rows(6, (r) => row(r, num(`A${r}`, r), num(`B${r}`, r * 10), num(`C${r}`, r))),
    after: '<conditionalFormatting sqref="B2:C6"><cfRule type="expression" priority="1"><formula>$A2&gt;B2+$C$6</formula></cfRule></conditionalFormatting>'
      + '<dataValidations count="1"><dataValidation type="custom" sqref="B2:B6"><formula1>B2&gt;A2</formula1></dataValidation></dataValidations>' }]);
  const rule = (x) => [/sqref="([^"]*)"[^>]*><cfRule[\s\S]*?<formula>([^<]*)</.exec(x).slice(1).join(' '), /<dataValidation [^>]*sqref="([^"]*)"[^>]*><formula1>([^<]*)</.exec(x)?.slice(1).join(' ')];
  assert.deepEqual(rule((await edit(await src(), del(2))).sheet), ['B2:C5 $A2&gt;B2+$C$5', 'B2:B5 B2&gt;A2']);
  assert.deepEqual(rule((await edit(await src(), del(1, 3))).sheet), ['B1:C3 $A1&gt;B1+$C$3', 'B1:B3 B1&gt;A1']);
  assert.deepEqual(rule((await edit(await src(), { op: 'delete_columns', at: 'B', count: 1 })).sheet), ['B2:B6 $A2&gt;B2+$B$6', undefined]);
  assert.deepEqual(rule((await edit(await src(), ins(2))).sheet), ['B3:C7 $A3&gt;B3+$C$7', 'B3:B7 B3&gt;A3']);
  const all = await book([{ name: 'S', data: row(1, num('A1', 1)), after: '<conditionalFormatting sqref="A1:A1048576"><cfRule type="expression" priority="1"><formula>A1&gt;3</formula></cfRule></conditionalFormatting>' }]);
  assert.equal(rule((await edit(all, del(1))).sheet)[0], 'A1:A1048576 A1&gt;3');
  assert.equal(rule((await edit(all, ins(1))).sheet)[0], 'A1:A1048576 A1&gt;3');
});

test('표: 데이터 행을 모두 지우면 빈 행 하나를 남긴다 (머리글뿐인 표는 Excel이 열지 못한다)', async () => {
  const data = row(1, str('A1', '이름'), str('B1', '값')) + rows(3, (r) => row(r + 1, str(`A${r + 1}`, `n${r}`), num(`B${r + 1}`, r, 4))) + row(6, str('A6', '아래'), fml('B6', 'SUM(표1[값])'));
  const e = await edit(await book([{ name: 'S', data, tables: [table(1, '표1', 'A1:B4', ['이름', '값'])] }]), del(2, 3));
  assert.match(await e.part('xl/tables/table1.xml'), /ref="A1:B2"[\s\S]*<autoFilter ref="A1:B2"/);
  assert.match(e.sheet, /<c r="A4"[^>]*><is><t[^>]*>아래|<c r="A4" t="s"/);
  assert.doesNotMatch(e.sheet, /r="A2"[^>]*><v>|r="B2"[^>]*><v>/);
  assert.match(e.sheet, /<c r="B2" s="\d+"\/>/, '데이터 행의 서식은 남는다');
  assert.match(e.sheet, /SUM\(표1\[값\]\)/);
  assert.match(e.r.results[0], /표1.*빈 .*행/);
  const total = table(1, '표1', 'A1:B5', ['이름', '값']).replace('totalsRowShown="0"', 'totalsRowCount="1"').replace('autoFilter ref="A1:B5"', 'autoFilter ref="A1:B4"');
  const t = await edit(await book([{ name: 'S', data: data.replace(row(6, str('A6', '아래'), fml('B6', 'SUM(표1[값])')), row(5, str('A5', '합계'))), tables: [total] }]), del(2, 3));
  assert.match(await t.part('xl/tables/table1.xml'), /ref="A1:B3"/);
});

test('add_table: 머리글만 있는 범위는 거절', async () => {
  const src = await book([{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '값')) }]);
  await refused(src, { op: 'add_table', range: 'A1:B1' }, /데이터 행/);
  for (const name of ['T1', 'ABC12', 'R1C1', 'R', 'C', 'rc', 'R5C']) await refused(src, { op: 'add_table', range: 'A1:B3', name }, /표 이름으로 쓸 수 없습니다/);
  assert.match(await (await edit(src, { op: 'add_table', range: 'A1:B2' })).part('xl/tables/table1.xml'), /name="표1"/);
});

/** openpyxl처럼: 절대 경로 관계, 다른 접두사를 쓰는 VML */
async function openpyxlLike() {
  const vml = (a, b, c) => `<xml><${a}:shape xmlns:${a}="urn:schemas-microsoft-com:vml" id="s1" type="#_x0000_t202"><${b}:ClientData xmlns:${b}="urn:schemas-microsoft-com:office:excel" ObjectType="Note"><${b}:Anchor>1, 15, 2, 10, 3, 15, 6, 4</${b}:Anchor><${b}:Row>2</${b}:Row><${b}:Column>0</${b}:Column></${b}:ClientData></${a}:shape>${c}</xml>`;
  const src = await book([{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '값')) + row(2, str('A2', 'x'), num('B2', 1)) + row(3, str('A3', '메모')), tables: [table(1, '표1', 'A1:B2', ['이름', '값'])],
    after: '<legacyDrawing r:id="rId2"/>', rels: [['comments', '/xl/comments/comment1.xml'], ['vmlDrawing', '/xl/drawings/commentsDrawing1.vml']] }],
  { types: '<Override PartName="/xl/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>', parts: {
    'xl/comments/comment1.xml': '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>나</author></authors><commentList><comment ref="A3" authorId="0"><text><t>확인</t></text></comment></commentList></comments>',
    'xl/drawings/commentsDrawing1.vml': vml('ns0', 'ns2', '') } });
  const z = await JSZip.loadAsync(readFileSync(src));
  const rp = 'xl/worksheets/_rels/sheet1.xml.rels';
  z.file(rp, (await z.file(rp).async('string')).replace('../tables/table1.xml', '/xl/tables/table1.xml'));
  writeFileSync(src, await z.generateAsync({ type: 'nodebuffer' }));
  return src;
}

test('openpyxl 파일: 절대 경로 표를 읽고, 접두사가 다른 VML 메모 상자도 칸을 따라간다', async () => {
  const src = await openpyxlLike();
  const e = await edit(src, ins(1, 2));
  assert.match(await e.part('xl/tables/table1.xml'), /ref="A3:B4"/);
  const vml = await e.part('xl/drawings/commentsDrawing1.vml');
  assert.match(vml, /<ns2:Row>4<\/ns2:Row><ns2:Column>0<\/ns2:Column>/);
  assert.match(vml, /<ns2:Anchor>1, 15, 4, 10, 3, 15, 8, 4<\/ns2:Anchor>/);
  assert.doesNotMatch(await (await edit(src, del(3))).part('[Content_Types].xml'), /comments/, '메모가 있던 행을 지우면 상자도 없다');
});

test('openpyxl 파일: 비어 있는 통합 문서 보호와 기본 색 번호표는 잃을 것이 아니다', async () => {
  const pal = (first) => `<colors><indexedColors>${('X FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333')
    .replace('X', first).split(' ').map((c) => `<rgbColor rgb="00${c}"/>`).join('')}</indexedColors></colors></styleSheet>`;
  const make = (wb, first) => book([{ name: 'S', data: row(1, num('A1', 1)) }], { wb, styles: styles().replace('</styleSheet>', pal(first)) });
  assert.match((await edit(await make('<workbookPr/><workbookProtection/>', '000000'), ins(1))).sheet, /<c r="A2">/);
  await assert.rejects(edit(await make('<workbookProtection lockStructure="1"/>', '000000'), ins(1)), /통합 문서 보호/);
  await assert.rejects(edit(await make('', '123456'), ins(1)), /색 팔레트/);
});

test('배열 수식의 일부만 바뀌는 행·열 작업은 Excel처럼 거절', async () => {
  const src = await book([{ name: 'S', data: rows(4, (r) => row(r, num(`A${r}`, r), r === 1 ? '<c r="B1"><f t="array" ref="B1:B3">A1:A3*2</f><v>2</v></c>' : num(`B${r}`, r * 2))) }]);
  await refused(src, del(1), /배열 수식/);
  await refused(src, ins(2), /배열 수식/);
  assert.match((await edit(src, ins(1))).sheet, /<f t="array" ref="B2:B4">A2:A4\*2<\/f>/);
  assert.doesNotMatch((await edit(src, del(1, 3))).sheet, /t="array"/);
});

test('병합한 칸의 첫 행·첫 열을 지워도 값과 서식이 남는다', async () => {
  const src = await book([{ name: 'S', data: row(1, '<c r="A1" s="4"><v>77</v></c>', '<c r="B1" s="4"/>') + row(2, '<c r="A2" s="4"/>', '<c r="B2" s="4"/>') + row(3, num('A3', 5)), after: '<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>' }]);
  for (const op of [del(1), { op: 'delete_columns', at: 'A', count: 1 }]) {
    const { sheet } = await edit(src, op);
    assert.match(sheet, /<c r="A1" s="\d+"><v>77<\/v><\/c>/);
  }
});

test('_xlfn. 접두사: NETWORKDAYS.INTL·WORKDAY.INTL에는 붙이지 않는다', () => {
  assert.equal(fileFormula('NETWORKDAYS.INTL(A1,B1)+WORKDAY.INTL(A1,3)+XLOOKUP(1,A:A,B:B)'), 'NETWORKDAYS.INTL(A1,B1)+WORKDAY.INTL(A1,3)+_xlfn.XLOOKUP(1,A:A,B:B)');
});

// 실제 Excel이 저장한 것 (행). 열은 같은 뜻으로 옮긴 것
const flip = (s) => s.replace(/(\$?)([A-Z]+)(\$?)(\d+)/g, (_m, a, c, b, r) => `${b}${'ABCDEFGHIJKLMN'[r - 1]}${a}${'ABCDEFGHIJKLMN'.indexOf(c) + 1}`);
const N3 = [
  ['delete', 1, 1, ['C2:C9 $A1<>$A2', 'C1 #REF!<>$A1'], ['E2:E9 E2>E1', 'E1 E1>#REF!']],
  ['delete', 2, 1, ['C3:C9 $A2<>$A3', 'C2 #REF!<>$A2'], ['E3:E9 E3>E2', 'E2 E2>#REF!']],
  ['delete', 3, 1, ['C2 C4:C9 $A1<>$A2', 'C3 #REF!<>$A3'], ['E2 E4:E9 E2>E1', 'E3 E3>#REF!']],
  ['delete', 2, 2, ['C3:C8 $A2<>$A3', 'C2 #REF!<>$A2'], ['E3:E8 E3>E2', 'E2 E2>#REF!']],
  ['insert', 2, 1, ['C4:C11 $A3<>$A4', 'C3 $A1<>$A3'], ['E4:E11 E4>E3', 'E3 E3>E1']],
];
const esc = (s) => s.replace(/</g, '&lt;').replace(/>/g, '&gt;'); const unesc = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>');
const cfOf = (x) => [...x.matchAll(/<conditionalFormatting[^>]*sqref="([^"]*)"[^>]*>([\s\S]*?)<\/conditionalFormatting>/g)].flatMap((m) => [...m[2].matchAll(/<formula>([^<]*)</g)].map((f) => `${m[1]} ${unesc(f[1])}`)).sort();
const dvOf = (x) => [...x.matchAll(/<dataValidation [^>]*sqref="([^"]*)"[^>]*>\s*<formula1>([^<]*)</g)].map((m) => `${m[1]} ${unesc(m[2])}`).sort();
const ruled = (cf, dv, data = rows(12, (r) => row(r, ...'ABCDEFGHIJKL'.split('').map((c) => num(`${c}${r}`, r))))) => book([{ name: 'S', data,
  after: cf.map(([ref, f], i) => `<conditionalFormatting sqref="${ref}"><cfRule type="expression" priority="${i + 1}"><formula>${esc(f)}</formula></cfRule></conditionalFormatting>`).join('')
    + (dv.length ? `<dataValidations count="${dv.length}">${dv.map(([ref, f]) => `<dataValidation type="custom" sqref="${ref}"><formula1>${esc(f)}</formula1></dataValidation>`).join('')}</dataValidations>` : '') }]);

test('조건부 서식·입력 제한이 옆 칸을 볼 때: 그 칸이 없어진 셀만 갈라내고 나머지 규칙은 산다 (Excel과 같다)', async () => {
  for (const [op, at, count, cf, dv] of N3) {
    let e = await edit(await ruled([['C2:C10', '$A1<>$A2']], [['E2:E10', 'E2>E1']]), { op: `${op}_rows`, at, count });
    assert.deepEqual([cfOf(e.sheet), dvOf(e.sheet)], [[...cf].sort(), [...dv].sort()], `${op} 행 ${at} ${count}`);
    e = await edit(await ruled([[flip('C2:C10'), flip('$A1<>$A2')]], [[flip('E2:E10'), flip('E2>E1')]]), { op: `${op}_columns`, at: 'ABC'[at - 1], count });
    assert.deepEqual([cfOf(e.sheet), dvOf(e.sheet)], [cf.map(flip).sort(), dv.map(flip).sort()], `${op} 열 ${at} ${count}`);
  }
});

test('갈라진 규칙: 여러 범위·전체 열·범위 참조·고정 주소, 다른 시트를 보는 규칙', async () => {
  // 떨어진 범위 둘, 두 규칙 가운데 하나만 갈라진다
  let e = await edit(await ruled([['C2:C5 F7:G9', '$A1<>$A2'], ['C2:C5 F7:G9', 'C2>3']], []), del(4));
  assert.deepEqual(cfOf(e.sheet), ['C2:C3 F6:G8 $A1<>$A2', 'C2:C4 F6:G8 C2>3', 'C4 #REF!<>$A4']);
  // 왼쪽 위 칸이 다른 무리로 갈라져도 열 기준이 맞는다
  e = await edit(await ruled([['C2:C3 F3:F6', 'C1<>C2']], []), del(2));
  assert.deepEqual(cfOf(e.sheet), ['C2 F2 #REF!<>C2', 'F3:F5 F2<>F3']);
  // 열 전체: 끝까지 남는다
  e = await edit(await ruled([['A1:A1048576', 'A1=$C$3']], [['B2:B1048576', 'B2<>B1']]), del(3));
  assert.deepEqual([cfOf(e.sheet), dvOf(e.sheet)], [['A1:A1048576 A1=#REF!'], ['B2 B4:B1048575 B2<>B1', 'B3 B3<>#REF!']]);
  e = await edit(await ruled([['A1:A1048576', '$C1>$C2']], []), ins(1));
  assert.deepEqual(cfOf(e.sheet), ['A1:A1048576 $C1>$C2']);
  // 범위 참조는 줄어들 뿐이고, 위에서부터 더하는 꼴은 칸마다 맞다
  e = await edit(await ruled([['C2:C10', 'SUM($A$1:$A1)>5'], ['D4:D10', 'SUM(A2:A4)>5']], []), del(5));
  const cf = cfOf(e.sheet); const at = (c, col) => { for (const x of cf) { const [, refs, f] = /^((?:[A-Z]+\d+(?::[A-Z]+\d+)? )+)(.*)$/.exec(x); const areas = refs.trim().split(' ').map((a) => /([A-Z]+)(\d+)(?::[A-Z]+(\d+))?/.exec(a)); const hit = areas.find((a) => a[1] === col && c >= Number(a[2]) && c <= Number(a[3] ?? a[2])); if (hit) return _formula.slideFormula(f, c - Math.min(...areas.map((a) => Number(a[2]))), 0); } return null; };
  assert.deepEqual([2, 4, 5, 9].map((r) => at(r, 'C')), ['SUM($A$1:$A1)>5', 'SUM($A$1:$A3)>5', 'SUM($A$1:$A4)>5', 'SUM($A$1:$A8)>5']);
  assert.deepEqual([4, 5, 6, 7, 9].map((r) => at(r, 'D')), ['SUM(A2:A4)>5', 'SUM(A4:A5)>5', 'SUM(A5:A6)>5', 'SUM(A5:A7)>5', 'SUM(A7:A9)>5']);
  // 다른 시트의 규칙이 이 시트의 같은 줄을 볼 때
  const two = await book([{ name: 'S', data: rows(8, (r) => row(r, num(`A${r}`, r))) }, { name: 'T', data: rows(8, (r) => row(r, num(`A${r}`, r))), after: '<conditionalFormatting sqref="A2:A8"><cfRule type="expression" priority="1"><formula>S!A2&gt;3</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="custom" sqref="B2:B8"><formula1>S!A2&gt;3</formula1></dataValidation></dataValidations>' }]);
  e = await edit(two, { ...del(4), sheet: 'S' }); const t = await e.part('xl/worksheets/sheet2.xml');
  assert.deepEqual([cfOf(t), dvOf(t)], [['A2:A3 S!A2>3', 'A4 S!#REF!>3', 'A5:A8 S!A4>3'], ['B2:B3 S!A2>3', 'B4 S!#REF!>3', 'B5:B8 S!A4>3']]);
});

test('수식: 시트 이름이 뒤 주소에만 있는 범위 (A2:S!B5)', () => {
  const f = (x, op) => _formula.shiftFormula(x, 'S', 'S', op);
  assert.equal(f('SUM(A2:S!B5)', _formula.mover('row', 1, 2, false)), 'SUM(A4:S!B7)');
  assert.equal(f('SUM(A2:S!B5)', _formula.mover('row', 2, 1, true)), 'SUM(A2:S!B4)');
  assert.equal(f('SUM($A$2:S!$B$5)+Q1:Sheet3!A1', _formula.mover('row', 5, 1, true)), 'SUM($A$2:S!$B$4)+Q1:Sheet3!A1');
  assert.equal(f('SUM(Jan:S!B5)', _formula.mover('row', 1, 1, false)), 'SUM(Jan:S!B5)', '여러 시트에 걸친 범위는 그대로');
});

test('표의 데이터 행을 모두 지울 때: 한 줄은 남겨 내용만 비운다 → 필터·규칙·바깥 수식이 산다', async () => {
  const data = row(1, str('A1', '이름'), str('B1', '값'), str('D1', '옆')) + rows(3, (r) => row(r + 1, str(`A${r + 1}`, `n${r}`), num(`B${r + 1}`, r, 4), num(`D${r + 1}`, r)));
  const after = '<conditionalFormatting sqref="B2:B4"><cfRule type="expression" priority="1"><formula>B2&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="custom" sqref="A2:A4"><formula1>LEN(A2)&gt;0</formula1></dataValidation></dataValidations>';
  const e = await edit(await book([{ name: 'S', data: data + row(6, fml('B6', 'SUM(B2:B4)'), fml('C6', 'A2')), after, tables: [table(1, '표1', 'A1:B4', ['이름', '값'])] }]), del(2, 3));
  assert.match(await e.part('xl/tables/table1.xml'), /ref="A1:B2"[\s\S]*<autoFilter ref="A1:B2"/);
  assert.deepEqual([cfOf(e.sheet), dvOf(e.sheet)], [['B2 B2>1'], ['A2 LEN(A2)>0']]);
  assert.match(e.sheet, /<c r="B4"[^>]*><f>SUM\(B2\)<\/f>|<c r="B4"[^>]*><f>SUM\(B2:B2\)<\/f>/); assert.match(e.sheet, /<c r="C4"[^>]*><f>A2<\/f>/);
  assert.doesNotMatch(e.sheet, /<c r="[ABD]2"[^>]*[^/]>(?!<\/c>)/, '내용은 비운다');
  // 요약 행이 있는 표
  const total = table(1, '표1', 'A1:B5', ['이름', '값']).replace('totalsRowShown="0"', 'totalsRowCount="1"').replace('autoFilter ref="A1:B5"', 'autoFilter ref="A1:B4"');
  for (const [d, n] of [[data, 3]]) {
    const t = await edit(await book([{ name: 'S', data: d + row(5, str('A5', '합계')), after, tables: [total] }]), del(2, n));
    assert.match(await t.part('xl/tables/table1.xml'), /ref="A1:B3"[\s\S]*<autoFilter ref="A1:B2"/); assert.deepEqual(cfOf(t.sheet), ['B2 B2>1']);
  }
  // 한 줄뿐인 표, 그 줄에 걸린 배열 수식
  const one = await edit(await book([{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '값')) + row(2, str('A2', 'n'), fml('B2', '1+1', 2, ' t="array" ref="B2"')), tables: [table(1, '표1', 'A1:B2', ['이름', '값'])] }]), del(2));
  assert.match(await one.part('xl/tables/table1.xml'), /ref="A1:B2"/); assert.doesNotMatch(one.sheet, /<f/);
});

test('add_table: TRUE·FALSE는 표 이름으로 쓸 수 없다', async () => {
  const src = await book([{ name: 'S', data: row(1, str('A1', 'a')) + row(2, num('A2', 1)) }]);
  for (const name of ['TRUE', 'false', 'True']) await refused(src, { op: 'add_table', range: 'A1:A2', name }, /표 이름으로 쓸 수 없습니다/);
  await edit(src, { op: 'add_table', range: 'A1:A2', name: 'TRUE1a' });
});
