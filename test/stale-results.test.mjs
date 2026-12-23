// 값을 고친 명단: 저장돼 있던 옛 계산 결과(0·FALSE·빈 글도)가 채운 문서에 들어가면 안 된다
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { excelEdit } from '../src/core/excel.mjs';
import { createDocument, fillFields, readDocument, replaceText, setCells } from '../src/core/index.mjs';
import { planMerge, readRoster } from '../src/core/merge.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { fml, makeXlsx, num, row, str, zipPart } from './helpers/xlsx-raw.mjs';

const tmp = tempDir(); after(() => tmp.cleanup());
let seq = 0; const at = (x) => tmp.path(`${++seq}.${x}`);
const EXCEL = { wbAfter: '<calcPr calcId="191029"/>' };
const typed = (r, f, t, v) => `<c r="${r}" t="${t}"><f>${f}</f><v>${v}</v></c>`;
const HEAD = ['이름', '수량', '단가', '금액', '완납', '비고', '오류', '합'];
const head = (r = 1) => row(r, ...HEAD.map((t, i) => str(`${'ABCDEFGH'[i]}${r}`, t)));
/** 수량 0인 줄: 금액 0, 완납 FALSE, 비고 '', 오류 #DIV/0!, 합 5000 */
const list = (more = [], opts = EXCEL) => makeXlsx(at('xlsx'), [{ name: '명단', data: head() + row(2, str('A2', '{{누구}}'), num('B2', 0), num('C2', 5000), fml('D2', 'B2*C2', 0), typed('E2', 'B2>5', 'b', 0), typed('F2', 'IF(B2>5,"많음","")', 'str', ''), typed('G2', 'C2/B2', 'e', '#DIV/0!'), fml('H2', 'B2+C2', 5000)) }, ...more], opts);
const edit = async (src, ops) => { const out = at('xlsx'); await excelEdit(src, [].concat(ops), { output: out, engine: 'file' }); return out; };
let template;
const plan = async (roster, sheet) => { template ??= await (async () => { const t = at('docx'); await createDocument(t, HEAD.map((h) => `{{${h}}}`).join(' ')); return t; })(); return planMerge({ template, roster: await readRoster(roster, { sheet }), outDir: tmp.path('out') }); };
const stops = async (file, cells, note, sheet) => assert.rejects(plan(file, sheet), (e) => e.code === 'NOT_CALCULATED' && e.message.includes(`${cells}칸`), note);

test('파일 엔진으로 값을 고치면 저장된 결과를 0·FALSE·빈 글·오류까지 모두 비우고, 채우기는 멈춘다', async () => {
  const two = [{ name: '둘째', data: row(1, num('A1', 1)) }];
  for (const [name, ops] of Object.entries({
    set_cells: { op: 'set_cells', sheet: '명단', cells: { B2: 10 } }, set_range: { op: 'set_range', sheet: '명단', range: 'B2', values: [[10]] },
    clear: { op: 'clear', sheet: '명단', range: 'C2' }, insert_rows: { op: 'insert_rows', sheet: '명단', at: 2 }, delete_sheet: { op: 'delete_sheet', sheet: '둘째' },
    insert_columns: { op: 'insert_columns', sheet: '명단', at: 'I' }, rename_sheet: { op: 'rename_sheet', sheet: '명단', name: '새 명단' },
  })) {
    const out = await edit(await list(two), ops);
    await stops(out, 5, name);
    assert.doesNotMatch(await zipPart(out, 'xl/worksheets/sheet1.xml'), /<\/f><v/, name);
  }
});

test('셀 쓰기·바꾸기·칸 채우기: 저장된 결과를 모두 비운다', async () => {
  const src = await list();
  for (const [name, run] of Object.entries({
    setCells: (output) => setCells(src, { B2: 10 }, { output, engine: 'file' }),
    replace: (output) => replaceText(src, [['누구', '홍']], { output, engine: 'file' }),
    fill: (output) => fillFields(src, { 누구: '홍' }, { output, engine: 'file' }),
  })) { const out = at('xlsx'); const r = await run(out); await stops(out, 5, name); assert.match(r.note, /옛 결과를 비웠습니다/, name); }
  // 비운 결과가 없으면 말하지 않는다
  const plain = await makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '이름')) }], EXCEL);
  for (const r of [await setCells(plain, { B2: 1 }, { output: at('xlsx'), engine: 'file' }), await replaceText(plain, [['이름', '성명']], { output: at('xlsx'), engine: 'file' }), await replaceText(src, [['없는 말', '홍']], { output: at('xlsx'), engine: 'file' })]) assert.equal(r.note, undefined);
  const cli = spawnSync(process.execPath, ['src/cli.mjs', 'cells', src, '{"B2":10}', '-o', at('xlsx'), '--engine', 'file'], { encoding: 'utf8', cwd: new URL('..', import.meta.url), env: { ...process.env, OFFICEKIT_USER_DATA: tmp.path('user') } });
  assert.match(cli.stdout, /참고: .*옛 결과를 비웠습니다/, cli.stderr);
});

test('값을 바꾸지 않는 작업 뒤에는 결과가 그대로다 (0·FALSE·빈 글도)', async () => {
  const src = await list([{ name: '둘째', data: row(1, num('A1', 1)) }]); const was = (await readRoster(src)).rows;
  assert.deepEqual(was[0].values, ['{{누구}}', '0', '5000', '0', 'FALSE', '', '#DIV/0!', '5000']);
  for (const op of [{ op: 'format', sheet: '명단', range: 'A1:H1', bold: true }, { op: 'freeze', sheet: '명단', cell: 'A2' }, { op: 'add_sheet', name: '셋째' }]) {
    const out = await edit(src, op); assert.deepEqual((await readRoster(out)).rows, was, op.op); await plan(out);
  }
  // 함께 쓰는 수식
  const shared = await makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '금액')) + row(2, num('A2', 0), '<c r="B2"><f t="shared" si="0" ref="B2:B3">A2*2</f><v>0</v></c>') + row(3, num('A3', 0), '<c r="B3"><f t="shared" si="0"/><v>0</v></c>') }], EXCEL);
  assert.deepEqual((await readRoster(await edit(shared, { op: 'format', range: 'A1', bold: true }))).rows.map((r) => r.values), [['0', '0'], ['0', '0']]);
  assert.deepEqual((await readRoster(await edit(shared, { op: 'set_cells', cells: { A2: 3 } }))).rows.map((r) => r.pending?.length), [1, 1]);
});

test('결과가 여러 칸에 놓이는 수식(배열·데이터 표): 옆 칸의 옛 값도 남지 않는다', async () => {
  const spill = (f) => makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '수량'), str('C1', '금액')) + row(2, str('A2', '가'), num('B2', 1), `<c r="C2">${f}<v>5</v></c>`) + row(3, str('A3', '나'), num('B3', 2), num('C3', 10)) + row(4, num('C4', 15)) + row(6, str('A6', '끝'), num('C6', 7)) }], EXCEL);
  for (const f of ['<f t="array" ref="C2:C4">B2:B4*5</f>', '<f t="dataTable" ref="C2:C4" dt2D="0" dtr="0" r1="B2"/>']) {
    const src = await spill(f);
    assert.deepEqual((await readRoster(src)).rows.map((r) => r.values[2]), ['5', '10', '15', '7']);
    const ways = [async (output) => setCells(src, { B3: 9 }, { output, engine: 'file' })];
    if (f.includes('array')) ways.push(async (output) => excelEdit(src, [{ op: 'set_cells', cells: { B3: 9 } }], { output, engine: 'file' }));
    for (const way of ways) {
      const out = at('xlsx'); await way(out);
      const r = await readRoster(out);
      assert.deepEqual(r.rows.map((x) => [x.line, x.values[2], x.pending?.map((p) => p.cell).join()]), [[2, '', 'C2'], [3, '', 'C3'], [4, '', 'C4'], [6, '7', undefined]], f);
      assert.doesNotMatch(await zipPart(out, 'xl/worksheets/sheet1.xml'), /<c r="C[234]"[^>]*>(?:(?!<\/c>).)*<v>/);
      const text = JSON.stringify(await readDocument(out, { engine: 'file' })); assert.doesNotMatch(text, /\b1[05]\b/, '읽기에도 옛 값이 없다');
    }
  }
});

test('숨긴 줄·시트 순서에 따라 달라지는 수식: 거르기 풀기·시트 옮기기 뒤에 비운다', async () => {
  const src = await makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '값'), str('D1', '보이는 합')) + [2, 3, 4].map((r) => row(r, str(`A${r}`, `n${r}`), num(`B${r}`, r), ...(r === 2 ? [fml('D2', 'SUBTOTAL(109,B2:B4)', 6)] : []))).join('').replace('<row r="3"', '<row r="3" hidden="1"'), after: '<autoFilter ref="A1:B4"><filterColumn colId="1"><filters><filter val="2"/><filter val="4"/></filters></filterColumn></autoFilter>' }, { name: 'T', data: row(1, num('A1', 1)) }, { name: 'U', data: row(1, str('A1', '합')) + row(2, fml('A2', 'SUM(S:T!B2)', 2)) }], EXCEL);
  const pending = async (file, sheet) => (await readRoster(file, { sheet })).rows.flatMap((r) => r.pending ?? []).map((p) => p.cell).join();
  assert.equal(await pending(await edit(src, { op: 'format', sheet: 'S', range: 'A1', bold: true }), 'S'), '');
  assert.equal(await pending(await edit(src, { op: 'autofilter', sheet: 'S', range: null }), 'S'), 'D2');
  assert.equal(await pending(await edit(src, { op: 'move_sheet', sheet: 'T', position: 3 }), 'U'), 'A2');
  assert.equal(await pending(await edit(src, { op: 'row_height', sheet: 'S', rows: '4', height: 0 }), 'S'), 'D2', '높이 0은 숨긴 줄');
});

test('보이는 줄이 그대로면 SUBTOTAL의 맞는 결과를 비우지 않는다: 행 높이·새 필터·시트 추가와 옮기기', async () => {
  const src = await makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '값')) + row(2, str('A2', '가'), num('B2', 2)) + row(3, str('A3', '나'), num('B3', 3)).replace('<row', '<row hidden="1"') + row(4, str('A4', '합'), fml('B4', 'SUBTOTAL(109,B2:B3)', 2)) }, { name: 'T', data: row(1, num('A1', 1)) }], EXCEL);
  const was = (await readRoster(src, { sheet: 'S' })).rows;
  for (const op of [{ op: 'row_height', sheet: 'S', rows: '1:3', height: 30 }, { op: 'row_height', sheet: 'S', rows: '1', height: 'auto' }, { op: 'autofilter', sheet: 'S', range: 'A1:B3' }, { op: 'add_sheet', name: '새' }, { op: 'move_sheet', sheet: 'T', position: 1 }]) {
    assert.deepEqual((await readRoster(await edit(src, op), { sheet: 'S' })).rows, was, JSON.stringify(op));
  }
});

test('전에 이 엔진이 고친 파일(계산 번호 171027)에 남은 0·FALSE도 믿지 않는다', async () => {
  await stops(await list([], { wbAfter: '<calcPr calcId="171027" fullCalcOnLoad="1"/>' }), 2);
  await plan(await list([], { wbAfter: '<calcPr calcId="171027"/>' })); // Excel이 저장한 것
});

test('참·거짓을 글로 적은 칸(<v>false</v>)을 거꾸로 읽지 않는다', async () => {
  const src = await makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '가'), str('B1', '나')) + row(2, typed('A2', '1>2', 'b', 'false'), '<c r="B2" t="b"><v>true</v></c>') }], EXCEL);
  assert.deepEqual((await readRoster(src)).rows[0].values, ['FALSE', 'TRUE']);
  const out = await edit(src, { op: 'format', range: 'A1', bold: true }); assert.deepEqual((await readRoster(out)).rows[0].values, ['FALSE', 'TRUE']);
});

test('배열 수식이 놓인 칸 하나에 쓴 값은 말없이 사라지지 않는다: 거절한다', async () => {
  const PART = /배열 수식 C2:C3의 일부만 바꿀 수 없습니다/;
  const book = (f, c3 = num('C3', 10)) => makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '이름'), num('B1', 1), str('C1', '금액')) + row(2, str('A2', '{{누구}}'), num('B2', 1), `<c r="C2"${/ cm/.test(f) ? ' cm="1"' : ''}>${f.replace(' cm', '')}<v>5</v></c>`) + row(3, str('A3', '나'), num('B3', 2), c3) }], EXCEL);
  const ARRAY = '<f t="array" ref="C2:C3">B2:B3*5</f>';
  const src = await book(ARRAY); const xml = (out) => zipPart(out, 'xl/worksheets/sheet1.xml');
  for (const op of [{ op: 'set_cells', cells: { C3: 999 } }, { op: 'set_range', range: 'B3', values: [[1, 2]] }, { op: 'clear', range: 'C3:D9' }, { op: 'set_cells', cells: { C3: '=1+1' } }]) await assert.rejects(edit(src, op), PART, op.op);
  for (const f of [ARRAY, '<f t="array" ref="C2:C3" cm>B2:B3*5</f>', '<f t="dataTable" ref="C2:C3" dt2D="0" dtr="0" r1="B1"/>']) {
    const from = await book(f); const out = at('xlsx');
    await assert.rejects(setCells(from, { A3: '다', C3: 999 }, { output: out, engine: 'file' }), PART, f);
    await setCells(from, { D3: 1, C4: 2 }, { output: out, engine: 'file' });
  }
  // 전체나 첫 칸을 쓰거나 지우는 것, 서식만 지우는 것은 그대로 된다
  for (const [op, c3] of [[{ op: 'set_cells', cells: { C2: 1, C3: 999 } }, '999'], [{ op: 'set_range', range: 'C2', values: [[1], [999]] }, '999'], [{ op: 'clear', range: 'C2:C3' }, ''], [{ op: 'set_cells', cells: { C2: 1 } }, '10'], [[{ op: 'clear', range: 'C2' }, { op: 'set_cells', cells: { C3: 999 } }], '999']]) {
    const out = await edit(src, op); assert.equal((await readRoster(out)).rows.find((r) => r.line === 3).values[2], c3, JSON.stringify(op)); assert.doesNotMatch(await xml(out), /t="array"/);
  }
  assert.match(await xml(await edit(src, { op: 'clear', range: 'C3', what: 'formats' })), /t="array"/);
  // 바꾸기·칸 채우기
  for (const c3 of [str('C3', '{{누구}}'), '<c r="C3" t="s"><v>0</v></c>']) {
    const from = await makeXlsx(at('xlsx'), [{ name: 'S', data: row(1, str('A1', '이름')) + row(2, str('A2', '{{이름}}'), `<c r="C2">${ARRAY}<v>5</v></c>`) + row(3, num('B3', 1), c3) }], { ...EXCEL, parts: { 'xl/sharedStrings.xml': '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>{{누구}}</t></si></sst>' } });
    for (const run of [(output) => replaceText(from, [['{{누구}}', '홍']], { output, engine: 'file' }), (output) => fillFields(from, { 누구: '홍' }, { output, engine: 'file' })]) await assert.rejects(run(at('xlsx')), PART);
    assert.equal((await replaceText(from, [['{{이름}}', '홍']], { output: at('xlsx'), engine: 'file' })).count, 1);
  }
});
