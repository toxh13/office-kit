// 한글이 저장한 서식의 모양: 안내문이 문서에 글로 든 누름틀, 이름 없는 누름틀과 다른 필드, 이름 있는 표 칸, 겹친 누름틀, 색인·형광펜·숨은 설명
// (한글에 딸려 오는 문서는 저장소에 넣을 수 없어 같은 모양을 도우미로 짓는다)
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { Hwp } from '../src/core/hwp.mjs';
import { hwpParagraphs } from '../src/core/hwprecords.mjs';
import { fillFields, listFields, replaceText } from '../src/core/index.mjs';
import { planMerge, runMerge } from '../src/core/merge.mjs';
import { applyHwpOp } from '../src/mcp/tools/hwp.mjs';
import { append, autoNum, field, guided, hidden, indexMark, makeHwpx, marked, memo, p, t, table } from './helpers/hwpx.mjs';
import { linesIn } from './helpers/hwprandom.mjs';
import { tempDir } from './helpers/fixtures.mjs';

const tmp = tempDir('officekit-guide-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' }; const GUIDE = '이곳을 마우스로 누르고 내용을 입력하세요.';
const g = (name) => guided(name, GUIDE);
let n = 0;
const make = async (ext, ...paras) => {
  const file = tmp.path(`src${++n}`);
  await makeHwpx(`${file}.hwpx`, { image: true, edit: append(...paras.map((x) => p(x))) });
  if (ext === 'hwpx') return `${file}.hwpx`;
  const h = Hwp.open(`${file}.hwpx`);
  try { return h.save(`${file}.hwp`); } finally { h.close(); }
};
const out = (src, ext = src.slice(src.lastIndexOf('.') + 1)) => tmp.path(`out${++n}.${ext}`);
/** 누름틀이 든 문단들 */
const lines = (file) => linesIn(file).filter((x) => x.includes('['));
const fill = async (src, values, ext) => { const f = out(src, ext); const r = await fillFields(src, values, { ...FILE, output: f }); return [lines(f), r]; };
const swap = async (src, pairs) => { const f = out(src); const r = await replaceText(src, Object.entries(pairs), { ...FILE, output: f }); return [lines(f), r]; };

for (const ext of ['hwpx', 'hwp']) {
  test(`${ext}: 안내문이 든 누름틀은 비어 있는 누름틀이다 — 채우면 안내문이 값으로 바뀐다`, async () => {
    for (const [name, body, values, want] of [
      ['하나', t('1. 성명: ') + g('성명'), { 성명: '김철수' }, '1. 성명: [성명김철수]'],
      ['둘', g('A') + t(' / ') + g('B') + t(' 끝'), { A: '갑', B: '을' }, '[A갑] / [B을] 끝'],
      ['하나만', g('A') + t(' / ') + g('B') + t(' 끝'), { B: '을' }, `[A${GUIDE}] / [B을] 끝`],
      ['뒤의 도장', t('성명: ') + g('성명') + t(' (인)') + '<pic/>', { 성명: '김철수' }, '성명: [성명김철수] (인)P'],
      ['앞의 도장', '<pic/>' + t('성명: ') + g('성명') + t(' / 끝'), { 성명: '김철수' }, 'P성명: [성명김철수] / 끝'],
      ['색인 뒤', t('성명') + indexMark('색인') + t(': ') + g('성명') + t(' / 끝'), { 성명: '김철수' }, '성명I: [성명김철수] / 끝'],
    ]) {
      const [got, r] = await fill(await make(ext, body), values);
      assert.deepEqual([got.map((x) => x.replaceAll('I', '')), r.refused ?? []], [[want.replaceAll('I', '')], []], name);
    }
    const [got] = await fill(await make(ext, t('1. ') + g('성명'), table(t('주소: ') + g('주소'))), { 성명: '김철수', 주소: '서울' });
    assert.deepEqual(got, ['1. [성명김철수]', '주소: [주소서울]'], '표 칸');
  });

  test(`${ext}: 안내문이 든 누름틀 곁의 글을 바꿔도 안내문·누름틀·도장은 제자리이고, 이어서 채울 수 있다`, async () => {
    for (const [name, body, pairs, want, then] of [
      ['사이', g('A') + t(' / ') + g('B') + t(' 끝'), { ' / ': ' — ' }, `[A${GUIDE}] — [B${GUIDE}] 끝`, '[A값] — [B값] 끝'],
      ['앞', t('성명: ') + g('A') + t(' (인)') + '<pic/>', { 성명: '신청인 이름' }, `신청인 이름: [A${GUIDE}] (인)P`, '신청인 이름: [A값] (인)P'],
      ['도장 뒤', '<pic/>' + t('성명: ') + g('A') + t(' / 끝'), { 성명: '이름', 끝: '마침' }, `P이름: [A${GUIDE}] / 마침`, 'P이름: [A값] / 마침'],
    ]) {
      const src = await make(ext, body); const [got, r] = await swap(src, pairs);
      assert.deepEqual([got, r.refused ?? []], [[want], []], name);
      const mid = out(src); await replaceText(src, Object.entries(pairs), { ...FILE, output: mid });
      assert.deepEqual((await fill(mid, { A: '값', B: '값' }))[0], [then], `${name} · 이어서 채우기`);
    }
  });

  test(`${ext}: 메일 머지와 hwp_edit도 안내문이 든 누름틀을 채운다`, async () => {
    const src = await make(ext, t('성명: ') + g('성명') + t(' (인)') + '<pic/>');
    const plan = await planMerge({ template: src, roster: { columns: ['성명'], rows: [{ line: 2, values: ['김철수'] }, { line: 3, values: ['이영희'] }] }, outDir: tmp.path(`merge${++n}`) });
    const { results } = await runMerge(plan);
    assert.deepEqual(results.map((r) => [r.status, r.notes, lines(r.out)]), [['ok', [], ['성명: [성명김철수] (인)P']], ['ok', [], ['성명: [성명이영희] (인)P']]]);
    const h = Hwp.open(src); const f = out(src);
    try { applyHwpOp(h, { op: 'fill', values: { 성명: '박' } }); h.save(f); } finally { h.close(); }
    assert.deepEqual(lines(f), ['성명: [성명박] (인)P']);
  });

  test(`${ext}: 겹친 누름틀은 바깥 값이 안쪽을 덮으면 안쪽을 채웠다고 하지 않는다`, async () => {
    const src = await make(ext, t('가 ') + field('밖', field('안', t('옛'))) + t(' 끝'));
    for (const [values, line, filled, left] of [
      [{ 안: '작은값', 밖: '큰값' }, '가 [밖[안큰값]] 끝', '밖', '안'],
      [{ 밖: '큰값', 안: '작은값' }, '가 [밖[안작은값]] 끝', '안', '밖'],
    ]) {
      const [got, r] = await fill(src, values);
      assert.deepEqual([got, r.filled, r.refused.map((x) => x.label)], [[line], [filled], [`${left} (겹친 다른 누름틀의 값으로 바뀜)`]]);
    }
  });

  test(`${ext}: 이름 없는 필드는 목록에서 빼고, 옛 형식 누름틀은 안내문을 이름으로, 이름 있는 표 칸은 그 이름으로 채운다`, async () => {
    const src = await make(ext, t('부서: ') + field('', t('부서를 쓰세요'), 'CLICK_HERE', '부서를 쓰세요;') + t(' 끝'),
      field('', t('12'), 'FORMULA', '=SUM(A1);') + t(' ') + field('', t('2026'), 'DATE', 'x;') + t(' ') + g(''),
      table(t('옛 값')).replace('name=""', 'name="신청일"'));
    assert.deepEqual((await listFields(src)).map((f) => f.name).sort(), ['부서를 쓰세요', '신청일', GUIDE].sort());
    const f = out(src); const r = await fillFields(src, { '부서를 쓰세요': '총무', 신청일: '1월 2일', [GUIDE]: '값' }, { ...FILE, output: f });
    assert.deepEqual([linesIn(f).slice(-4), r.missing, r.refused ?? []], [['부서: [총무] 끝', '[12] [2026] [값]', 'T', '1월 2일'], [], []]);
  });
}

test('hwpx: 숨은 설명·형광펜·메모와 한 문단에 있어도 값은 누름틀 안에 들어가고 나머지는 제자리다', async () => {
  for (const [name, body, filled, swapped] of [
    ['숨은 설명', t('성명: ') + hidden('숨') + field('A', t('값')) + t(' / 끝'), '성명: H[A김철수] / 끝', '이름표: H[A값] / 끝'],
    ['형광펜', marked('성명') + t(': ') + field('A', '') + t(' / 끝'), '성명: [A김철수] / 끝', '이름표: [A] / 끝'],
    ['앞의 메모', memo('적어 둔 말', '참고') + t(' 성명: ') + field('A', '') + t(' / 끝'), '[참고] 성명: [A김철수] / 끝', '[참고] 이름표: [A] / 끝'],
    ['뒤의 메모', t('성명: ') + field('A', '') + t(' / ') + memo('적어 둔 말', '참고') + t(' 끝'), '성명: [A김철수] / [참고] 끝', '이름표: [A] / [참고] 끝'],
  ]) {
    const src = await make('hwpx', body); const [a, r] = await fill(src, { A: '김철수' }); const [b, q] = await swap(src, { 성명: '이름표' });
    assert.deepEqual([a, r.refused ?? [], b, q.count, q.refused ?? []], [[filled], [], [swapped], 1, []], name);
  }
});

test('hwp로 옮기며 빠지거나 밀리는 것은 알리고, 그대로인 문서에는 아무 말도 하지 않는다', async () => {
  const note = async (body) => { const h = Hwp.open(await make('hwpx', body)); try { return h.lossNote('x.hwp'); } finally { h.close(); } };
  assert.equal(await note(t('성명: ') + g('A') + t(' (인)') + '<pic/>'), '');
  assert.match(await note(memo('적어 둔 말', '참고') + t(' 성명: ') + field('A', '')), /^메모 1개는 [^/]*$/);
  assert.match(await note(marked('성명') + t(': ') + field('A', '') + t(' / 끝')), /^문단 1개는 \.hwp로 옮기며/);
  // 엔진은 글을 고친 .hwp의 메모도 쓰지 못한다
  const src = await make('hwp', memo('적어 둔 말', '참고') + t(' 성명: ') + field('A', ''));
  const [got, r] = await fill(src, { A: '김철수' });
  assert.deepEqual([got, r.refused ?? []], [['[참고] 성명: [A김철수]'], []]); assert.match(r.note, /^메모는 옮기지 못해/);
  // .hwp의 메모는 .hwpx로 옮겨도 비므로, 그렇게 하라고 권하지 않고 옮길 때도 알린다
  assert.doesNotMatch(r.note, /hwpx로 저장/); assert.match(r.note, /한글에서 직접/);
  const kept = await make('hwp', memo('적어 둔 말', '참고') + t(' 끝')); const h = Hwp.open(kept);
  try { assert.match(h.lossNote('x.hwpx'), /^메모는 .*한글에서 직접/); assert.equal(h.lossNote('x.hwp'), ''); assert.equal(h.lossNote('x.pdf'), ''); } finally { h.close(); }
  const x = Hwp.open(await make('hwpx', memo('적어 둔 말', '참고') + t(' 끝')));
  try { assert.equal(x.lossNote('y.hwpx'), ''); assert.match(x.lossNote('y.hwp'), /hwpx로 저장/); } finally { x.close(); }
});

test('그대로 둔 문단에서 찾은 글이 겹치면 한 번만 센다', async () => {
  const src = await make('hwp', field('A', t('값')) + '<pic/>' + t('홍길동 ') + autoNum() + field('B', '') + t(' 끝'));
  const [, r] = await swap(src, { 홍길: 'ㄱ', 길동: 'ㄴ' });
  assert.deepEqual(r.refused.map((x) => [x.name, x.count]), [['홍길', 1]]);
});

test('hwpParagraphs: .hwp의 글·누름틀·안내문·개체를 파일에 적힌 차례대로 읽는다', async () => {
  const q = hwpParagraphs(readFileSync(await make('hwp', t('성명: ') + g('A') + t(' (인)') + '<pic/>'))).find((x) => x.toks.some((y) => y.mark));
  assert.equal(q.toks.map((x) => x.c ?? (x.mark ? { Begin: `[${x.name}`, End: ']' }[x.mark] : `{${x.kind}}`)).join(''), `성명: [A${GUIDE}] (인){gso}`);
  assert.equal(q.toks.filter((x) => x.hint).length, [...GUIDE].length);
});
