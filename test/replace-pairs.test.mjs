// 여러 쌍을 한 번에 바꾸기·채우기: 앞에서 넣은 글을 뒤 쌍이 다시 바꾸지 않는다. 병합돼 가려진 셀 쓰기
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import { createDocument, fillFields, Hwp, listFields, readDocument, replaceText, setCells } from '../src/core/index.mjs';
import { planPairs } from '../src/core/pairs.mjs';
import { applyHwpOp } from '../src/mcp/tools/hwp.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { makeHwpx, note } from './helpers/hwpx.mjs';

const tmp = tempDir('officekit-pairs-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const EXTS = ['hwp', 'hwpx', 'docx', 'pptx', 'xlsx'];
const lineOf = async (p) => (await readDocument(p, FILE)).text.split('\n').filter((l) => l.trim() && !l.startsWith('---')).map((l) => l.trim()).join('/');
const PUA = /[\ue000-\uf8ff]/;

test('바꾸기: 자리 바꾸기·이어지는 쌍·겹치는 쌍', async () => {
  const cases = [
    ['갑 을 갑', [['갑', '을'], ['을', '갑']], '을 갑 을', [2, 1]],
    ['1안 2안 3안', [['1안', '2안'], ['2안', '3안'], ['3안', '4안']], '2안 3안 4안', [1, 1, 1]],
    ['김 부장', [['김', '이순'], ['순 부장', '순신']], '이순 부장', [1, 0]], // 앞에서 넣은 글과 원래 글에 걸친 것
    ['사과 배', [['사과', '감'], ['배', '귤']], '감 귤', [1, 1]],
    ['가나 가', [['가나', '다'], ['가', '라']], '다 라', [1, 1]],
    ['a a', [['a', 'a a'], ['b', 'c']], 'a a a a', [2, 0]],
  ];
  for (const ext of EXTS) for (const [i, [text, pairs, want, counts]] of cases.entries()) {
    const p = tmp.path(`c${i}.${ext}`);
    await createDocument(p, text);
    const r = await replaceText(p, pairs, FILE);
    const got = await lineOf(p);
    assert.equal(got, want, `${ext} ${i}`);
    assert.deepEqual([r.counts, r.count], [counts, counts.reduce((a, b) => a + b)], `${ext} ${i}`);
    assert.doesNotMatch(got, PUA);
  }
});

test('임시 표: 필요한 쌍만 쓰고, 하나라도 남으면 오류', () => {
  assert.deepEqual(planPairs([['사과', '감'], ['배', '귤']]).tokens, []);
  const plan = planPairs([['갑', '을'], ['을', '갑'], ['병', '정']]);
  assert.equal(plan.tokens.length, 1);
  assert.match(plan.tokens[0], /^[\ue000-\ue0bb]{12}$/);
  assert.deepEqual(plan.pairs, [['갑', plan.tokens[0]], ['을', '갑'], ['병', '정'], [plan.tokens[0], '을']]);
  assert.deepEqual(plan.counts([2, 1, 0, 2]), [2, 1, 0]);
  assert.throws(() => plan.counts([2, 1, 0, 1]), /저장하지 않았습니다/);
  assert.throws(() => plan.counts([2, 1]), /저장하지 않았습니다/);
});

test('바꾸기: 머리말·각주에서도, 줄바꿈이 든 값도 같다', async () => {
  const f = await makeHwpx(tmp.path('hf.hwpx'), { header: '갑 을', body: '을 갑', extra: note('footNote', '갑') });
  assert.deepEqual((await replaceText(f, [['갑', '을\n을'], ['을', '갑']], FILE)).counts, [3, 2]);
  const d = await readDocument(f, FILE);
  assert.deepEqual(d.aside, [{ where: '머리말', text: '을\n을 갑' }, { where: '각주', text: '을\n을' }]);
  assert.match(d.text, /갑 을\n을/);
});

test('채우기: 값에 든 {{이름}}은 다시 채우지 않고, 같은 이름의 누름틀과 자리표시자를 모두 채운다', async () => {
  for (const ext of EXTS) {
    const p = tmp.path(`f.${ext}`);
    await createDocument(p, '값 {{가}} 과 {{나}} 와 {{ 가 }}');
    const r = await fillFields(p, { 가: '{{나}}', 나: null }, FILE);
    assert.deepEqual([r.filled, r.missing], [['가', '나'], []], ext);
    assert.match(await lineOf(p), /^값 \{\{나\}\} 과\s+와 \{\{나\}\}$/, ext);
  }
  for (const how of ['core', 'op']) {
    const p = tmp.path(`both-${how}.hwpx`);
    const h = Hwp.create(); h.addField('성명'); h.addParagraph('또 {{성명}} 과 {{직위}}'); h.save(p); h.close();
    if (how === 'core') await fillFields(p, { 성명: '{{직위}}', 직위: '과장' }, FILE);
    else { const g = Hwp.open(p); assert.match(applyHwpOp(g, { op: 'fill', values: { 성명: '{{직위}}', 직위: '과장' } }), /채우기: 성명\(2곳\), 직위$/); g.save(p); g.close(); }
    assert.equal((await listFields(p, FILE)).find((f) => f.kind === '누름틀').value, '{{직위}}');
    assert.equal(await lineOf(p), '{{직위}}/또 {{직위}} 과 과장');
  }
});

test('엑셀: 병합돼 가려진 셀에는 쓰지 않고 보이는 셀을 알려 준다', async () => {
  const p = tmp.path('m.xlsx');
  const wb = new ExcelJS.Workbook(); const ws = wb.addWorksheet('표');
  ws.getCell('A1').value = '제목'; ws.mergeCells('A1:C2'); await wb.xlsx.writeFile(p);
  await assert.rejects(setCells(p, { B2: '값', E5: 1 }, FILE), /B2.*A1/);
  assert.equal((await readDocument(p, FILE)).sheets[0].rows.flat().includes('1'), false);
  await setCells(p, { A1: '새 제목', B1: '' }, FILE);
  assert.equal((await readDocument(p, FILE)).sheets[0].rows[0][0], '새 제목');
});

test('임시 표: 쌍이 수천 개여도 빠르고, 하나씩 견준 것과 같다', () => {
  const touches = (find, put) => !!put && (find.includes(put) || put.includes(find)
    || Array.from({ length: Math.min(find.length, put.length) }, (_, k) => k).slice(1).some((k) => put.endsWith(find.slice(0, k)) || find.endsWith(put.slice(0, k))));
  let seed = 7;
  const word = (min) => Array.from({ length: min + (seed = (seed * 48271) % 2147483647) % 4 }, () => '가나다라 \u0000'[(seed = (seed * 48271) % 2147483647) % 6]).join('');
  for (let round = 0; round < 300; round++) {
    const pairs = Array.from({ length: 6 }, () => [word(1), word(0)]);
    const want = pairs.map(([, put], i) => pairs.slice(i + 1).some(([find]) => touches(find, put)));
    const plan = planPairs(pairs);
    assert.deepEqual(pairs.map(([, put], i) => plan.pairs[i][1] !== put), want, JSON.stringify(pairs));
  }
  const many = Array.from({ length: 3000 }, (_, i) => [`항목 ${i}번 이름과 설명이 조금 긴 말`, `바꾼 ${i}번 이름과 설명이 조금 긴 값`]);
  const t = performance.now();
  planPairs(many);
  assert.ok(performance.now() - t < 1000, `${performance.now() - t}ms`);
  // 바꿀 말이 아주 길 때
  const long = Array.from({ length: 1000 }, (_, i) => [`{{이름${i}}}`, `값${i} `.repeat(1250).slice(0, 5000)]);
  const t2 = performance.now();
  planPairs(long);
  assert.ok(performance.now() - t2 < 3000, `${performance.now() - t2}ms`);
});
