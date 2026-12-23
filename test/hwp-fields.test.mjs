// 누름틀이 든 한글 문서에서 바꾸기·채우기: 새 글이 누름틀 안 제자리에 들어가고, 누름틀이 망가지지 않는다 (파일 엔진)
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { Hwp } from '../src/core/hwp.mjs';
import { fillFields, replaceText } from '../src/core/index.mjs';
import { sectionXmls } from '../src/core/hwpxsection.mjs';
import { append, autoNum, field, flowOf, makeHwpx, note, p, t, table } from './helpers/hwpx.mjs';
import { tempDir } from './helpers/fixtures.mjs';

const tmp = tempDir('officekit-fields-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const using = (file, fn) => { const h = Hwp.open(file); try { return fn(h); } finally { h.close(); } };
const flow = (file) => (file.endsWith('.hwpx') ? flowOf(sectionXmls(readFileSync(file))) : using(file, (h) => flowOf(sectionXmls(h.toBytes('hwpx')))));
const values = (file) => using(file, (h) => h.fields().map((f) => `${f.name}=${f.value}`).join());
let n = 0;
/** 문단들이 든 시험 문서 (.hwp / .hwpx) */
const make = async (ext, paras, opts = {}) => {
  const x = await makeHwpx(tmp.path(`src${++n}.hwpx`), { ...opts, edit: append(...paras) });
  if (ext === 'hwpx') return x;
  return using(x, (h) => h.save(tmp.path(`src${n}.hwp`)));
};
const swap = async (src, pairs) => {
  const out = tmp.path(`out${++n}${src.slice(src.lastIndexOf('.'))}`);
  const r = await replaceText(src, pairs, { ...FILE, output: out });
  return { ...r, out, flow: flow(out).replace(/^.*본문 갑\|/s, ''), values: values(out) };
};

for (const ext of ['hwp', 'hwpx']) {
  test(`${ext}: 쪽 번호가 있는 문서에서 빈칸이 든 누름틀 값 바꾸기·채우기`, async () => {
    const src = await make(ext, [p(t('이름: ') + field('성명', t('홍 길동')))], { footer: '- {page} -' });
    const r = await swap(src, [['홍 길동', '김 철수']]);
    assert.deepEqual([r.count, r.flow, r.values], [1, '이름: [김 철수]|', '성명=김 철수']);
    const again = tmp.path(`again${++n}.${ext}`);
    await fillFields(r.out, { 성명: '박 영희' }, { ...FILE, output: again });
    assert.equal(values(again), '성명=박 영희'); assert.ok(!flow(again).includes('철수'));
  });

  test(`${ext}: 쪽 번호가 있는 문서에서 누름틀 안 {{ 이름 }} 채우기`, async () => {
    const src = await make(ext, [p(t('이름: ') + field('칸', t('{{ 성명 }}')))], { footer: '- {page} -' });
    const out = tmp.path(`mark${++n}.${ext}`);
    const r = await fillFields(src, { 성명: '김 철수' }, { ...FILE, output: out });
    assert.deepEqual([r.filled, values(out)], [['성명'], '칸=김 철수']);
    const again = tmp.path(`mark${++n}.${ext}`);
    await fillFields(out, { 칸: '박 영희' }, { ...FILE, output: again });
    assert.equal(values(again), '칸=박 영희'); assert.ok(!flow(again).includes('철수'));
  });

  test(`${ext}: 앞에 글이 있는 누름틀의 값 전체 바꾸기 (칸 안·겹친 것·이웃한 것·한 글자·빈 값)`, async () => {
    const cases = [
      [[p(t('이름: ') + field('가', t('홍길동')))], [['홍길동', '김철수']], '이름: [김철수]|', '가=김철수'],
      [[p(t('이름: ') + field('가', t('홍길동')))], [['홍길동', '']], '이름: []|', '가='],
      [[p(t('이름: ') + field('가', t('홍길동')))], [['홍길동', '김철수'], ['김철수', '박영희']], '이름: [김철수]|', '가=김철수'],
      [[p(t('이름: ') + field('가', t('홍길동')) + t(' 님'))], [['홍길동', '김철수']], '이름: [김철수] 님|', '가=김철수'],
      [[p(t('이름: ') + field('가', t('홍')))], [['홍', '김철수']], '이름: [김철수]|', '가=김철수'],
      [[p(t('이름: ') + field('가', t('홍길동')))], [['이름: ', '성명: ']], '성명: [홍길동]|', '가=홍길동'],
      [[p(t('이름: ') + field('가', ''))], [['이름: ', '성명: ']], '성명: []|', '가='],
      [[p(field('가', t('홍길동')) + t('님'))], [['님', '씨']], '[홍길동]씨|', '가=홍길동'],
      [[p(t('이름: ') + field('가', t('홍길동')) + t(' 님'))], [['홍길동 님', '김철수']], '이름: [김철수]|', '가=김철수'],
      [[p(t('겉 ') + field('가', t('홍길동') + field('나', t('부장'))))], [['부장', '과장님']], '겉 [홍길동[과장님]]|', '가=홍길동과장님,나=과장님'],
      [[p(t('겉 ') + field('가', field('나', t('홍길동'))))], [['홍길동', '김철수']], '겉 [[김철수]]|', '가=김철수,나=김철수'],
      [[p(t('둘 ') + field('가', t('홍길')) + field('나', t('부장')))], [['홍길', '김철수'], ['부장', '과장님']], '둘 [김철수][과장님]|', '가=김철수,나=과장님'],
      [[p(t('둘 ') + field('가', t('홍')) + field('나', t('길')))], [['홍', '김철수'], ['길', '과장님']], '둘 [김철수][과장님]|', '가=김철수,나=과장님'],
      [[p(table(t('이름: ') + field('가', t('홍길동')))), p(t('끝'))], [['홍길동', '김철수']], '이름: [김철수]||끝|', '가=김철수'],
    ];
    for (const [paras, pairs, want, vals] of cases) {
      const r = await swap(await make(ext, paras), pairs);
      assert.deepEqual([r.flow, r.values.split(',').sort().join(), r.unreached], [want, vals, undefined], `${want} ← ${JSON.stringify(pairs)}`);
    }
  });

  test(`${ext}: 이웃한 누름틀 채우기는 서로를 덮지 않고, 망가질 자리는 두고 알린다`, async () => {
    const src = await make(ext, [p(t('둘 ') + field('가', t('홍')) + field('나', t('길')))]);
    const out = tmp.path(`near${++n}.${ext}`);
    await fillFields(src, { 가: '김철수' }, { ...FILE, output: out });
    assert.equal(flow(out).replace(/^.*본문 갑\|/s, ''), '둘 [김철수][길]|');
    // 맞붙은 빈 누름틀: .hwp에서는 채우면 둘 다 채워지므로 둔다. .hwpx는 표시를 제자리에 다시 놓을 수 있다
    const src2 = await make(ext, [p(field('가', '') + field('나', '')), p(t('끝 ') + field('다', ''))]);
    const kept = tmp.path(`kept${++n}.${ext}`);
    const r = await fillFields(src2, { 가: '김', 다: '박' }, { ...FILE, output: kept });
    assert.deepEqual([r.filled, r.missing, r.unreached, r.refused], ext === 'hwp'
      ? [['다'], [], undefined, [{ name: '가', label: '가 (다른 빈 누름틀과 맞붙어 있음)', count: 1 }]] : [['가', '다'], [], undefined, undefined]);
    assert.equal(flow(kept), flow(src2).replace('끝 []', '끝 [박]').replace('[][]', ext === 'hwp' ? '[][]' : '[김][]'));
    assert.equal(values(kept), ext === 'hwp' ? '가=,나=,다=박' : '가=김,나=,다=박');
    // 번호 뒤의 누름틀
    const src3 = await make(ext, [p(t('표 ') + autoNum() + t(' ') + field('가', ''))]); const after = tmp.path(`num${++n}.${ext}`);
    const r3 = await fillFields(src3, { 가: '김' }, { ...FILE, output: after });
    assert.deepEqual(r3.refused?.map((x) => x.label), ext === 'hwp' ? ['가 (채우면 같은 문단의 자동 번호가 밀려남)'] : undefined);
    assert.equal(flow(after), ext === 'hwp' ? flow(src3) : flow(src3).replace('# []', '# [김]'));
  });

  test(`${ext}: 빈 누름틀로 시작하는 문단 채우기 ([]년 []월 []일)`, async () => {
    const src = await make(ext, [p(field('년', '') + t('년 ') + field('월', '') + t('월 ') + field('일', '') + t('일')), p(table(field('성명', '') + t(' (') + field('직위', '') + t(')')))]);
    const out = tmp.path(`date${++n}.${ext}`);
    await fillFields(src, { 년: '26', 월: '12', 일: '23', 성명: '김 & 이', 직위: '과장' }, { ...FILE, output: out });
    assert.equal(flow(out).replace(/^.*본문 갑\|/s, ''), '[26]년 [12]월 [23]일|[김 &amp; 이] ([과장])||');
    const again = tmp.path(`date${++n}.${ext}`);
    await fillFields(out, { 년: '27', 직위: '부장' }, { ...FILE, output: again });
    assert.equal(values(again).split(',').sort().join(), '년=27,성명=김 & 이,월=12,일=23,직위=부장');
  });

  test(`${ext}: 찾은 자리끼리 겹쳐도 글을 지우지 않고, 각주 번호는 제자리에 남는다`, async () => {
    const src = await make(ext, [p(t('가aaa나 ---- 1')), p(t('회사') + note('footNote', '주') + t('는'))]);
    const r = await swap(src, [['aa', 'b'], ['--', '='], ['는', '가']]);
    assert.deepEqual([r.count, r.flow], [4, '가ba나 == 1|회사주|가|']);
  });

  test(`${ext}: 번호 자리에 걸치는 문서에서도 새 글은 찾은 글 안 첫 글자의 모양을 따른다`, async () => {
    const two = (a, b) => `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="1">${t(a)}</hp:run><hp:run charPrIDRef="0">${t(b)}</hp:run></hp:p>`;
    const src = await make(ext, [p(t('제 ') + autoNum() + t(' 조')), two('가 ', '  나')]);
    const r = await swap(src, [['  ', '__']]);
    const xml = using(r.out, (h) => sectionXmls(h.toBytes('hwpx')).join(''));
    const plain = await swap(await make(ext, [two('가 ', '  나')]), [['  ', '__']]);
    const want = using(plain.out, (h) => sectionXmls(h.toBytes('hwpx')).join(''));
    const runs = (x) => [...x.matchAll(/<hp:run charPrIDRef="(\d+)">(?:(?!<\/hp:run>).)*?<hp:t>([^<]*_[^<]*)</gs)].map((m) => [m[1], m[2]]);
    assert.deepEqual([runs(want), runs(xml)], [[['1', '가__']], [['1', '가__']]]);
    // 모양이 다른 글 하나를 통째로 바꿔도 앞 글자의 모양이 되지 않는다
    const own = await swap(await make(ext, [two('__', '값')]), [['값', '__새']]);
    assert.deepEqual(runs(using(own.out, (h) => sectionXmls(h.toBytes('hwpx')).join(''))), [['1', '__'], ['0', '__새']]);
    assert.ok(r.flow.includes('제 # 조'));
  });

  test(`${ext}: 번호 자리와 겉보기가 같은 글: 직접 친 빈칸만 바꾼다`, async () => {
    const src = await make(ext, [p(t('제 ') + autoNum() + t(' 조')), p(t('제   조')), p(table(t('제 ') + autoNum() + t(' 조')))]);
    const r = await swap(src, [['제  ', '제']]);
    assert.deepEqual([r.count, r.unreached, r.flow], [1, undefined, '제 # 조|제 조|제 # 조||']);
  });
}

test('바꿀 곳이 많아도 걸리는 시간은 곱절만 는다 (번호 자리에 걸치는 것 포함)', { timeout: 120000 }, async () => {
  const ms = {};
  for (const size of [500, 1000]) for (const cross of [false, true]) {
    const paras = Array.from({ length: size }, (_, i) => p(cross && i % 2 ? t(`${i} 제 `) + autoNum() + t(' 조  끝') : t(`${i} 홍  길동`)));
    const src = await make('hwpx', paras, { footer: '- {page} -' });
    using(src, (h) => { const s = performance.now(); assert.equal(h.replace('  ', ' 김 '), size); ms[`${size}${cross}`] = performance.now() - s; });
  }
  for (const cross of [false, true]) assert.ok(ms[`1000${cross}`] < 3000 && ms[`1000${cross}`] < ms[`500${cross}`] * 5 + 200, JSON.stringify(ms));
});
