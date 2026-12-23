// 그림(도장)·표·글상자·각주·자동 번호·쪽 번호와 한 문단에 있는 누름틀: 값은 누름틀 안에 들어가고 나머지는 제자리이거나, 그대로 두고 까닭을 알린다
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { Hwp } from '../src/core/hwp.mjs';
import { fillFields, replaceText } from '../src/core/index.mjs';
import { applyHwpOp } from '../src/mcp/tools/hwp.mjs';
import { planMerge, readRoster, runMerge } from '../src/core/merge.mjs';
import { append, autoNum, field, floating, makeHwpx, note, p, pageNum, t, table, textbox } from './helpers/hwpx.mjs';
import { linesIn, randomCase } from './helpers/hwprandom.mjs';
import { tempDir } from './helpers/fixtures.mjs';

const tmp = tempDir('officekit-objects-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
let n = 0;
const make = async (ext, paras, opts = {}) => {
  const file = tmp.path(`src${++n}`);
  await makeHwpx(`${file}.hwpx`, { image: true, ...opts, edit: append(...paras.map((x) => p(x))) });
  if (ext === 'hwpx') return `${file}.hwpx`;
  const h = Hwp.open(`${file}.hwpx`);
  try { return h.save(`${file}.${ext}`); } finally { h.close(); }
};
const tail = (file, from) => linesIn(file).slice(from.length ? linesIn(from).findIndex((x) => x.includes('[')) : 0).join('|').replaceAll('R', 'P'); // .hwp는 글상자도 그림도 그리기 개체다
const fill = async (src, values) => {
  const out = tmp.path(`out${++n}${src.slice(src.lastIndexOf('.'))}`);
  const r = await fillFields(src, values, { ...FILE, output: out });
  return { ...r, out, flow: tail(out, src) };
};

// 이름, XML, linesOf의 표시, 품은 문단
const OBJECTS = [
  ['글자처럼 놓인 도장', '<pic/>', 'P', ''], ['떠 있는 도장', '<floatpic/>', 'P', ''], ['표', () => table(t('칸')), 'T', '|칸'], ['떠 있는 표', () => floating(table(t('칸'))), 'T', '|칸'],
  ['글상자', () => textbox(t('상자')), 'P', '|상자'], ['떠 있는 글상자', () => floating(textbox(t('상자'))), 'P', '|상자'], ['각주', () => note('footNote', '주'), 'N', '|주'],
  ['자동 번호', autoNum, '#', ''], ['쪽 번호 위치', pageNum, 'G', ''],
];
const xml = (x) => (typeof x === 'function' ? x() : x);

for (const ext of ['hwp', 'hwpx']) {
  test(`${ext}: 누름틀 뒤·앞의 개체는 제자리에 있고 값은 누름틀 안에 들어간다`, async () => {
    for (const [name, o, mark, inner] of OBJECTS) {
      // 누름틀 하나 뒤 (도장 자리), 문단 맨 앞의 개체와 누름틀, 문단 맨 앞의 누름틀과 뒤의 개체, 누름틀 둘과 뒤의 개체
      const forms = [
        [t('성명: ') + field('A', '') + t(' (인)') + xml(o), `성명: [A김철수] (인)${mark}${inner}`],
        [xml(o) + field('A', ''), `${mark}[A김철수]${inner}`],
        [field('A', '') + t(' (인)') + xml(o), `[A김철수] (인)${mark}${inner}`],
        [t('성명: ') + field('A', '') + t(' 연락처: ') + field('B', '') + t(' (인)') + xml(o), `성명: [A김철수] 연락처: [B010-1] (인)${mark}${inner}`],
      ];
      for (const [body, want] of forms) {
        const src = await make(ext, [body]);
        const r = await fill(src, { A: '김철수', B: '010-1' });
        if (ext === 'hwp' && mark === 'G' && want.startsWith('[')) { // 이것만은 .hwp에서 밀려난다: 그대로 두고 알린다
          assert.deepEqual([r.flow, r.refused.map((x) => x.name)], [want.replace('김철수', ''), ['A']]); continue;
        }
        assert.deepEqual([r.flow, r.refused], [want, undefined], name);
        assert.equal((await fill(r.out, { A: '이영희' })).flow, want.replace('김철수', '이영희'), `${name} 다시 채우기`);
      }
    }
  });

  test(`${ext}: 누름틀 사이의 개체 — .hwpx는 채우고, .hwp에서 밀려날 문단은 그대로 두고 까닭을 알린다`, async () => {
    for (const [name, o, mark, inner] of OBJECTS) {
      const src = await make(ext, [t('성명: ') + field('A', '') + t(' 가 ') + xml(o) + t(' 나 ') + field('B', '') + t(' 끝'), t('끝 ') + field('C', '')]);
      const r = await fill(src, { A: '김철수', B: '010-1', C: '다' });
      const done = `성명: [A김철수] 가 ${mark} 나 [B010-1] 끝${inner}|끝 [C다]`;
      if (ext === 'hwpx') { assert.deepEqual([r.flow, r.refused], [done, undefined], name); continue; }
      if (!r.refused) { assert.equal(r.flow, done, name); continue; }
      assert.equal(r.flow, tail(src, src).replace('[C]', '[C다]'), name);
      const why = mark === '#' ? '자동 번호가' : '그림·표·각주가';
      assert.deepEqual([r.filled, r.missing, r.refused.map((x) => x.label)], [['C'], [], ['A', 'B'].map((k) => `${k} (고치면 같은 문단의 ${why} 밀려남)`)], name);
    }
  });

  test(`${ext}: 여러 누름틀 가운데 하나만 채우기, 이름표만 바꾸기, 바꾼 뒤 채우기`, async () => {
    for (const gap of [t(' 연락처: '), '<hp:t><hp:tab width="1000" leader="0" type="1"/></hp:t>', '<hp:t><hp:lineBreak/></hp:t>']) {
      const src = await make(ext, [field('A', t('성명')) + gap + field('B', t('전화'))]);
      const before = tail(src, src);
      assert.equal((await fill(src, { A: '김철수' })).flow, before.replace('성명', '김철수'));
      assert.equal((await fill(src, { B: '010' })).flow, before.replace('전화', '010'));
    }
    const cell = await make(ext, [table(field('A', '') + t(' / ') + field('B', ''))]);
    assert.match((await fill(cell, { A: '김' })).flow, /\[A김\] \/ \[B\]/);
    assert.match((await fill(cell, { B: '김' })).flow, /\[A\] \/ \[B김\]/);
    const three = await make(ext, [field('A', '') + t(' ') + field('B', t('성명')) + t(' ') + field('C', '')]);
    assert.equal((await fill(three, { B: '김철수' })).flow, '[A] [B김철수] [C]');
    const form = await make(ext, [t('성명: ') + field('A', '') + t(' 연락처: ') + field('B', '') + '<floatpic/>', t('부서: {{부서}}')]);
    const out = tmp.path(`label${++n}.${ext}`);
    const r = await replaceText(form, [['성명', '이름']], { ...FILE, output: out });
    assert.deepEqual([r.count, tail(out, form)], [1, '이름: [A] 연락처: [B]P|부서: {{부서}}']);
    // {{이름}}과 누름틀을 한 번에
    const both = await make(ext, [t('{{A}} 성명: ') + field('A', '') + t(' (인)') + '<pic/>']);
    assert.equal((await fill(both, { A: '김철수' })).flow, '김철수 성명: [A김철수] (인)P');
  });

  test(`${ext}: 메일 머지는 도장이 있어도 이름을 채우고, 못 채우는 칸은 계획에서 까닭과 함께 알린다`, async () => {
    const csv = tmp.path(`roster${++n}.csv`); writeFileSync(csv, 'A,B\n김철수,010-1\n이영희,010-2\n');
    const roster = await readRoster(csv);
    for (const [name, o, mark, inner] of OBJECTS) {
      const src = await make(ext, [t('성명: ') + field('A', '') + t(' (인)') + xml(o), t('전화: ') + field('B', '')]);
      const plan = await planMerge({ template: src, roster, outDir: tmp.path(`merge${++n}`) });
      assert.deepEqual([plan.fields, plan.unreachable], [['A', 'B'], []], name);
      const { results } = await runMerge(plan);
      assert.deepEqual(results.map((r) => [r.status, r.notes, tail(r.out, src)]), [['ok', [], `성명: [A김철수] (인)${mark}${inner}|전화: [B010-1]`], ['ok', [], `성명: [A이영희] (인)${mark}${inner}|전화: [B010-2]`]], name);
    }
    const src = await make(ext, [t('성명: ') + field('A', '') + '<pic/>' + t(' 전화: ') + field('B', ''), t('부서: ') + field('C', '')]);
    const plan = await planMerge({ template: src, roster: { columns: ['A', 'B', 'C'], rows: [{ line: 2, values: ['김철수', '010-1', '영업'] }] }, outDir: tmp.path(`merge${++n}`) });
    const { results: [r] } = await runMerge(plan);
    assert.equal(r.status, 'ok');
    if (ext === 'hwpx') { assert.deepEqual([plan.unreachable, r.notes, tail(r.out, src)], [[], [], '성명: [A김철수]P 전화: [B010-1]|부서: [C영업]']); return; }
    const labels = ['A', 'B'].map((k) => `${k} (고치면 같은 문단의 그림·표·각주가 밀려남)`);
    assert.deepEqual([plan.fields, plan.unreachable, tail(r.out, src)], [['C'], labels, '성명: [A]P 전화: [B]|부서: [C영업]']);
    assert.deepEqual(r.notes, labels.map((x) => `채우지 못하는 자리라 그대로 남았어요: ${x}`));
    // 채울 칸이 하나도 없으면 멈춘다
    const none = await make(ext, [t('성명: ') + field('A', '') + '<pic/>' + t(' 전화: ') + field('B', '')]);
    await assert.rejects(planMerge({ template: none, roster, outDir: tmp.path('none') }), (e) => e.code === 'NO_FIELDS' && e.message.includes(labels[0]));
  });

  test(`${ext}: hwp_edit의 채우기도 까닭을 알리고, 여러 칸을 한 번에 채운다`, async () => {
    const src = await make(ext, [t('성명: ') + field('A', '') + '<pic/>' + t(' 전화: ') + field('B', ''), t('부서: ') + field('C', '')]);
    const h = Hwp.open(src);
    try {
      let opened = 0; const settle = h._settle.bind(h); h._settle = (id) => { opened++; return settle(id); };
      const said = await applyHwpOp(h, { op: 'fill', values: { A: '김', B: '010', C: '영업', 없음: 'x' } });
      assert.match(said, /못 찾음: 없음/);
      if (ext === 'hwpx') { assert.equal(opened, 1); assert.match(said, /채우기: A, B, C /); } else assert.match(said, /채우기: C .*A \(고치면 같은 문단의 그림·표·각주가 밀려남\), B \(/);
      assert.doesNotMatch(await applyHwpOp(h, { op: 'fill', values: { C: '총무' } }), /밀려남/); // 앞 작업에서 남긴 것을 또 알리지 않는다
    } finally { h.close(); }
  });
}

test('여러 문단에 걸친 누름틀은 채우지 않았다고 알린다 (메일 머지도)', async () => {
  const f = field('A', '\0'); const [begin, end] = f.split('\0');
  const src = await make('hwpx', [t('내용: ') + begin + t('첫 줄'), t('둘째 줄') + end, t('이름: ') + field('B', '')]);
  const r = await fill(src, { A: '새 글', B: '김' });
  assert.deepEqual([r.filled, r.missing, r.refused], [['B'], [], [{ name: 'A', label: 'A (여러 문단에 걸친 누름틀)', count: 1 }]]);
  const plan = await planMerge({ template: src, roster: { columns: ['A', 'B'], rows: [{ line: 2, values: ['가', '나'] }] }, outDir: tmp.path('wide') });
  assert.deepEqual([plan.fields, plan.unreachable], [['B'], ['A (여러 문단에 걸친 누름틀)']]);
});

for (const ext of ['hwp', 'hwpx']) {
  test(`${ext}: 누름틀로 끝나는 문서에 문단을 더해도 누름틀은 제자리에 있다`, async () => {
    for (const value of ['', t('홍길동')]) {
      const src = await make(ext, [t('성명: ') + field('A', value)]); const out = tmp.path(`more${++n}.${ext}`);
      const h = Hwp.open(src);
      try { h.addParagraph('새 문단'); h.addTable([['가', '나']]); h.save(out); } finally { h.close(); }
      assert.match(tail(out, src), value ? /^성명: \[A홍길동\]\|새 문단\|T/ : /^성명: \[A\]\|새 문단\|T/);
    }
  });
}

test('무작위 문서: 값은 누름틀 안 제자리에 있거나, 그대로 두고 알린다', { timeout: 120000 }, async () => {
  const seen = { done: 0, refused: 0 };
  // 뒤의 씨앗들은 예전에 어긋났던 문서다 (안내문 너머로 찾기, 번호가 뒤의 빈칸을 먹은 문단, 번호 자리를 빈칸으로 세기)
  for (const seed of [...Array.from({ length: 120 }, (_, i) => i + 1), 20766, 400302, 400739]) {
    const r = await randomCase(seed, tmp.path('random'));
    assert.equal(r.fault, null, `씨앗 ${seed} (${r.format}): ${JSON.stringify({ steps: r.steps, src: r.lines, got: r.got, want: r.want })}`);
    if (!r.skipped) seen[r.refused.length ? 'refused' : 'done']++;
  }
  assert.ok(seen.done > 50 && seen.refused > 5, JSON.stringify(seen));
});

test('한 문단에 바꿀 곳이 2,000개이고 각주나 누름틀이 있어도 금방 끝난다', { timeout: 20000 }, async () => {
  for (const more of [note('footNote', '주'), field('A', t('값'))]) {
    const src = await make('hwpx', [t('홍 길동 '.repeat(2000)) + more]); const h = Hwp.open(src);
    try { assert.equal(h.replace('홍 길동', '김 철수'), 2000); assert.equal(h.text().split('김 철수').length, 2001); } finally { h.close(); }
  }
});

test('저장 직전에도 쓴 파일을 다시 읽어 본다: 어긋난 자리는 바로잡고, 그래도 다르면 쓰지 않는다', async () => {
  const src = await make('hwpx', [t('성명: ') + field('A', '') + t(' (인)') + '<floatpic/>']);
  const other = readFileSync(await make('hwpx', [t('성명: 김철수') + field('A', '') + t(' (인)') + '<floatpic/>']));
  const edit = (h) => { const f = h.fields()[0]; h.doc.insertText(f.location.sectionIndex, f.location.paraIndex, f.startCharIdx, '김철수'); h.dirty = true; }; // guarded를 거치지 않은 고침
  const bytes = readFileSync(src); let h = Hwp.open(src);
  try {
    edit(h); h.toBytes = () => other;
    assert.throws(() => h.save(src), /누름틀이나 자동 번호의 자리가 어긋나게 되어/);
  } finally { h.close(); }
  assert.deepEqual(readFileSync(src), bytes);
  h = Hwp.open(src);
  try { edit(h); h.save(src); } finally { h.close(); }
  assert.equal(linesIn(src).find((x) => x.includes('[')), '성명: [A김철수] (인)P');
});
