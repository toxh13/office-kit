// 한글 캡션(표·그림), 자동 번호 자리, .hwp로 저장할 때 빠지는 메모
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { fillFields, Hwp, listFields, readDocument, replaceText } from '../src/core/index.mjs';
import { runMerge } from '../src/core/merge.mjs';
import { prepareMerge } from '../src/core/mergetext.mjs';
import { sectionXmls } from '../src/core/hwpxsection.mjs';
import { applyHwpOp } from '../src/mcp/tools/hwp.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { autoNum, caption, captioned, makeHwpx, memo, note, t, table } from './helpers/hwpx.mjs';
import { editZip } from './helpers/ooxml.mjs';

const tmp = tempDir('officekit-caption-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const using = (f, fn) => { const h = Hwp.open(f); try { return fn(h); } finally { h.close(); } };
// 글과 자동 번호를 문서 순서대로
const flow = (f) => [...sectionXmls(using(f, (h) => h.toBytes('hwpx'))).join('').matchAll(/<hp:t>([\s\S]*?)<\/hp:t>|<hp:autoNum\b/g)].map((m) => m[1] ?? '#').join('');
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');

async function picture(file, cap) {
  writeFileSync(tmp.path('a.png'), PNG);
  const h = Hwp.create(); h.addParagraph('{{성명}} 귀하'); h.insertImage(tmp.path('a.png'), { widthMm: 20, heightMm: 20 }); h.save(file); h.close();
  await editZip(file, file, { 'Contents/section0.xml': (x) => x.replace('</hp:pic>', () => `${caption(t(cap))}</hp:pic>`) });
  return file;
}
/** 표·그림 캡션 문서를 hwpx와 hwp로 */
async function samples(cap) {
  const out = [];
  for (const [name, make] of [['표', (f) => makeHwpx(f, { body: '{{성명}} 귀하', extra: captioned(t('칸'), t(cap)) })], ['그림', (f) => picture(f, cap)]]) {
    const x = await make(tmp.path(`${name}.hwpx`));
    out.push(x);
    const h = Hwp.open(x); h.save(tmp.path(`${name}.hwp`)); h.close();
    out.push(tmp.path(`${name}.hwp`));
  }
  return out;
}

test('캡션: 읽기에 나오고, 채우기·바꾸기는 남은 수를 알린다 (표·그림, hwpx·hwp)', async () => {
  for (const f of await samples('표 1. {{성명}} {{부서}} 현황')) {
    assert.deepEqual((await readDocument(f, FILE)).aside, [{ where: '캡션', text: '표 1. {{성명}} {{부서}} 현황' }], f);
    assert.deepEqual((await listFields(f, FILE)).map((x) => x.name), ['성명', '부서']);
    const out = f.replace(/(\.\w+)$/, '-o$1');
    const r = await fillFields(f, { 성명: '홍길동', 부서: '총무' }, { ...FILE, output: out });
    assert.deepEqual([r.filled, r.missing, r.unreached], [['성명'], ['부서'], 2], f);
    const q = await replaceText(f, [['성명', '이름']], { ...FILE, output: out });
    assert.deepEqual([q.count, q.unreached], [1, 1], f);
    using(f, (h) => assert.match(applyHwpOp(h, { op: 'replace', find: '성명', replace: '이름' }), /1곳 \(1곳은 고칠 수 없는 자리.*캡션/));
  }
});

test('명단으로 만들기: 캡션에 남은 칸을 줄마다 알린다', async () => {
  const roster = tmp.path('list.csv'); writeFileSync(roster, '\ufeff성명\n홍\n김\n');
  for (const f of await samples('{{성명}} 현황')) {
    const { plan } = await prepareMerge({ template: f, roster, outDir: tmp.path('out'), mapHelp: () => '' });
    const { results } = await runMerge(plan, {});
    assert.equal(results.length, 2);
    for (const r of results) assert.match(r.notes.join(), /성명 \(캡션\)/, f);
  }
});

test('빈칸이 든 말 바꾸기: 자동 번호 자리는 글로 치지 않는다 (본문·칸·머리말·각주, 문단마다 따로)', async () => {
  const src = await makeHwpx(tmp.path('num.hwpx'), {
    header: '쪽 {page} 끝  갑', footer: '꼬리  말', body: ' 제목  끝',
    extra: `${table(`${t('칸 ')}${autoNum()}${t(' 끝  갑')}`)}${table(t('보통  칸'))}${note('footNote', '각  주')}${t('표 ')}${autoNum()}`,
  });
  const before = flow(src);
  for (const ext of ['hwpx', 'hwp']) {
    const out = tmp.path(`num-o.${ext}`);
    const r = await replaceText(src, [['  ', '_']], { ...FILE, output: out });
    assert.deepEqual([r.count, r.unreached], [6, undefined], ext);
    assert.equal(flow(out).split('').sort().join(''), before.replace(/ {2}/g, '_').split('').sort().join(''), ext);
    for (const s of ['쪽 # 끝_갑', '꼬리_말', '칸 # 끝_갑', '보통_칸', '각_주', '표 # 제목_끝']) assert.ok(flow(out).includes(s), `${ext} ${s}`);
  }
  // 빈칸 하나: 번호 자리를 지우지 않는다
  const out = tmp.path('num-1.hwpx');
  await replaceText(src, [[' ', '']], { ...FILE, output: out });
  for (const s of ['쪽#끝갑', '칸#끝갑', '표#제목끝']) assert.ok(flow(out).includes(s), s);
  // 넣는 글에 찾는 글이 들어 있어도 한 번만
  assert.equal((await replaceText(src, [['  ', '   ']], { ...FILE, output: out })).count, 6);
  assert.ok(flow(out).includes('표 # 제목   끝'));
});

test('.hwpx를 .hwp로 저장하면 메모가 빠진다고 알린다', async () => {
  const src = await makeHwpx(tmp.path('memo.hwpx'), { extra: memo('확인 바람', '갑'), body: ' 을' });
  const out = tmp.path('memo.hwp');
  const LOST = /메모 1개.*\.hwpx/;
  const h = Hwp.open(src); try { assert.match(h.lossNote(out), LOST); assert.equal(h.lossNote(tmp.path('x.hwpx')), ''); } finally { h.close(); }
  assert.match((await replaceText(src, [['을', '병']], { ...FILE, output: out })).note, LOST);
  assert.match((await fillFields(src, { 없음: '' }, { ...FILE, output: out })).note, LOST);
  assert.equal((await replaceText(src, [['을', '병']], { ...FILE, output: tmp.path('memo2.hwpx') })).note, undefined);
});
