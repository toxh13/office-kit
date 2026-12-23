// 한글 머리말·꼬리말·각주·미주 (본문 밖의 글), 제어 문자, 문단과 함께 사라지는 머리말·책갈피
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { fillFields, Hwp, listFields, readDocument, replaceText } from '../src/core/index.mjs';
import { sectionXmls } from '../src/core/hwpxsection.mjs';
import { applyHwpOp } from '../src/mcp/tools/hwp.mjs';
import { ROOT, tempDir } from './helpers/fixtures.mjs';
import { hidden, makeHwpx, note, p, sub, t, table } from './helpers/hwpx.mjs';
import { xmlProblems } from './helpers/ooxml.mjs';

const tmp = tempDir('officekit-aside-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const asideOf = async (f) => Object.fromEntries(((await readDocument(f, FILE)).aside ?? []).map((a) => [a.where, a.text]));
const using = (f, fn) => { const h = Hwp.open(f); try { return fn(h); } finally { h.close(); } };

const xmlOf = (f) => using(f, (h) => sectionXmls(h.toBytes('hwpx')).join(''));

test('바꾸기: 머리말·꼬리말·각주·미주까지, 센 수도 맞게 (hwpx → hwpx·hwp)', async () => {
  for (const ext of ['hwpx', 'hwp']) {
    const src = await makeHwpx(tmp.path(`all-${ext}.hwpx`), { header: '머리 갑 갑', footer: '꼬리 갑 {page}', body: '본문 갑',
      extra: note('footNote', '각주 갑') + note('endNote', '미주 갑', 2) });
    const out = tmp.path(`all-out.${ext}`);
    const r = await replaceText(src, [['갑', '을을'], ['없음', 'x']], { ...FILE, output: out });
    assert.deepEqual([r.count, r.counts, r.unreached], [6, [6, 0], undefined]);
    assert.deepEqual(await asideOf(out), { 머리말: '머리 을을 을을', 꼬리말: '꼬리 을을', 각주: '각주 을을', 미주: '미주 을을' });
    assert.match((await readDocument(out, FILE)).text, /본문 을을/);
    // 꼬리말의 쪽 번호 자리는 그대로
    assert.match(xmlOf(out), /numType="PAGE"/);
  }
});

test('바꾸기: 머리말의 글자 모양·이모지·줄바꿈, 쪽 번호 자리는 건드리지 않는다', async () => {
  const f = tmp.path('look.hwpx');
  { const h = Hwp.create(); h.addParagraph('본문'); h.setHeaderFooter('header', '😀 앞 갑 뒤 {page}끝'); h.addFootnote('본문', '주 갑');
    h.raw.applyCharFormatInHeaderFooter(0, true, 0, 0, 4, 0, 5, '{"bold":true}'); h.save(f); h.close(); }
  assert.equal((await replaceText(f, [['갑', '을\n병']], FILE)).count, 2);
  using(f, (h) => {
    const bold = (o) => JSON.parse(h.raw.getCharPropertiesInHeaderFooter(0, true, 0, 0, o)).bold;
    assert.deepEqual([bold(2), bold(4)], [false, true]);
  });
  assert.equal((await asideOf(f)).머리말, '😀 앞 을\n병 뒤 끝');
  // 저장된 쪽 번호 자리는 엔진에서 빈칸으로 보인다 — '뒤  끝'으로 찾아도 쪽 번호를 지우지 않는다
  assert.equal((await replaceText(f, [['뒤  끝', 'X'], ['  ', ' ']], FILE)).count, 0);
  assert.match(xmlOf(f), /numType="PAGE"/);
});

test('엔진이 고칠 수 없는 자리(머리말 속 표, 칸 안 각주, 숨은 설명, 두 번째 머리말)는 남았다고 알린다', async () => {
  const src = await makeHwpx(tmp.path('stuck.hwpx'), { header: '머리 갑', headerExtra: table(t('표 갑')),
    extra: hidden('숨은 갑') + table(note('footNote', '칸각주 갑') + t('칸 갑'))
      + `<hp:ctrl><hp:header id="9" applyPageType="BOTH">${sub(p(t('둘째 갑')))}</hp:header></hp:ctrl>` });
  const out = tmp.path('stuck-out.hwpx');
  const r = await replaceText(src, [['갑', '을']], { ...FILE, output: out });
  assert.deepEqual([r.count, r.unreached], [3, 4]);
  const a = (await readDocument(out, FILE)).aside.map((x) => x.text).join('|');
  for (const w of ['표 갑', '머리 을', '숨은 갑', '칸각주 갑', '둘째 갑']) assert.ok(a.includes(w), w);
  using(src, (h) => assert.match(applyHwpOp(h, { op: 'replace', find: '갑', replace: '을' }), /3곳.*4곳은 고칠 수 없는 자리/));
  const cli = execFileSync(process.execPath, [join(ROOT, 'src', 'cli.mjs'), 'replace', src, '갑', '을', '-o', tmp.path('stuck-cli.hwpx'), '--engine', 'file'], { encoding: 'utf8' });
  assert.match(cli, /3곳 바꿈[\s\S]*4곳은 고칠 수 없는 자리/);
});

test('칸: 머리말·각주의 {{이름}}도 보이고 채워진다', async () => {
  const src = await makeHwpx(tmp.path('field.hwpx'), { header: '{{회사}}', body: '{{이름}}', extra: note('footNote', '{{ 담당 }}'), headerExtra: table(t('{{표칸}}')) });
  assert.deepEqual((await listFields(src, FILE)).map((x) => x.name).sort(), ['담당', '이름', '표칸', '회사'].sort());
  const out = tmp.path('field-out.hwpx');
  const r = await fillFields(src, { 회사: '가사', 담당: '나', 이름: '홍', 표칸: '다' }, { ...FILE, output: out });
  assert.deepEqual([r.filled.sort(), r.missing, r.unreached], [['담당', '이름', '회사'].sort(), ['표칸'], 1]);
  assert.equal((await asideOf(out)).각주, '나');
  using(src, (h) => assert.match(applyHwpOp(h, { op: 'fill', values: { 회사: '가사', 표칸: '다' } }), /채우기: 회사 \/ 못 찾음: 표칸.*고칠 수 없는 자리/));
});

test('제어 문자가 든 값: 한글 파일이 깨지지 않는다', async () => {
  const bad = '가\v나\x01다\r\n라';
  const f = tmp.path('ctl.hwpx');
  { const h = Hwp.create(); h.addParagraph(`첫 ${bad}`); h.addField('칸\x02', { label: '라\x03벨' }); h.addTable([[bad, 'b']]); h.addParagraph('@@ 끝');
    h.insertParagraph(bad, { at: 'start' }); h.setParagraphText(h.findParagraph('끝'), `@@ ${bad}`); h.setCell(1, 1, 2, bad);
    h.setHeaderFooter('header', bad); h.addFootnote('@@', bad); h.fill({ 칸: bad }); h.replace('@@', bad); h.save(f); h.close(); }
  assert.deepEqual(await xmlProblems(f), []);
  const all = await readDocument(f, FILE);
  assert.doesNotMatch(all.text + JSON.stringify(all.aside), /[\x00-\x08\x0b-\x1f]|\\u00/);
  assert.match(all.text, /첫 가\n나다\n라/);
});

test('문단 지우기: 함께 사라지는 머리말·책갈피를 알려 준다', async () => {
  const src = await makeHwpx(tmp.path('gone.hwpx'), {
    extra: `<hp:ctrl><hp:header id="9" applyPageType="BOTH">${sub(p(t('머리')))}</hp:header></hp:ctrl><hp:ctrl><hp:bookmark name="표시"/></hp:ctrl>` });
  using(src, (h) => {
    const line = applyHwpOp(h, { op: 'delete_paragraph', find: '본문 갑' });
    assert.match(line, /머리말/); assert.match(line, /책갈피/); assert.match(line, /함께 지움/);
    h.save(tmp.path('gone-out.hwpx'));
  });
  assert.equal((await readDocument(tmp.path('gone-out.hwpx'), FILE)).aside, undefined);
  using(src, (h) => assert.doesNotMatch(applyHwpOp(h, { op: 'delete_paragraph', find: '첫 문단' }), /함께/));
});
