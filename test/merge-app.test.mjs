// 명단으로 여러 장 만들기: main 연결 (가짜 electron) + 화면 조각(merge-view.js).
// 프로그램(COM)·인터넷·진짜 AI는 쓰지 않는다. PDF는 한글 내장 변환만
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, utimesSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import ExcelJS from 'exceljs';
import { createDocument, readDocument } from '../src/core/index.mjs';
import { makeFakeElectron, installFakeElectron } from './helpers/fake-electron.mjs';
import { hidden, makeHwpx } from './helpers/hwpx.mjs';
import '../src/app/i18n/translate.js';
import '../src/app/renderer/merge-view.js';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function until(fn, ms = 20_000, step = 20) {
  for (const end = Date.now() + ms; ;) {
    const v = await fn();
    if (v || Date.now() > end) return v;
    await sleep(step);
  }
}
const put = (p, data = 'x') => { mkdirSync(dirname(p), { recursive: true }); writeFileSync(p, data); };
globalThis.fetch = async (url) => { throw new Error('진짜 fetch를 불렀다: ' + url); };

let base; let fake; let ud; let docs; let form; let list; let home;
let seq = 0;
const savedArgv = process.argv;
const savedEnv = { ...process.env };
const dir = () => { const d = join(base, `d${++seq}`); mkdirSync(d); return d; };
const csv = (text) => { const p = join(dir(), '명단.csv'); writeFileSync(p, text, 'utf8'); return p; };

const call = (ch, ...args) => fake.invokeFrom(home, ch, ...args);
const ok = async (ch, ...args) => { const r = await call(ch, ...args); assert.equal(r.ok, true, `${ch}: ${r.error}`); return r.value; };
const answer = (p) => fake.openDialogAnswers.push({ canceled: false, filePaths: [p] });
/** 양식·명단·폴더를 고른 상태로 → 저장 폴더 */
async function pick({ f = form, l = list, out = dir() } = {}) {
  answer(f); await ok('merge:pickForm');
  answer(l); await ok('merge:pickList');
  answer(out); await ok('merge:pickOut');
  return out;
}
const previews = () => (existsSync(join(ud, 'preview')) ? readdirSync(join(ud, 'preview')) : []);
const progress = () => home.sent.filter((s) => s.channel === 'merge:progress').map((s) => s.data);

before(async () => {
  base = mkdtempSync(join(tmpdir(), 'ok-merge-app-'));
  const vendor = join(base, 'vendor');
  put(join(vendor, 'rhwp-studio', 'index.html'), '<!doctype html><title>studio</title>');
  put(join(vendor, 'rhwp-studio', 'assets', 'rhwp_bg-test.wasm'), Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]));
  for (const f of ['index.js', 'transport.js', 'document-agent-contract.js']) put(join(vendor, 'rhwp-editor-sdk', f), 'export {};');
  ud = join(base, 'ud');
  docs = join(base, '문서');
  mkdirSync(docs);
  form = join(docs, '신청서.hwpx');
  await createDocument(form, '# 신청서\n\n성명: {{성명}}\n\n학번: {{학번}}');
  list = csv('성명,학번\n홍길동,001\n김영희,\n이철수,003\n');
  // 지난 세션: 양식이 편집 탭으로 열려 있다
  const session = { v: 1, at: 2000, explorer: false, finalized: true, windows: [{ bounds: { x: 100, y: 80, width: 1300, height: 850 }, maximized: false, active: 1, tabs: [{ type: 'editor', path: form }] }] };
  put(join(ud, 'settings.json'), JSON.stringify({ lastTabSession: session, tabSession: session }));
  for (const k of ['OFFICEKIT_SMOKE', 'OFFICEKIT_SMOKE_EDITOR', 'OFFICEKIT_EDITOR_TEST', 'OFFICEKIT_DOC_WINDOW', 'OFFICEKIT_AI_MODULE']) delete process.env[k];
  Object.assign(process.env, { OFFICEKIT_EDITOR_VENDOR: vendor, OFFICEKIT_USER_DATA: ud });
  process.argv = [process.argv[0]];
  fake = makeFakeElectron({ documents: docs });
  installFakeElectron(fake);
  await import(pathToFileURL(join(ROOT, 'src', 'app', 'main.mjs')).href);
  const viewWc = () => fake.windows[0]?.contentView.children.map((v) => v.webContents).find((wc) => wc?.mainFrame.url.endsWith('?view=home'));
  assert.ok(await until(() => viewWc() && editor()), '탭 창과 편집 탭');
  home = viewWc();
});
const editor = () => fake.views.find((v) => v.opts?.webPreferences?.partition && !v.webContents.isDestroyed())?.webContents;
after(async () => {
  fake.app.emit('will-quit');
  for (const w of fake.BaseWindow.getAllWindows()) w.destroy();
  await sleep(100);
  process.argv = savedArgv;
  for (const k of Object.keys(process.env)) if (!(k in savedEnv)) delete process.env[k];
  Object.assign(process.env, savedEnv);
  // 감시하던 폴더를 감시가 닫히는 중에 지우면 Windows에서 가끔 끝나지 않으므로, 끝날 때 지운다
  process.on('exit', () => rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 }));
});

test('info: 열린 문서에 채울 칸이 있으면 그 문서가 양식, 아무것도 고르지 않았으면 null', async () => {
  const cold = await ok('merge:info', {});
  assert.equal(cold.form, null, 'open이 아니면 저절로 고르지 않는다');
  assert.equal(cold.list, null);
  assert.equal(cold.out, null);
  const r = await ok('merge:info', { open: true });
  assert.equal(r.form.path, form);
  assert.deepEqual(r.form.fields, ['성명', '학번']);
  // 손으로 고르지 않은 양식은 열 때마다 지금 보던 문서로
  const other = join(docs, '확인서.hwpx');
  await createDocument(other, '{{이름}}');
  await ok('doc:open', other);
  assert.equal((await ok('merge:info', {})).form.path, form, '창이 열려 있는 동안은 그대로');
  assert.equal((await ok('merge:info', { open: true })).form.path, other);
  await ok('doc:open', form);
  assert.equal((await ok('merge:info', { open: true })).form.path, form);
  answer(other); await ok('merge:pickForm');
  assert.equal((await ok('merge:info', { open: true })).form.path, other, '손으로 고른 것은 그대로');
});

test('미리보기: 저장 폴더를 고르기 전에도 되고 양식 폴더에 아무것도 만들지 않는다. 만들기는 폴더를 묻는다', async () => {
  const other = fake.views.map((v) => v.webContents).find((wc) => wc.mainFrame.url.endsWith('?view=panel'));
  assert.equal((await fake.invokeFrom(other, 'merge:preview', {})).ok, false, 'AI 패널은 쓸 수 없다');
  const f = join(dir(), '양식.hwpx');
  await createDocument(f, '{{성명}} {{학번}}');
  answer(f); await ok('merge:pickForm');
  answer(list); await ok('merge:pickList');
  assert.deepEqual(await ok('merge:pickOut'), { canceled: true });
  assert.equal((await ok('merge:info', {})).out, null);
  assert.equal((await ok('merge:preview', {})).name, '양식_1.hwpx');
  assert.deepEqual(readdirSync(dirname(f)), ['양식.hwpx']);
  assert.equal((await call('merge:start', {})).code, 'NO_FOLDER');
});

test('info: 칸·열·줄 수·저절로 짝, 파일 이름 예. 파일을 만들지 않는다', async () => {
  const out = await pick({ l: csv(' 성 명 ,전화,메모\n홍길동,010,가\n김영희,011,나\n') });
  const r = await ok('merge:info', { name: '{{성명}}_신청서' });
  assert.deepEqual(r.form.fields, ['성명', '학번']);
  assert.equal(r.form.error, null);
  assert.equal(r.form.dirty, false);
  assert.deepEqual(r.list.columns.length, 3);
  assert.equal(r.list.count, 2);
  assert.equal(r.list.hidden, 0);
  assert.deepEqual(r.map, { 성명: r.list.columns[0], 학번: null });
  assert.equal(r.example, '홍길동_신청서.hwpx');
  assert.equal((await ok('merge:info', {})).example, '신청서_1.hwpx');
  assert.equal(r.out.path, out);
  assert.deepEqual(readdirSync(out), []);
  const bad = await ok('merge:info', { name: '{{없는열}}' });
  assert.match(bad.nameError, /없는열/);
  assert.equal(bad.nameColumn, '없는열', '화면이 열 이름을 번역하지 않게 따로');
  assert.deepEqual(bad.map, r.map, '이름 틀이 틀려도 짝은 보인다');
  assert.equal(bad.example, '');
});

test('info: 숨긴 줄 수, 시트 고르기, 단계마다의 오류', async () => {
  const book = join(dir(), '명단.xlsx');
  const wb = new ExcelJS.Workbook();
  const a = wb.addWorksheet('1반'); a.addRows([['성명', '학번'], ['가', '1'], ['나', '2'], ['다', '3']]); a.getRow(3).hidden = true;
  wb.addWorksheet('2반').addRows([['성명'], ['라']]);
  wb.addWorksheet('빈 시트').addRows([['성명']]);
  await wb.xlsx.writeFile(book);
  await pick({ l: book });
  const one = await ok('merge:info', {});
  assert.deepEqual([one.list.sheet, one.list.sheets, one.list.count, one.list.hidden], ['1반', ['1반', '2반', '빈 시트'], 2, 1]);
  assert.deepEqual((await ok('merge:info', { sheet: '2반' })).map, { 성명: '성명', 학번: null });
  // 겹쳐 불러도 각자 고른 시트를 받는다
  const both = await Promise.all(['1반', '2반', '1반'].map((sheet) => ok('merge:info', { sheet })));
  assert.deepEqual(both.map((r) => [r.list.sheet, r.list.count]), [['1반', 2], ['2반', 1], ['1반', 2]]);
  const empty = await ok('merge:info', { sheet: '빈 시트' });
  assert.match(empty.list.error, /만들 줄이 없어요/);
  assert.equal(empty.list.sheets.length, 3, '다른 시트를 고를 수 있어야 한다');

  const plain = join(dir(), '빈 양식.hwpx');
  await createDocument(plain, '# 제목\n\n내용');
  answer(plain); await ok('merge:pickForm');
  assert.match((await ok('merge:info', {})).form.error, /채울 칸이 없어요/);
  const big = csv(`성명\n${'가\n'.repeat(1001)}`);
  answer(big); await ok('merge:pickList');
  answer(form); await ok('merge:pickForm');
  assert.match((await ok('merge:info', {})).list.error, /1000줄까지/);
});

test('info: 채우지 못하는 자리는 자리마다 따로', async () => {
  const f = join(dir(), '숨은 설명.hwpx');
  await makeHwpx(f, { body: '성명: {{성명}}', extra: hidden('{{비고}}') });
  await pick({ f });
  const r = await ok('merge:info', {});
  assert.deepEqual(r.form.fields, ['성명']);
  assert.deepEqual(r.form.unreachable, ['비고 (숨은 설명)']);
  // 만든 뒤에는 줄마다가 아니라 한 번만
  answer(list); await ok('merge:pickList');
  answer(dir()); await ok('merge:pickOut');
  const made = await ok('merge:start', { map: {} });
  assert.deepEqual(made.unreachable, ['비고 (숨은 설명)']);
  assert.deepEqual(made.results.map((x) => [x.status, x.notes]), Array(3).fill(['ok', []]));
});

test('미리보기: 첫 줄로 앱 임시 폴더에 만들고 지운다. 사용자 폴더는 그대로', async () => {
  const out = await pick();
  const before = previews();
  const r = await ok('merge:preview', { map: { 학번: '학번' }, name: '{{성명}}' });
  assert.equal(r.name, '홍길동.hwpx');
  assert.equal(r.line, 2);
  assert.equal(r.kind, 'svg');
  assert.match(Buffer.from(r.pages[0], 'base64').toString('utf8'), /<svg/);
  assert.deepEqual(readdirSync(out), []);
  assert.deepEqual(previews(), before, '미리보기 사본이 남지 않는다');
  assert.equal(fake.opened.length, 0);
});

test('미리보기: Word 양식은 Word를 띄우지 않고 글자로', async () => {
  const f = join(dir(), '공문.docx');
  await createDocument(f, '# 공문\n\n받는 사람: {{성명}}');
  await pick({ f });
  const r = await ok('merge:preview', {});
  assert.equal(r.kind, 'text');
  assert.match(r.text, /받는 사람: 홍길동/);
});

test('만들기: 줄마다 진행을 보내고, 있는 파일은 덮어쓰지 않으며, 보고서도 번호를 붙인다', async () => {
  const out = await pick();
  writeFileSync(join(out, '홍길동.hwpx'), '사용자 파일');
  home.sent.length = 0;
  await ok('merge:info', {});
  const r = await ok('merge:start', { name: '{{성명}}', map: {} });
  assert.deepEqual(r.summary, { total: 3, ok: 3, fail: 0, cancelled: 0 });
  assert.deepEqual(progress().map((p) => [p.index, p.total, p.result.status]), [[0, 3, 'ok'], [1, 3, 'ok'], [2, 3, 'ok']]);
  assert.equal(readFileSync(join(out, '홍길동.hwpx'), 'utf8'), '사용자 파일');
  assert.deepEqual(readdirSync(out).sort(), ['김영희.hwpx', '이철수.hwpx', '홍길동 (2).hwpx', '홍길동.hwpx']);
  assert.match((await readDocument(join(out, '이철수.hwpx'), { engine: 'file' })).text, /학번: 003/);
  assert.deepEqual(r.results[1].empty, ['학번']);

  const csvPath = join(out, '만든 결과.csv');
  writeFileSync(csvPath, '먼저 있던 보고서');
  fake.saveDialogAnswers.push({ canceled: false, filePath: csvPath });
  const rep = await ok('merge:report');
  assert.equal(basename(rep.output), '만든 결과 (2).csv');
  assert.equal(readFileSync(csvPath, 'utf8'), '먼저 있던 보고서');
  assert.equal(dirname(fake.saveDialogs.at(-1).defaultPath), out);
  assert.deepEqual(await ok('merge:report'), { canceled: true });
});

test('만들기: 한글 PDF는 내장 변환으로, 줄마다 같은 PDF 안내는 한 번만 (그래야 확인할 줄이 가려지지 않는다)', async () => {
  const out = await pick();
  const r = await ok('merge:start', { map: {}, name: '{{성명}}', pdf: true });
  assert.equal(readdirSync(out).filter((f) => f.endsWith('.pdf')).length, 3);
  assert.equal(r.common.length, 1);
  assert.match(r.common[0], /내장 엔진/);
  assert.deepEqual(r.results.map((x) => [x.notes, x.empty]), [[[], []], [[], ['학번']], [[], []]]);
});

test('보고서: 다른 파일의 숨은 스트림에는 쓰지 않는다', async () => {
  await pick();
  await ok('merge:start', { map: {} });
  const before = readFileSync(form);
  fake.saveDialogAnswers.push({ canceled: false, filePath: `${form}:숨김` });
  const r = await call('merge:report');
  assert.deepEqual([r.ok, r.code], [false, 'BAD_REPORT']);
  assert.deepEqual(readFileSync(form), before);
});

test('만들기: 짝이 없는 칸·고르지 않은 단계는 거절', async () => {
  await pick({ l: csv('성명\n가\n') });
  const r = await call('merge:start', { map: {} });
  assert.deepEqual([r.ok, r.code], [false, 'UNMATCHED']);
  assert.equal((await ok('merge:start', { map: { 학번: '' } })).summary.ok, 1, '비워 두기');
});

test('만들기: 양식에 저장하지 않은 내용이 있으면 먼저 저장하라고 한다 (미리보기도)', async () => {
  const out = await pick();
  fake.emit('editor:dirty', editor(), true);
  try {
    assert.equal((await ok('merge:info', {})).form.dirty, true);
    for (const ch of ['merge:start', 'merge:preview']) {
      const r = await call(ch, { map: {} });
      assert.equal(r.ok, false, ch);
      assert.match(r.error, /먼저 저장/);
    }
    assert.deepEqual(readdirSync(out), []);
  } finally { fake.emit('editor:dirty', editor(), false); }
});

test('만들기: 한 번에 하나만, 멈추면 만든 것까지만 남는다', async () => {
  const out = await pick({ l: csv(`성명,학번\n${Array.from({ length: 40 }, (_, i) => `이름${i},${i}`).join('\n')}\n`) });
  home.sent.length = 0;
  const running = call('merge:start', { map: {} });
  assert.ok(await until(() => progress().length >= 2));
  for (const ch of ['merge:start', 'merge:preview']) {
    const r = await call(ch, { map: {} });
    assert.deepEqual([r.ok, r.code], [false, 'BUSY'], ch);
  }
  await ok('merge:cancel');
  const r = await running;
  assert.equal(r.ok, true, r.error);
  const s = r.value.summary;
  assert.ok(s.cancelled > 0 && s.ok >= 2, JSON.stringify(s));
  assert.equal(readdirSync(out).length, s.ok);
});

test('info: 첫 장 이름은 읽어 둔 칸과 첫 줄로 짓고(양식을 다시 읽지 않는다), 이미 있는 파일을 피한 진짜 이름이다', async () => {
  const f = join(dir(), '양식.hwpx');
  await createDocument(f, '{{성명}} {{학번}}');
  const at = new Date(1_700_000_000_000);
  utimesSync(f, at, at);
  const out = await pick({ f });
  assert.equal((await ok('merge:info', { name: '{{성명}}' })).example, '홍길동.hwpx');
  // 크기와 고친 때가 그대로인 깨진 파일: 다시 읽으면 오류가 난다
  writeFileSync(f, Buffer.alloc(statSync(f).size));
  utimesSync(f, at, at);
  put(join(out, '홍길동.hwpx'));
  const r = await ok('merge:info', { name: '{{성명}}' });
  assert.equal(r.form.error, null);
  assert.equal(r.example, '홍길동 (2).hwpx');
  assert.match((await ok('merge:info', { name: '{{없는열}}' })).nameError, /없는열/);
});

test('만들기: 화면이 보여 준 뒤 명단이 바뀌었으면, 그 사이 조용히 다시 읽었어도 거절한다', async () => {
  const l = csv('성명,학번\n가,1\n');
  const out = await pick({ l });
  const seen = await ok('merge:info', {});
  const stamps = { form: seen.form.stamp, list: seen.list.stamp };
  writeFileSync(l, '성명,학번\n가,1\n나,2\n');
  await ok('merge:info', {}); // 창으로 돌아올 때의 읽기. 답이 화면에 닿기 전에 만들기를 눌렀다
  for (const ch of ['merge:start', 'merge:preview']) {
    const r = await call(ch, { map: {}, stamps });
    assert.deepEqual([r.ok, r.code], [false, 'LIST_CHANGED'], ch);
  }
  assert.deepEqual(readdirSync(out), []);
  const now = await ok('merge:info', {});
  assert.equal((await ok('merge:start', { map: {}, stamps: { form: now.form.stamp, list: now.list.stamp } })).summary.ok, 2);
});

test('만들기: 비워 두기로 한 칸은 결과에 한 번 적는다', async () => {
  await pick();
  const r = await ok('merge:start', { map: { 학번: '' } });
  assert.deepEqual(r.blank, ['학번']);
  assert.deepEqual(r.results.map((x) => x.empty), [[], [], []], '줄마다는 적지 않는다');
  const t = shown({ attrs: {}, children: V.sharedNotes(r, ui) }, (s) => s);
  assert.deepEqual(t.filter((s) => s.trim()), ['비워 둔 칸:', '학번']);
});

test('만들기: PDF를 못 만든 장이 있으면 모두 만들었다고 하지 않는다', async () => {
  const f = join(dir(), '양식.docx');
  await createDocument(f, '{{성명}} {{학번}}');
  writeFileSync(`${f}:Zone.Identifier`, '[ZoneTransfer]\r\nZoneId=3\r\n'); // 인터넷에서 받은 문서는 Word를 띄우지 않고 거절한다
  await pick({ f });
  const r = await ok('merge:start', { map: {}, pdf: true });
  assert.deepEqual([r.summary.ok, r.pdfFail], [3, 3]);
  assert.deepEqual(V.doneTexts(r), ['3장을 만들었어요', 'PDF 3개는 만들지 못했어요']);
  assert.deepEqual(V.doneTexts({ summary: { total: 3, ok: 3, fail: 0, cancelled: 0 }, pdfFail: 0, unreachable: [] }), ['3장을 모두 만들었어요']);
  assert.deepEqual(V.doneTexts({ summary: { total: 3, ok: 2, fail: 1, cancelled: 0 }, pdfFail: 1, unreachable: [] }), ['3장 가운데 2장을 만들었어요', 'PDF 1개는 만들지 못했어요']);
});

test('만들기: 못 채운 자리가 있으면 배지·아래 글·읽어 주는 글이 모두 성공이라고 하지 않는다', async () => {
  const f = join(dir(), '양식.hwpx');
  await makeHwpx(f, { body: '{{성명}} {{학번}}', extra: hidden('{{비고}}') });
  await pick({ f, l: csv('성명,학번\n가,1\n나,2\n') });
  const r = await ok('merge:start', { map: {} });
  assert.deepEqual([r.summary.ok, r.unreachable.length], [2, 1]);
  assert.deepEqual(V.doneTexts(r), ['2장을 만들었어요', '채우지 못한 자리가 있어요']);
  const pill = (x) => V.resultPills(V.counts(x.results), x, ui).map((p) => p.attrs.class);
  assert.deepEqual(pill(r), ['pill warn']);
  assert.deepEqual(pill({ ...r, unreachable: [] }), ['pill on']);
  const none = { ...r, summary: { total: 2, ok: 0, fail: 2, cancelled: 0 }, pdfFail: 0 };
  assert.deepEqual(V.doneTexts(none), ['2장 가운데 0장을 만들었어요'], '만든 것이 없으면 자리도 말하지 않는다');
});

test('만들기: 확인한 뒤 명단·양식이 바뀌거나 없어지면 알리고 아무것도 만들지 않는다', async () => {
  const l = csv('성명,학번\n가,1\n');
  const f = join(dir(), '양식.hwpx');
  await createDocument(f, '{{성명}} {{학번}}');
  const out = await pick({ f, l });
  await ok('merge:info', {});
  writeFileSync(l, '성명,학번\n가,1\n나,2\n');
  let r = await call('merge:start', { map: {} });
  assert.deepEqual([r.ok, r.code], [false, 'LIST_CHANGED']);
  assert.equal((await ok('merge:info', {})).list.count, 2, '다시 읽는다');
  rmSync(l);
  r = await call('merge:start', { map: {} });
  assert.deepEqual([r.ok, r.code], [false, 'NO_ROSTER']);
  assert.doesNotMatch(r.error, /[\\/]/, '전체 경로 대신 파일 이름');
  assert.match((await ok('merge:info', {})).list.error, /명단 파일이 없습니다: 명단\.csv/);
  writeFileSync(l, '성명,학번\n가,1\n');
  await ok('merge:info', {});
  rmSync(f);
  r = await call('merge:start', { map: {} });
  assert.deepEqual([r.ok, r.code], [false, 'NO_TEMPLATE']);
  const info = await ok('merge:info', {});
  assert.match(info.form.error, /양식 파일이 없습니다/);
  assert.equal(info.list.count, 1, '다른 단계는 그대로');
  assert.equal(info.out.path, out);
  assert.deepEqual(readdirSync(out), []);
});

test('화면은 경로를 보내지 못한다: 보낸 양식·명단·폴더는 쓰지 않는다', async () => {
  const out = await pick();
  const other = dir();
  await ok('merge:start', { map: {}, form: other, list: other, outDir: other, out: other, template: other });
  assert.deepEqual(readdirSync(other), []);
  assert.equal(readdirSync(out).length, 3);
});

test('파일 메뉴에서도 연다', () => {
  const items = fake.menu[0].submenu.map((x) => x.label);
  assert.ok(items.includes('명단으로 여러 장 만들기…'));
});

// ── 화면 조각 (merge-view.js) ──────────────────────────

const V = globalThis.OKMergeView;
// 번역기가 보는 것과 같은 가짜 요소: 속성·자식만
const ui = {
  h(tag, props = {}, ...children) {
    const { text, ...attrs } = props;
    return { tag, attrs, children: [...(text === undefined ? [] : [text]), ...children.flat().filter((c) => c !== null && c !== undefined && c !== false)], replaceChildren(...c) { this.children = c; } };
  },
  icon: (name) => ({ tag: 'svg', attrs: { name }, children: [] }),
};
/** 화면에 보일 글을 번역기 규칙(data-no-i18n 아래는 그대로)으로 옮겨 차례대로 */
function shown(node, t, skip = false) {
  if (typeof node === 'string') return [skip ? node : t(node)];
  const off = skip || node.attrs['data-no-i18n'] === true;
  const attrs = ['title', 'aria-label', 'placeholder'].map((k) => node.attrs[k]).filter(Boolean).map((v) => (off ? v : t(v)));
  return [...attrs, ...node.children.flatMap((c) => shown(c, t, off))];
}
const dict = (lang) => globalThis.OfficeKitI18n.compile(JSON.parse(readFileSync(join(ROOT, 'src', 'app', 'i18n', `${lang}.json`), 'utf8')), lang).t;

test('화면: 짝은 이 명단에서 사람이 고른 것이 먼저, 없어진 열은 저절로 맞춘 것으로', () => {
  const m = V.chosenMap({ fields: ['가', '나', '다', '라'], columns: ['A', 'B'], auto: { 가: 'A', 나: 'B', 다: null, 라: null }, picked: new Map([['가', 'B'], ['나', '없어진 열'], ['다', '']]) });
  assert.deepEqual([...m], [['가', 'B'], ['나', 'B'], ['다', ''], ['라', null]]);
});

test('화면: 고른 열은 그 양식·명단에서만. 다른 파일이면 모두, 다른 시트나 새로 생긴 열이면 맞는 열이 있는 칸만 버린다', () => {
  const picked = new Map([['학번', ''], ['비고', '메모']]);
  const info = (o = {}) => ({ form: { path: 'f' }, list: { path: 'l', sheet: '1반', columns: ['성명', '메모'], error: null, ...o }, map: { 성명: '성명', 학번: null, 비고: null, ...o.map } });
  const seen = V.seenOf(null, info());
  const kept = (next) => [...V.keepPicks(picked, seen, next)];
  const right = { columns: ['성명', '학번', '메모'], map: { 학번: '학번' } };
  assert.deepEqual(kept(info()), [...picked], '그대로 다시 읽음');
  assert.deepEqual(kept(info({ ...right, path: '다른 명단' })), []);
  assert.deepEqual(kept({ ...info(), form: { path: '다른 양식' } }), []);
  assert.deepEqual(kept(info({ ...right, sheet: '2반' })), [['비고', '메모']], '다른 시트에 학번이 있다');
  assert.deepEqual(kept(info(right)), [['비고', '메모']], '같은 시트에 학번이 새로 생겼다');
  // 열이 있는데도 일부러 비워 둔 칸은 같은 시트를 다시 읽어도 그대로, 시트를 바꾸면 버린다
  const own = V.seenOf(null, info(right));
  assert.deepEqual([...V.keepPicks(picked, own, info({ ...right, columns: ['성명', '학번', '메모', '반'] }))], [...picked]);
  assert.deepEqual([...V.keepPicks(picked, own, info({ ...right, sheet: '2반' }))], [['비고', '메모']]);
  // 잠깐 못 읽은 동안(오류)에는 버리지 않고, 마지막으로 본 것과 견준다
  const broken = { ...info({ columns: [], error: '열려 있어요' }), map: {} };
  assert.deepEqual([...V.keepPicks(picked, own, broken)], [...picked]);
  assert.equal(V.seenOf(own, broken), own);
});

test('화면: 결과는 실패 → 확인할 것 → 만듦 → 안 만듦, 같은 갈래는 명단 차례', () => {
  const r = (line, status, ...notes) => ({ line, status, notes });
  const list = [r(2, 'ok'), { ...r(3, 'ok'), empty: ['학번'] }, r(4, 'fail', '까닭'), r(5, 'cancelled'), r(6, 'ok'), r(7, 'fail', '까닭')];
  assert.deepEqual(V.inOrder(list).map((x) => x.line), [4, 7, 3, 2, 6, 5]);
  assert.deepEqual(V.counts(list), { fail: 2, check: 1, ok: 2, cancelled: 1 });
});

test('화면: 영어·일본어에서 칸·열·파일 이름은 그대로, 채우지 못하는 자리와 메모만 번역된다', () => {
  for (const [lang, sheet] of [['en', 'sheet'], ['ja', 'シート']]) {
    const t = dict(lang);
    assert.ok(t('2026 예산 (시트)').includes(sheet), '이 틀이 있어서 자료를 가려야 한다');
    const row = shown(V.mapRow({ field: '2026 예산 (시트)', index: 0, columns: ['비고 (메모)', '성명 (본문)'], value: null, onpick() {} }, ui), t);
    for (const s of ['2026 예산 (시트)', '비고 (메모)', '성명 (본문)']) assert.ok(row.includes(s), `${lang}: ${s} / ${row}`);
    assert.ok(!row.some((s) => ['열 고르기…', '비워 두기', '골라 주세요'].includes(s)), `${lang}: 단추 글은 번역 ${row}`);

    const res = shown(V.resultRow({ line: 2, out: 'C:\\문서\\예산 (시트)', pdf: 'C:\\문서\\예산 (메모)', status: 'ok', empty: ['금액 (시트)'], notes: ['채우지 못하는 자리라 그대로 남았어요: 비고 (메모)'] }, { ...ui, onopen() {} }), t);
    for (const s of ['금액 (시트)', '예산 (시트)', '예산 (메모)', 'C:\\문서\\예산 (시트)']) assert.ok(res.includes(s), `${lang}: ${s} / ${res}`);
    assert.ok(!res.some((s) => /확인하세요|값이 빈|채우지 못하는|비고 \(메모\)$/.test(s)), `${lang}: ${res}`);

    const note = shown(V.unreachableNote(['비고 (메모)', '금액 (시트)'], ui), t);
    assert.ok(note.at(-1).startsWith('금액 (') && !note.at(-1).includes('시트'), `${lang}: ${note}`);
    assert.ok(note.at(-2).startsWith('비고 (') && !note.at(-2).includes('메모'), `${lang}: ${note}`);
  }
});
