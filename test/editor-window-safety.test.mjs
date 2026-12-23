// 편집 창이 저장 안 한 내용·저장한 파일을 잃지 않는지 (가짜 electron, 파일은 진짜)
//   바꿔 연 문서의 임시 폴더, 복구 사본, 느린 저장, 바깥 변경과 겹친 저장, 긴 파일 이름, Windows 끝내기
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, utimesSync, writeFileSync } from 'node:fs';
import fsm from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { makeFakeElectron } from './helpers/fake-electron.mjs';
import { createTabWindow } from '../src/app/tab-window.mjs';
import { createBlankDocument } from '../src/core/create.mjs';
import { createEditorManager, draftFilesFor, draftOffersFor, draftPathFor } from '../src/app/editor-window.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const put = (p, data = 'x') => { mkdirSync(dirname(p), { recursive: true }); writeFileSync(p, data); };
const WASM = Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]);

async function withPart(bytes, name, text) {
  const z = await JSZip.loadAsync(bytes);
  z.file(name, text);
  return new Uint8Array(await z.generateAsync({ type: 'uint8array' }));
}
const hasPart = async (file, name) => !!(await JSZip.loadAsync(readFileSync(file))).file(name);
const past = (p) => { const d = new Date(Date.now() - 60_000); utimesSync(p, d, d); };

async function rig(t, extra = {}) {
  const base = mkdtempSync(join(tmpdir(), 'ok-editor-safety-'));
  const ud = join(base, 'ud');
  const docs = join(base, '문서');
  mkdirSync(docs, { recursive: true });
  const v = join(base, 'vendor');
  put(join(v, 'studio', 'index.html'));
  put(join(v, 'studio', 'rhwp_bg.wasm'), WASM);
  for (const f of ['index.js', 'transport.js', 'document-agent-contract.js']) put(join(v, 'sdk', f), 'export {};');
  put(join(v, 'office', 'index.html'));
  put(join(v, 'office', 'x2t', 'x2t.js'));
  put(join(v, 'office', 'x2t', 'x2t.wasm'), WASM);
  put(join(v, 'office', 'editor', 'LICENSE.txt'));
  put(join(v, 'office', 'editor', 'sdkjs', 'common', 'AllFonts.js'));
  put(join(v, 'office', 'VERSION.json'), JSON.stringify({ onlyoffice: { version: '9', build: '9' }, files: {} }));
  for (const f of ['host.html', 'host.js', 'host.css', 'office-preload.cjs']) put(join(v, 'office-host', f));
  const fake = makeFakeElectron({ version: '0-test' });
  const mgr = createEditorManager({
    app: fake.app, WebContentsView: fake.WebContentsView,
    hostFor: () => createTabWindow({ BaseWindow: fake.BaseWindow, WebContentsView: fake.WebContentsView, show: false }),
    ipcMain: fake.ipcMain, session: fake.session, dialog: fake.dialog, shell: fake.shell, nativeTheme: fake.nativeTheme,
    appRoot: base, userData: ud,
    dirs: { studio: join(v, 'studio'), sdk: join(v, 'sdk'), host: join(ROOT, 'src', 'app', 'editor'), office: join(v, 'office'), officeHost: join(v, 'office-host') },
    fonts: { ensureFonts: async () => null }, fixups: { applyFixups: async (_e, bytes) => ({ bytes, applied: [] }) },
    userName: '시험', log: () => {}, ...extra,
  });
  t.after(async () => {
    await mgr.closeAll({ force: true });
    fake.app.emit('will-quit');
    await mgr.dispose();
    rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  });
  const lastWc = () => fake.views.filter((x) => x.opts?.webPreferences?.partition).at(-1).webContents;
  /** 문서를 열고 편집기가 문서를 받은 데까지 */
  async function open(p, opts) {
    await mgr.openEditor(p, opts);
    const wc = lastWc();
    const g = await fake.invoke(wc, 'editor:get-document');
    assert.equal(g.ok, true, g.error);
    return { wc, doc: g.value };
  }
  let seq = 0;
  /** 옛 형식 문서를 바꿔 연 것처럼 → { src, temp, wc } */
  async function openConverted(name, from = 'doc', to = 'docx', { keepSrc = false } = {}) {
    const src = join(docs, `${name}.${from}`);
    if (!keepSrc) put(src, 'old');
    const temp = join(ud, 'converted', `시험-${++seq}`, `${name}.${to}`);
    mkdirSync(dirname(temp), { recursive: true });
    await createBlankDocument(temp);
    return { src, temp, ...(await open(temp, { convertedFrom: src })) };
  }
  const notices = (wc) => wc.sent.filter((s) => s.channel === 'editor:external-change');
  return { base, ud, docs, fake, mgr, open, openConverted, lastWc, notices };
}

// ── 바꿔 연 문서 (옛 형식 → 임시 사본) ─────────────────────

test('바꿔 연 문서의 다른 이름으로 저장: 처음 자리는 원본 옆', async (t) => {
  const { docs, fake, mgr, openConverted } = await rig(t);
  const { temp, wc } = await openConverted('보고');
  const mine = await withPart(readFileSync(temp), 'mine.txt', '내 편집');
  const target = join(docs, '보고.docx');
  fake.saveDialogAnswers.push({ canceled: false, filePath: target });
  const r = await fake.invoke(wc, 'editor:save-as', mine, 'docx');
  assert.equal(fake.saveDialogs.at(-1).defaultPath, target, '임시 폴더가 아니라 원본 옆을 권한다');
  assert.equal(r.ok, true, r.error);
  await mgr.close(target);
  assert.equal(await hasPart(target, 'mine.txt'), true, '닫은 뒤에도 남는다');
});

test('앱의 임시 사본 폴더 안에는 저장하지 않는다 (곧 지워지는 자리)', async (t) => {
  const { ud, fake, mgr, openConverted } = await rig(t);
  const { temp, wc } = await openConverted('계획');
  const mine = await withPart(readFileSync(temp), 'mine.txt', '내 편집');
  for (const target of [temp, join(dirname(temp), '계획 최종.docx'), join(ud, 'converted', '다른.docx')]) {
    for (const [channel, arg] of [['editor:save-as', 'docx'], ['editor:save', { reason: 'user' }]]) {
      fake.saveDialogAnswers.push({ canceled: false, filePath: target });
      const r = await fake.invoke(wc, channel, mine, arg);
      assert.equal(r.ok, false, `${channel} ${target}`);
      assert.equal(r.code, 'TEMP_FOLDER');
    }
  }
  assert.equal(mgr.isOpen(temp), true, '편집은 그대로 이어진다');
  assert.equal(existsSync(temp), true);
});

test('바꿔 연 문서의 내려받기도 원본 옆을 권한다', async (t) => {
  const { docs, fake, openConverted } = await rig(t);
  const { wc } = await openConverted('명단', 'xls', 'xlsx');
  await fake.invoke(wc, 'editor:download', '명단.pdf', new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d]), 'application/pdf');
  assert.equal(dirname(fake.saveDialogs.at(-1).defaultPath), docs);
});

test('AI가 고친 바꿔 연 문서는 닫을 때 묻는다: 저장·저장 안 함·취소', async (t) => {
  const { docs, fake, mgr, openConverted } = await rig(t);
  const aiEdit = async (temp) => { writeFileSync(temp, await withPart(readFileSync(temp), 'ai.txt', 'AI')); mgr.notifyExternalChange(temp); };

  const a = await openConverted('매출', 'xls', 'xlsx');
  await aiEdit(a.temp); // 편집 창은 다시 불러와 '바뀜 없음'으로 답한다 (fake.replies 기본 false)
  fake.dialogAnswers.push(2);
  assert.equal(await mgr.close(a.temp), false, '취소하면 그대로');
  assert.equal(existsSync(a.temp), true);
  const target = join(docs, '매출.xlsx');
  fake.dialogAnswers.push(0);
  fake.saveDialogAnswers.push({ canceled: false, filePath: target });
  assert.equal(await mgr.close(a.temp), true);
  assert.equal(await hasPart(target, 'ai.txt'), true, 'AI가 고친 내용이 원본 옆에 저장된다');
  assert.equal(existsSync(dirname(a.temp)), false, '임시 사본은 지운다');

  // 저장 자리를 고르지 않으면 닫지 않는다
  const b = await openConverted('지출', 'xls', 'xlsx');
  await aiEdit(b.temp);
  fake.dialogAnswers.push(0);
  assert.equal(await mgr.close(b.temp), false);
  assert.equal(existsSync(b.temp), true);
  fake.dialogAnswers.push(1);
  assert.equal(await mgr.close(b.temp), true, '저장 안 함');

  // 바뀐 것이 없으면 묻지 않는다
  const c = await openConverted('재고', 'xls', 'xlsx');
  const n = fake.dialogs.length;
  assert.equal(await mgr.close(c.temp), true);
  assert.equal(fake.dialogs.length, n);
  assert.equal(mgr.originalOf(c.temp), null, '닫힌 문서');
  const d = await openConverted('원본', 'xls', 'xlsx');
  assert.equal(mgr.originalOf(d.temp), d.src, '앱이 새 파일 자리를 정할 때 쓴다');
});

// ── 복구 사본 ────────────────────────────────────────────

test('편집기가 문서를 받기 전에 닫아도 복구 사본을 지우지 않는다', async (t) => {
  const { ud, docs, fake, mgr, open, lastWc } = await rig(t);
  const p = join(docs, '메모.docx');
  await createBlankDocument(p);
  const draft = draftPathFor(ud, p);
  put(draft, await withPart(readFileSync(p), 'draft.txt', '저장 안 한 내용'));
  past(p);
  await mgr.openEditor(p);
  assert.equal(await mgr.close(p), true);
  assert.equal(existsSync(draft), true);
  // 화면이 죽은 뒤 다시 불러오기 전에 닫아도
  const { wc } = await open(p);
  await fake.invoke(wc, 'editor:draft', 'discard');
  await fake.invoke(wc, 'editor:save', await withPart(readFileSync(p), 'draft.txt', '2'), { reason: 'auto' });
  past(p);
  fake.crash(lastWc());
  assert.equal(await mgr.close(p), true);
  assert.equal(existsSync(draft), true);
});

test('복구하다 실패한 창을 닫아도 복구 사본을 지우지 않는다', async (t) => {
  const { ud, docs, fake, mgr, open } = await rig(t);
  const p = join(docs, '메모.docx');
  await createBlankDocument(p);
  const draft = draftPathFor(ud, p);
  const bytes = await withPart(readFileSync(p), 'draft.txt', '저장 안 한 내용');
  put(draft, bytes);
  past(p);
  let { wc, doc } = await open(p);
  assert.ok(doc.draft);
  assert.equal((await fake.invoke(wc, 'editor:draft', 'read')).ok, true);
  assert.equal(await mgr.close(p), true); // 못 연 창은 '바뀜 없음'으로 답한다
  assert.equal(draftOffersFor(ud, p).length, 1);
  // 제대로 복구한 창에서 '저장 안 함'을 고르면 지운다
  ({ wc, doc } = await open(p));
  assert.ok(doc.draft, '다시 묻는다');
  await fake.invoke(wc, 'editor:draft', 'read');
  fake.replies.set(wc.id, true);
  fake.dialogAnswers.push(1);
  assert.equal(await mgr.close(p), true);
  assert.deepEqual(draftFilesFor(ud, p), []);
  // 복구한 내용을 저장해도 지운다
  put(draft, bytes);
  past(p);
  ({ wc } = await open(p));
  await fake.invoke(wc, 'editor:draft', 'read');
  assert.equal((await fake.invoke(wc, 'editor:save', bytes, { reason: 'user' })).ok, true);
  assert.deepEqual(draftFilesFor(ud, p), []);
});

test('한글: 다른 이름으로 저장하면 옛 문서의 복구 사본을 지운다', async (t) => {
  const { ud, docs, fake, mgr, open } = await rig(t);
  const p = join(docs, '공문.hwpx');
  await createBlankDocument(p);
  const { wc } = await open(p);
  const bytes = new Uint8Array(readFileSync(p));
  assert.equal((await fake.invoke(wc, 'editor:save', bytes, { reason: 'auto' })).ok, true);
  assert.equal(existsSync(draftPathFor(ud, p)), true);
  const target = join(docs, '공문 사본.hwpx');
  fake.saveDialogAnswers.push({ canceled: false, filePath: target });
  assert.equal((await fake.invoke(wc, 'editor:save-as', bytes, 'hwpx')).ok, true);
  assert.equal(existsSync(draftPathFor(ud, p)), false);
  await mgr.close(target);
});

// ── 저장 ─────────────────────────────────────────────────

test('내보내기가 15초를 넘겨도 사용자가 시킨 저장은 받는다', async (t) => {
  const { docs, fake, mgr, open } = await rig(t);
  const p = join(docs, '큰 표.xlsx');
  await createBlankDocument(p);
  const { wc } = await open(p);
  const mine = await withPart(readFileSync(p), 'mine.txt', '1');
  const realNow = Date.now;
  t.after(() => { Date.now = realNow; });
  fake.noUserAct = true;
  // 닫기 확인창의 '저장' (main이 시킨 명령이 끝나기 전)
  fake.commandAnswer = async (w) => {
    Date.now = () => realNow() + 60_000;
    try { const r = await fake.invoke(w, 'editor:save', mine, { reason: 'user' }); assert.equal(r.ok, true, r.error); return r.ok; } finally { Date.now = realNow; }
  };
  fake.replies.set(wc.id, true);
  fake.dialogAnswers.push(0);
  assert.equal(await mgr.close(p), true);
  assert.equal(await hasPart(p, 'mine.txt'), true);

  // host 화면의 '저장' 단추: 누른 때를 host가 먼저 알린다
  fake.commandAnswer = null;
  const { wc: w2 } = await open(p);
  w2.emit('input-event', {}, { type: 'mouseDown' });
  fake.emit('editor:save-start', w2);
  Date.now = () => realNow() + 60_000;
  let r = await fake.invoke(w2, 'editor:save', mine, { reason: 'user' });
  assert.equal(r.ok, true, r.error);
  // 한 번 쓰면 끝: 그 뒤 편집기가 혼자 보낸 저장은 막는다
  r = await fake.invoke(w2, 'editor:save', mine, { reason: 'user' });
  assert.equal(r.code, 'NO_USER_ACTION');
  // 누른 것이 없는데 시작했다고만 하면 받지 않는다
  fake.emit('editor:save-start', w2);
  r = await fake.invoke(w2, 'editor:save', mine, { reason: 'user' });
  assert.equal(r.code, 'NO_USER_ACTION');
});

test('저장 직전에 바깥에서 바뀐 문서는 덮어쓰지 않고 알리고, 다시 저장하면 덮어쓴다', async (t) => {
  const { docs, fake, mgr, open, notices } = await rig(t);
  for (const name of ['공유.docx', '공유.hwpx']) {
    const p = join(docs, name);
    await createBlankDocument(p);
    const { wc } = await open(p);
    const mine = name.endsWith('hwpx') ? new Uint8Array(readFileSync(p)) : await withPart(readFileSync(p), 'mine.txt', '1');
    const theirs = await withPart(readFileSync(p), 'theirs.txt', '2');
    writeFileSync(p, theirs);
    let r = await fake.invoke(wc, 'editor:save', mine, { reason: 'user' });
    assert.equal(r.ok, true, r.error);
    assert.deepEqual(r.value, { canceled: true, conflict: true });
    assert.equal(await hasPart(p, 'theirs.txt'), true, '다른 곳에서 바꾼 내용이 남는다');
    assert.equal(notices(wc).length, 1, '바뀐 문서 알림 띠');
    assert.equal(notices(wc)[0].data.missing, false);
    r = await fake.invoke(wc, 'editor:save', mine, { reason: 'user' });
    assert.equal(r.value.name, name, '알림을 보고 다시 저장하면 내 편집으로');
    assert.equal(await hasPart(p, 'theirs.txt'), false);
    // 시각만 바뀐 것은 다른 내용이 아니다
    past(p);
    r = await fake.invoke(wc, 'editor:save', mine, { reason: 'user' });
    assert.equal(r.value.name, name);
    await mgr.close(p);
  }
});

test('닫기 확인창의 저장이 바깥 변경과 겹치면 닫지 않고, 다시 닫을 때 저장된다', async (t) => {
  const { docs, fake, mgr, open } = await rig(t);
  const p = join(docs, '공유.docx');
  await createBlankDocument(p);
  const { wc } = await open(p);
  const mine = await withPart(readFileSync(p), 'mine.txt', '1');
  writeFileSync(p, await withPart(readFileSync(p), 'theirs.txt', '2'));
  fake.replies.set(wc.id, true);
  fake.commandAnswer = async (w) => { const r = await fake.invoke(w, 'editor:save', mine, { reason: 'user' }); return r.ok && !r.value.canceled; };
  fake.dialogAnswers.push(0);
  assert.equal(await mgr.close(p), false);
  assert.equal(mgr.isOpen(p), true);
  fake.dialogAnswers.push(0);
  assert.equal(await mgr.close(p), true);
  assert.equal(await hasPart(p, 'mine.txt'), true);
});

test('긴 파일 이름(255자까지)도 저장하고, 복구 사본도 남긴다', async (t) => {
  const { docs, fake, open } = await rig(t);
  const p = join(docs, `${'가'.repeat(240)}.docx`);
  // 만들기 도구는 임시 이름이 길어질 수 있어 짧은 이름으로 만들어 옮긴다
  const short = join(docs, '짧은.docx');
  await createBlankDocument(short);
  writeFileSync(p, readFileSync(short));
  const { wc } = await open(p);
  const mine = await withPart(readFileSync(p), 'mine.txt', '1');
  const r = await fake.invoke(wc, 'editor:save', mine, { reason: 'user' });
  assert.equal(r.ok, true, r.error);
  assert.equal(await hasPart(p, 'mine.txt'), true);
  assert.deepEqual(readdirSync(docs).filter((f) => f.endsWith('.tmp')), []);
  // 255자를 넘는 이름은 폴더가 아니라 이름을 탓한다
  fake.saveDialogAnswers.push({ canceled: false, filePath: join(docs, `${'나'.repeat(260)}.docx`) });
  const long = await fake.invoke(wc, 'editor:save-as', mine, 'docx');
  assert.equal(long.ok, false);
  assert.match(long.error, /이름이 너무 길/);
  assert.equal(basename(p).length, 245);
});

// ── Windows 끝내기·로그아웃 ────────────────────────────────

test('Windows를 끝낼 때: 바뀐 편집 탭마다 복구 사본을 남기게 한다', async (t) => {
  const { ud, docs, fake, mgr, open } = await rig(t);
  const a = join(docs, '바뀜.docx');
  const b = join(docs, '그대로.docx');
  const c = join(docs, '바뀜.hwpx');
  for (const p of [a, b, c]) await createBlankDocument(p);
  const wa = (await open(a)).wc;
  await open(b);
  const wcC = (await open(c)).wc;
  fake.emit('editor:dirty', wa, true);
  fake.emit('editor:dirty', wcC, true);
  const file = new Map([[wa.id, a], [wcC.id, c]]);
  fake.commandAnswer = async (w, command) => {
    if (command !== 'autosave') return false;
    return (await fake.invoke(w, 'editor:save', new Uint8Array(readFileSync(file.get(w.id))), { reason: 'auto' })).ok;
  };
  assert.equal(await mgr.saveDrafts(), 2);
  assert.deepEqual(fake.commands, ['autosave', 'autosave']);
  assert.equal(existsSync(draftPathFor(ud, a)), true);
  assert.equal(existsSync(draftPathFor(ud, c)), true);
  assert.equal(existsSync(draftPathFor(ud, b)), false);
});

// ── 답하지 않은 복구 사본 ────────────────────────────────

/** 이전에 비정상으로 끝난 창이 남긴 자동 저장 사본: 문서보다 새롭다 */
async function crashed(ud, p, name = 'old.txt') {
  if (!existsSync(p)) await createBlankDocument(p);
  put(draftPathFor(ud, p), await withPart(readFileSync(p), name, '저장 안 한 내용'));
  past(p);
}
const zipHas = async (bytes, name) => !!(await JSZip.loadAsync(bytes)).file(name);
const auto = (fake, wc, bytes) => fake.invoke(wc, 'editor:save', bytes, { reason: 'auto' });

test("'복구 / 버리기'에 답하지 않고 입력해도 자동 저장이 그 사본을 덮어쓰지 않는다", async (t) => {
  const { ud, docs, fake, mgr, open } = await rig(t);
  for (const name of ['메모.docx', '공문.hwpx']) {
    const p = join(docs, name);
    await crashed(ud, p);
    let { wc, doc } = await open(p);
    assert.ok(doc.draft, name);
    const today = await withPart(readFileSync(p), 'today.txt', '1');
    let r = await auto(fake, wc, today);
    assert.equal(r.value?.draft, true, r.error);
    r = await fake.invoke(wc, 'editor:draft', 'read');
    assert.equal(r.ok, true, r.error);
    assert.equal(await zipHas(r.value.bytes, 'old.txt'), true, '띠가 권한 그 내용');
    // 그 사이 친 내용도 잃지 않는다: 다음 사본으로 권한다
    assert.ok(r.value.next, '오늘 친 내용');
    r = await fake.invoke(wc, 'editor:draft', 'read');
    assert.equal(await zipHas(r.value.bytes, 'today.txt'), true);
    // 또 비정상으로 끝나도 둘 다 남는다
    await mgr.closeAll({ force: true });
    ({ wc, doc } = await open(p));
    const seen = [];
    for (let d = doc.draft; d;) {
      r = await fake.invoke(wc, 'editor:draft', 'read');
      seen.push(await zipHas(r.value.bytes, 'old.txt') ? 'old' : 'today');
      d = (await fake.invoke(wc, 'editor:draft', 'keep')).value.next;
      assert.ok(d, '되돌리면 다시 권한다');
      const next = (await fake.invoke(wc, 'editor:draft', 'discard')).value.next;
      d = next ?? null;
    }
    assert.deepEqual(seen.sort(), ['old', 'today']);
    await mgr.close(p);
    assert.deepEqual(draftOffersFor(ud, p), []);
  }
});

test("'복구 / 버리기'에 답하지 않고 저장해도 다음에 다시 권한다", async (t) => {
  const { ud, docs, fake, mgr, open } = await rig(t);
  for (const name of ['메모.docx', '공문.hwpx']) {
    const p = join(docs, name);
    await crashed(ud, p);
    let { wc, doc } = await open(p);
    const mtimeMs = doc.draft.mtimeMs;
    fake.noUserAct = false;
    const r = await fake.invoke(wc, 'editor:save', await withPart(readFileSync(p), 'today.txt', '1'), { reason: 'user' });
    assert.equal(r.ok, true, r.error);
    assert.equal(await mgr.close(p), true);
    ({ wc, doc } = await open(p));
    assert.ok(doc.draft, '문서가 더 새로워도 답할 때까지 권한다');
    assert.equal(Math.round(doc.draft.mtimeMs), Math.round(mtimeMs));
    assert.deepEqual((await fake.invoke(wc, 'editor:draft', 'discard')).value, { discarded: true });
    await mgr.close(p);
    assert.equal((await open(p)).doc.draft, null, '버리면 끝');
  }
});

test('답하지 않은 사본은 이름을 바꿔 저장해도 남고, 바꿔 연 문서면 새 파일을 따라간다', async (t) => {
  const { ud, docs, fake, mgr, open, openConverted } = await rig(t);
  const p = join(docs, '메모.docx');
  await crashed(ud, p);
  const { wc } = await open(p);
  const copy = join(docs, '메모 사본.docx');
  fake.saveDialogAnswers.push({ canceled: false, filePath: copy });
  const mine = await withPart(readFileSync(p), 'today.txt', '1');
  assert.equal((await fake.invoke(wc, 'editor:save-as', mine, 'docx')).ok, true);
  assert.equal(draftOffersFor(ud, p).length, 1, '옛 파일 몫');
  const r = await fake.invoke(wc, 'editor:draft', 'read');
  assert.equal(await zipHas(r.value.bytes, 'old.txt'), true, '띠는 그대로 쓸 수 있다');
  await fake.invoke(wc, 'editor:draft', 'keep');
  await mgr.close(copy);
  assert.equal(draftOffersFor(ud, p).length, 1);

  const src = join(docs, '표.xls');
  const blank = join(docs, '빈.xlsx');
  await createBlankDocument(blank);
  put(src, 'old'); past(src);
  put(draftPathFor(ud, src, 'xlsx'), await withPart(readFileSync(blank), 'old.txt', '1'));
  const c = await openConverted('표', 'xls', 'xlsx', { keepSrc: true });
  assert.ok(c.doc.draft);
  const target = join(docs, '표.xlsx');
  fake.saveDialogAnswers.push({ canceled: false, filePath: target });
  assert.equal((await fake.invoke(c.wc, 'editor:save', new Uint8Array(readFileSync(c.temp)), { reason: 'user' })).ok, true);
  await mgr.close(target);
  assert.ok((await open(target)).doc.draft, '새 파일에서 이어서 권한다');
});

test('복구한 뒤 자동 저장·저장하면 그 사본은 지우고, 답하지 않은 다른 사본은 남긴다', async (t) => {
  const { ud, docs, fake, mgr, open } = await rig(t);
  const p = join(docs, '메모.docx');
  await crashed(ud, p, 'a.txt');
  await open(p);
  await mgr.closeAll({ force: true });
  await new Promise((r) => setTimeout(r, 20));
  await crashed(ud, p, 'b.txt');
  const { wc } = await open(p);
  assert.equal(draftOffersFor(ud, p).length, 2);
  const r = await fake.invoke(wc, 'editor:draft', 'read');
  assert.equal(await zipHas(r.value.bytes, 'b.txt'), true, '새 것부터');
  assert.equal((await auto(fake, wc, r.value.bytes)).ok, true);
  assert.equal(draftOffersFor(ud, p).length, 1);
  assert.equal(existsSync(draftPathFor(ud, p)), true);
  assert.equal((await fake.invoke(wc, 'editor:save', r.value.bytes, { reason: 'user' })).ok, true);
  assert.equal(existsSync(draftPathFor(ud, p)), false);
  const left = draftOffersFor(ud, p);
  assert.equal(left.length, 1);
  assert.equal(await hasPart(left[0].file, 'a.txt'), true);
});

test('닫기 확인창에서 저장하는 동안 고친 내용이 있으면 다시 묻는다', async (t) => {
  const { docs, fake, mgr, open } = await rig(t);
  const p = join(docs, '메모.docx');
  await createBlankDocument(p);
  const base = new Uint8Array(readFileSync(p));
  const { wc } = await open(p);
  let saves = 0;
  fake.commandAnswer = async (w) => {
    saves += 1;
    return (await fake.invoke(w, 'editor:save', await withPart(base, `save${saves}.txt`, '1'), { reason: 'user' })).ok;
  };
  // 저장 → 그 사이 고침 → 취소: 닫지 않는다
  fake.replies.set(wc.id, [true, true]);
  fake.dialogAnswers.push(0, 2);
  assert.equal(await mgr.close(p), false);
  assert.equal(mgr.isOpen(p), true, '고친 내용이 있는 창을 닫지 않는다');
  // 저장 → 그 사이 고침 → 다시 저장 → 닫힘
  fake.replies.set(wc.id, [true, true, false]);
  fake.dialogAnswers.push(0, 0);
  assert.equal(await mgr.close(p), true);
  assert.equal(saves, 3);
  assert.equal(await hasPart(p, 'save3.txt'), true);
});

/** 복구 사본을 옮기지도 복사하지도 못하게 (백신·동기화가 잡고 있을 때처럼) */
async function blockMoves(fn) {
  const { renameSync, copyFileSync } = fsm;
  const bad = (f) => (a, b, ...x) => {
    if (/office-drafts.*\.\d+(-\d+)?\.\w+$/.test(String(b))) throw Object.assign(new Error('EPERM'), { code: 'EPERM' });
    return f(a, b, ...x);
  };
  Object.assign(fsm, { renameSync: bad(renameSync), copyFileSync: bad(copyFileSync) });
  syncBuiltinESMExports();
  try { return await fn(); } finally { Object.assign(fsm, { renameSync, copyFileSync }); syncBuiltinESMExports(); }
}

test('복구 사본을 옮기지 못했을 때도 답하지 않은 사본·열지 못한 사본을 지우거나 덮어쓰지 않는다', async (t) => {
  const { ud, docs, fake, mgr, open } = await rig(t);
  const p = join(docs, '메모.docx');
  const live = draftPathFor(ud, p);
  const base = async (name) => withPart(readFileSync(p), name, '1');
  const start = async () => { rmSync(live, { force: true }); await crashed(ud, p); const r = await open(p); assert.ok(r.doc.draft); return r.wc; };
  const draft = (wc, op) => fake.invoke(wc, 'editor:draft', op);
  await blockMoves(async () => {
    // 복구한 뒤 자동 저장: 같은 자리에 쓴 새 사본을 지우지 않는다
    let wc = await start();
    assert.equal((await draft(wc, 'read')).ok, true);
    assert.equal((await auto(fake, wc, await base('restored.txt'))).ok, true);
    assert.equal(await hasPart(live, 'restored.txt'), true, '방금 쓴 사본');
    await mgr.close(p);
    assert.equal(existsSync(live), false, '그 뒤 정상 닫기');

    // 편집기가 열지 못함(keep) → 다시 권하고, 자동 저장이 덮어쓰지 않고, 닫아도 남는다
    wc = await start();
    await draft(wc, 'read');
    assert.ok((await draft(wc, 'keep')).value.next, '다시 권한다');
    assert.equal((await auto(fake, wc, await base('new.txt'))).ok, false);
    assert.equal(await hasPart(live, 'old.txt'), true);
    await mgr.close(p);
    assert.equal(await hasPart(live, 'old.txt'), true);

    // 복구했지만 저장하지도 버리지도 않고 닫음
    wc = await start();
    await draft(wc, 'read');
    await mgr.close(p);
    assert.equal(await hasPart(live, 'old.txt'), true);

    // 답하지 않고 저장: 문서가 더 새로워져도 다음에 다시 권한다
    wc = await start();
    assert.equal((await fake.invoke(wc, 'editor:save', await base('saved.txt'), { reason: 'user' })).ok, true);
    await mgr.close(p);
    assert.ok((await open(p)).doc.draft);
    // '저장 안 함'·버리기는 지운다
    wc = fake.views.at(-1).webContents;
    assert.deepEqual((await draft(wc, 'discard')).value, { discarded: true });
    assert.equal(existsSync(live), false);
    assert.equal((await auto(fake, wc, await base('new.txt'))).ok, true);
    await mgr.close(p);
    wc = await start();
    await draft(wc, 'read');
    fake.replies.set(wc.id, true);
    fake.dialogAnswers.push(1);
    await mgr.close(p);
    assert.equal(existsSync(live), false);
  });
  // 다시 옮길 수 있게 되면 자동 저장이 그때 옮긴다
  let wc;
  await blockMoves(async () => { wc = await start(); await draft(wc, 'read'); await draft(wc, 'keep'); });
  assert.equal((await auto(fake, wc, await base('new.txt'))).ok, true);
  assert.equal(await hasPart(live, 'new.txt'), true);
  assert.equal(await hasPart(draftOffersFor(ud, p)[0].file, 'old.txt'), true);
  assert.equal(await zipHas((await draft(wc, 'read')).value.bytes, 'old.txt'), true, '띠도 옮긴 사본을 가리킨다');
});
