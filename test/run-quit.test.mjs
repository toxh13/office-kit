// 만드는 중(명단으로 여러 장·한글 → HWPX 일괄 변환)에 앱을 끝내거나 창·탭을 닫으면: 먼저 묻고, 하던 문서까지 마친 뒤 닫는다.
// 진짜 main.mjs + 가짜 electron. 프로그램(COM)·인터넷·진짜 AI는 쓰지 않는다
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { makeFakeElectron, installFakeElectron } from './helpers/fake-electron.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function until(fn, ms = 20_000, step = 5) {
  for (const end = Date.now() + ms; ;) {
    const v = await fn();
    if (v || Date.now() > end) return v;
    await sleep(step);
  }
}
const put = (p, data = 'x') => { mkdirSync(dirname(p), { recursive: true }); writeFileSync(p, data); };
globalThis.fetch = async (url) => { throw new Error('진짜 fetch를 불렀다: ' + url); };

let base; let fake; let boots = 0; let core;
const savedArgv = process.argv;
const savedEnv = { ...process.env };
before(async () => {
  base = mkdtempSync(join(tmpdir(), 'ok-run-quit-'));
  const vendor = join(base, 'vendor');
  put(join(vendor, 'rhwp-studio', 'index.html'), '<!doctype html><title>studio</title>');
  put(join(vendor, 'rhwp-studio', 'assets', 'rhwp_bg-test.wasm'), Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]));
  for (const f of ['index.js', 'transport.js', 'document-agent-contract.js']) put(join(vendor, 'rhwp-editor-sdk', f), 'export {};');
  for (const k of ['OFFICEKIT_SMOKE', 'OFFICEKIT_SMOKE_EDITOR', 'OFFICEKIT_EDITOR_TEST', 'OFFICEKIT_DOC_WINDOW', 'OFFICEKIT_AI_MODULE']) delete process.env[k];
  // 일괄 변환이 한컴을 띄우지 않게: 설치된 프로그램을 찾지 못하게 한다 (core를 부르기 전에)
  Object.assign(process.env, { OFFICEKIT_EDITOR_VENDOR: vendor, OFFICEKIT_POWERSHELL: join(base, '없는.exe') });
  core = await import('../src/core/index.mjs');
  process.argv = [process.argv[0]];
  fake = makeFakeElectron({});
  installFakeElectron(fake);
  // 진짜처럼: before-quit을 막지 않으면 끝난다
  fake.app.quit = function quit() {
    this.quitCalls += 1;
    let prevented = false;
    this.emit('before-quit', { preventDefault: () => { prevented = true; } });
    if (!prevented) fake.quitDone += 1;
  };
});
function shutdown() {
  fake.app.emit('will-quit');
  for (const w of fake.BaseWindow.getAllWindows()) w.destroy();
}
after(async () => {
  shutdown();
  await sleep(100);
  process.argv = savedArgv;
  for (const k of Object.keys(process.env)) if (!(k in savedEnv)) delete process.env[k];
  Object.assign(process.env, savedEnv);
  process.on('exit', () => rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 })); // 감시를 닫는 중에 지우면 Windows에서 가끔 끝나지 않는다
});

const ROWS = 12;
/** 새로 켠 앱: 다른 한글 문서가 편집 탭에 있고, 양식·명단·저장 폴더를 고른 상태 */
async function boot({ windows = 1, seeded = false } = {}) {
  if (boots++) shutdown();
  fake.app.removeAllListeners();
  fake.ipcMain.handlers.clear(); fake.ipcMain.listeners.clear();
  for (const k of ['windows', 'views', 'dialogs', 'dialogAnswers', 'openDialogAnswers']) fake[k].length = 0;
  Object.assign(fake.app, { quitCalls: 0 });
  fake.quitDone = 0;
  const docs = join(base, `문서${boots}`);
  const ud = join(base, `ud${boots}`);
  const out = join(docs, '만든 것');
  mkdirSync(out, { recursive: true });
  fake.app.paths.documents = docs;
  process.env.OFFICEKIT_USER_DATA = ud;
  const doc = join(docs, '공문.hwpx');
  await core.createDocument(doc, seeded ? '{{성명}}' : '# 공문');
  const docOf = (i) => join(docs, `공문${i}.hwpx`);
  for (let i = 1; i < windows; i++) await core.createDocument(docOf(i), '# 공문');
  const form = join(docs, '신청서.hwpx');
  await core.createDocument(form, '# 신청서\n\n성명: {{성명}}');
  const list = join(docs, '명단.csv');
  writeFileSync(list, `성명\n${Array.from({ length: ROWS }, (_, i) => `이름${i}`).join('\n')}\n`, 'utf8');
  const session = { v: 1, at: 2000, explorer: false, finalized: true, windows: Array.from({ length: windows }, (_, i) => ({ bounds: { x: 100, y: 80, width: 1300, height: 850 }, maximized: false, active: 1, tabs: [{ type: 'editor', path: i ? docOf(i) : doc }] })) };
  put(join(ud, 'settings.json'), JSON.stringify({ lastTabSession: session, tabSession: session }));
  await import(`${pathToFileURL(join(ROOT, 'src', 'app', 'main.mjs')).href}?quit=${boots}`);
  const viewWc = () => fake.windows[0]?.contentView.children.map((v) => v.webContents).find((wc) => wc?.mainFrame.url.endsWith('?view=home'));
  const editor = () => fake.views.find((v) => v.opts?.webPreferences?.partition && !v.webContents.isDestroyed())?.webContents;
  assert.ok(await until(() => viewWc() && editor()), '탭 창과 편집 탭');
  const home = viewWc();
  const pickAll = async (wc) => {
    for (const [ch, p] of [['merge:pickForm', form], ['merge:pickList', list], ['merge:pickOut', out]]) {
      fake.openDialogAnswers.push({ canceled: false, filePaths: [p] });
      assert.equal((await fake.invokeFrom(wc, ch)).ok, true, ch);
    }
  };
  if (!seeded) await pickAll(home);
  const files = () => readdirSync(out);
  const app = {
    docs, out, list, home, files, stopping: () => app.home.sent.filter((s) => s.data?.stopping === true).map((s) => s.channel), pickAll, call: (ch, ...args) => fake.invokeFrom(app.home, ch, ...args), window: fake.windows[0], editor: editor(),
    temp: () => files().filter((f) => f.startsWith('~officekit-')),
    progress: (ch) => app.home.sent.filter((s) => s.channel === ch).length,
    done: false,
  };
  // 앱이 정말 끝나는 순간의 저장 폴더를 적어 둔다
  fake.app.on('before-quit', () => { if (!fake.windows.some((w) => !w.isDestroyed())) app.atQuit ??= { done: app.done, temp: app.temp() }; });
  return app;
}
/** 만들기 시작 → 한 장이 끝나고 다음 장을 만드는 중일 때까지 기다린다 → { result: 끝나면 나오는 답 } */
async function start(app, ch = 'merge:start', args = { map: {}, pdf: true }) {
  app.done = false;
  const kind = ch.replace('start', 'progress');
  const seen = app.progress(kind);
  const result = app.call(ch, args).then((r) => { app.done = true; return r; });
  assert.ok(await until(() => app.done || app.progress(kind) > seen), '첫 장');
  assert.equal(app.done, false, `아직 만드는 중 ${app.done && JSON.stringify((await result).error)}`);
  return { result };
}
const asked = () => fake.dialogs.map((d) => d.message);

test('끝내기: 만드는 중이면 묻고, 취소하면 끝까지 만든다', async () => {
  const app = await boot();
  const run = await start(app);
  fake.dialogAnswers.push(1);
  fake.app.quit();
  assert.ok(await until(() => fake.dialogs.length === 1), '묻는다');
  assert.match(asked()[0], /명단으로 만드는 중이에요/);
  assert.deepEqual([fake.dialogs[0].defaultId, fake.dialogs[0].cancelId], [1, 1], '그냥 누르면 취소');
  const r = await run.result;
  assert.deepEqual(r.value.summary, { total: ROWS, ok: ROWS, fail: 0, cancelled: 0 });
  assert.equal(app.window.isDestroyed(), false);
  assert.equal(fake.quitDone, 0);
  // 다 만든 뒤에는 묻지 않고 끝난다
  fake.app.quit();
  assert.ok(await until(() => fake.quitDone === 1));
  assert.equal(fake.dialogs.length, 1);
});

test('끝내기: 멈추기로 했어도 뒤의 저장 확인에서 취소하면 끝까지 만든다', async () => {
  const app = await boot();
  const run = await start(app);
  fake.replies.set(app.editor.id, true);
  fake.dialogAnswers.push(0, 2);
  fake.app.quit();
  assert.ok(await until(() => fake.dialogs.length === 2), '만드는 중 확인 → 저장 확인');
  assert.equal((await run.result).value.summary.ok, ROWS);
  assert.equal(app.window.isDestroyed(), false);
  assert.deepEqual(app.stopping(), []);
  fake.replies.clear();
});

test('끝내기: 멈추면 하던 문서까지 마친 뒤 끝나고 임시 파일이 남지 않는다', async () => {
  const app = await boot();
  const run = await start(app);
  fake.dialogAnswers.push(0);
  fake.app.quit();
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  assert.deepEqual(app.atQuit, { done: true, temp: [] }, '만들기가 끝난 다음에 끝난다');
  assert.deepEqual(app.stopping(), ['merge:progress'], '화면에 닫기를 기다린다고 알린다');
  assert.equal(fake.dialogs.length, 1, '한 번만 묻는다');
  const s = (await run.result).value.summary;
  assert.ok(s.ok >= 1 && s.cancelled > 0 && s.fail === 0, JSON.stringify(s));
  await sleep(200);
  assert.equal(app.files().filter((f) => f.endsWith('.hwpx')).length, s.ok, '끝난 뒤에 더 만들지 않는다');
});

test('끝내기: 이미 멈추기를 눌렀으면 다시 묻지 않고 하던 문서만 기다린다', async () => {
  const app = await boot();
  await start(app);
  await app.call('merge:cancel');
  fake.app.quit();
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  assert.deepEqual(app.atQuit, { done: true, temp: [] });
  assert.equal(fake.dialogs.length, 0);
});

test('창 닫기: 만드는 중이면 묻고, 취소하면 그대로, 멈추면 하던 문서까지 마친 뒤 닫힌다', async () => {
  const app = await boot();
  await start(app);
  fake.dialogAnswers.push(1);
  app.window.close();
  assert.ok(await until(() => fake.dialogs.length === 1), '묻는다');
  await sleep(50);
  assert.equal(app.window.isDestroyed(), false);
  assert.equal(app.done, false, '계속 만든다');
  fake.dialogAnswers.push(0);
  app.window.close();
  assert.ok(await until(() => app.window.isDestroyed()), '닫힌다');
  assert.equal(app.done, true);
  assert.deepEqual(app.temp(), []);
  assert.equal(fake.dialogs.length, 2);
});

/** 한글 문서를 문서 탭(미리보기)으로 열고 그 탭에서 만들기 창을 쓴다 → 그 탭의 { wc, id } */
async function useDocTab(app) {
  const p = join(app.docs, '자료.hwpx');
  await core.createDocument(p, '# 자료');
  assert.equal((await app.call('settings:set', { openAction: 'preview' })).ok, true);
  assert.equal((await app.call('doc:open', p)).ok, true);
  const find = () => app.window.contentView.children.map((v) => v.webContents).find((wc) => wc?.mainFrame.url.endsWith('?view=doc'));
  assert.ok(await until(find), '문서 탭');
  const wc = find();
  const strip = app.window.contentView.children.map((v) => v.webContents).find((x) => /tabstrip/.test(x?.mainFrame.url ?? ''));
  const id = strip.sent.filter((s) => s.channel === 'tabs:list').at(-1).data.tabs.find((t) => t.path === p).id;
  await app.pickAll(wc);
  app.home = wc;
  return { wc, close: () => fake.invokeFrom(strip, 'tabs:close', id) };
}

test('문서 탭에서 만드는 중: 탭 닫기는 묻고, 직접 편집은 그 탭을 바꾸지 않는다', async () => {
  const app = await boot();
  const tab = await useDocTab(app);
  const run = await start(app);
  const edit = await app.call('doc:edit');
  assert.deepEqual([edit.ok, edit.code], [false, 'BUSY']);
  assert.equal(tab.wc.isDestroyed(), false);
  fake.dialogAnswers.push(1);
  assert.deepEqual(await tab.close(), { ok: true, value: false });
  assert.match(asked()[0], /명단으로 만드는 중이에요/);
  assert.equal(tab.wc.isDestroyed(), false);
  assert.equal((await run.result).value.summary.ok, ROWS, '취소하면 끝까지 만들고 결과를 본다');

  await start(app);
  fake.dialogAnswers.push(0);
  assert.deepEqual(await tab.close(), { ok: true, value: true });
  assert.equal(app.done, true, '하던 문서까지 마친 뒤 닫힌다');
  assert.equal(tab.wc.isDestroyed(), true);
  assert.deepEqual(app.temp(), []);
  assert.equal(fake.dialogs.length, 2);
  assert.equal(app.window.isDestroyed(), false);
});

test('탭 창이 여럿: 만드는 창을 닫으면 묻고, 다른 창은 묻지 않고 닫힌다', async () => {
  const app = await boot({ windows: 3 });
  assert.ok(await until(() => fake.windows.length === 3), '탭 창 셋');
  await start(app);
  fake.windows.find((w) => w !== app.window).close();
  assert.ok(await until(() => fake.windows.filter((w) => w.isDestroyed()).length === 1), '다른 창은 닫힌다');
  assert.equal(fake.dialogs.length, 0);
  assert.equal(app.done, false);
  fake.dialogAnswers.push(0);
  app.window.close();
  assert.ok(await until(() => app.window.isDestroyed()));
  assert.equal(fake.dialogs.length, 1);
  assert.equal(app.done, true);
  assert.deepEqual(app.temp(), []);
  assert.equal(fake.quitDone, 0, '남은 창이 있다');
});

for (const at of [0, 1]) {
  test(`끝내기: 탭 창이 여럿이면 저장 확인을 모두 마친 뒤에 멈춘다 (만드는 창 ${at + 1}번째)`, async () => {
    const app = await boot({ windows: 2 });
    const homeOf = (w) => w.contentView.children.map((v) => v.webContents).find((wc) => wc?.mainFrame.url.endsWith('?view=home'));
    const editorOf = (w) => w.contentView.children.find((v) => v.opts?.webPreferences?.partition)?.webContents;
    assert.ok(await until(() => fake.windows.length === 2 && fake.windows.every((w) => homeOf(w) && editorOf(w))), '탭 창 둘과 편집 탭');
    app.home = homeOf(fake.windows[at]);
    if (at) await app.pickAll(app.home);
    const run = await start(app);
    const other = fake.windows[1 - at];
    fake.replies.set(editorOf(other).id, true);
    fake.dialogAnswers.push(0, 2);
    fake.app.quit();
    assert.ok(await until(() => fake.dialogs.length === 2), '만드는 중 확인 → 다른 창의 저장 확인');
    assert.equal((await run.result).value.summary.ok, ROWS, '끝까지 만든다');
    assert.deepEqual(fake.windows.map((w) => w.isDestroyed()), [false, false]);
    fake.replies.clear();
    await sleep(50);
    fake.app.quit();
    assert.ok(await until(() => fake.quitDone === 1), '다음에는 끝난다');
  });
}

test('만든 문서를 열어 보고 돌아와도 양식은 그대로다', async () => {
  const app = await boot({ seeded: true });
  const seen = async () => (await app.call('merge:info', { open: true })).value.form?.path;
  const form = await seen();
  assert.match(form, /공문\.hwpx$/);
  for (const [ch, p] of [['merge:pickList', app.list], ['merge:pickOut', app.out]]) {
    fake.openDialogAnswers.push({ canceled: false, filePaths: [p] });
    assert.equal((await app.call(ch)).ok, true, ch);
  }
  const r = (await app.call('merge:start', { map: {}, pdf: true })).value;
  for (const p of [r.results[0].out, r.results[0].pdf]) {
    assert.equal((await app.call('doc:open', p)).ok, true, p);
    assert.equal(await seen(), form, p);
  }
});

test('일괄 변환 창: 멈추고 닫는다는 글만 읽어 준다 (파일마다 바뀌는 수는 읽지 않는다)', () => {
  const read = (f) => readFileSync(join(ROOT, 'src', 'app', 'renderer', f), 'utf8');
  const html = read('index.html');
  const dlg = html.slice(html.indexOf('id="dlg-batch"'), html.indexOf('</dialog>', html.indexOf('id="dlg-batch"')));
  assert.match(dlg, /<div class="sr-only" id="batch-live" role="status"><\/div>/);
  assert.doesNotMatch(dlg.match(/<[^>]*id="batch-note"[^>]*>/)[0], /role=|aria-live/);
  const src = read('home.js').replace(/\r\n/g, '\n');
  const body = (name) => src.match(new RegExp(`\\n  function ${name}\\([^\\n]*\\{\\n[\\s\\S]*?\\n  \\}\\n`))[0];
  const els = {};
  const $ = (s) => (els[s] ??= { textContent: '', attrs: {}, setAttribute(k, v) { this.attrs[k] = v; } });
  new Function('$', 'batch', 'requestAnimationFrame', `${body('batchStopping')}; batchStopping('지금 파일까지 하고 닫아요…');`)($, {}, (fn) => fn());
  assert.equal(els['#batch-live'].textContent, '지금 파일까지 하고 닫아요…');
  assert.equal(els['#batch-note'].textContent, '지금 파일까지 하고 닫아요…');
  assert.doesNotMatch(body('onBatchProgress'), /batch-live/);
});

test('일괄 변환도 같다: 끝내기에서 묻고, 취소하면 이어 하고, 멈추면 하던 문서까지 마친다', async () => {
  const app = await boot();
  const src = join(app.docs, '한글');
  mkdirSync(src);
  for (let i = 0; i < ROWS; i++) copyFileSync(join(ROOT, 'examples', '신청서.hwp'), join(src, `글${i}.hwp`));
  const args = { inputs: [src], outDir: app.out, overwrite: true };
  let run = await start(app, 'batch:start', args);
  fake.dialogAnswers.push(1);
  fake.app.quit();
  assert.ok(await until(() => fake.dialogs.length === 1), '묻는다');
  assert.match(asked()[0], /HWPX로 바꾸는 중이에요/);
  let s = (await run.result).value.summary;
  assert.deepEqual([s.cancelled, s.ok + s.check], [false, ROWS]);
  assert.equal(app.window.isDestroyed(), false);

  run = await start(app, 'batch:start', args);
  fake.dialogAnswers.push(0);
  fake.app.quit();
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  assert.deepEqual(app.atQuit, { done: true, temp: [] });
  assert.deepEqual(app.stopping(), ['batch:progress']);
  s = (await run.result).value.summary;
  assert.ok(s.cancelled && s.ok + s.check < ROWS, JSON.stringify(s));
});
