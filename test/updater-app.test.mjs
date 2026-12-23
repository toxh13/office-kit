// 새 버전 알림: main 연결 (가짜 electron·fetch·spawn — 진짜 인터넷·설치 파일은 쓰지 않는다)
// 저절로 확인(하루 한 번·끔·개발 실행)·건너뛰기·받기·취소, 설치는 평소 끝내기가 다 끝난 뒤에만
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createBlankDocument, createDocument } from '../src/core/create.mjs';
import { makePdf } from './helpers/fixtures.mjs';
import { makeFakeElectron, installFakeElectron } from './helpers/fake-electron.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function until(fn, ms = 8000, step = 20) {
  for (const end = Date.now() + ms; ;) {
    const v = await fn();
    if (v || Date.now() > end) return v;
    await sleep(step);
  }
}
const put = (p, data = 'x') => { mkdirSync(dirname(p), { recursive: true }); writeFileSync(p, data); };

const DAY = 24 * 60 * 60 * 1000;
const SETUP = Buffer.from('가짜 설치 파일 '.repeat(3000));
// 시험이 진짜 인터넷을 쓰면 바로 드러나게
globalThis.fetch = async (url) => { throw new Error('진짜 fetch를 불렀다: ' + url); };

let base; let fake; let boots = 0;
const savedArgv = process.argv;
const savedEnv = { ...process.env };
before(async () => {
  base = mkdtempSync(join(tmpdir(), 'ok-updater-app-'));
  const vendor = join(base, 'vendor');
  put(join(vendor, 'rhwp-studio', 'index.html'), '<!doctype html><title>studio</title>');
  put(join(vendor, 'rhwp-studio', 'assets', 'rhwp_bg-test.wasm'), Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]));
  for (const f of ['index.js', 'transport.js', 'document-agent-contract.js']) put(join(vendor, 'rhwp-editor-sdk', f), 'export {};');
  process.env.OFFICEKIT_EDITOR_VENDOR = vendor;
  for (const k of ['OFFICEKIT_SMOKE', 'OFFICEKIT_SMOKE_EDITOR', 'OFFICEKIT_EDITOR_TEST', 'OFFICEKIT_DOC_WINDOW']) delete process.env[k];
  process.argv = [process.argv[0]];
  fake = makeFakeElectron({ version: '0.3.0' });
  installFakeElectron(fake);
  // 진짜처럼: before-quit을 막지 않으면 끝난다
  fake.app.quit = function quit() {
    this.quitCalls += 1;
    let prevented = false;
    this.emit('before-quit', { preventDefault: () => { prevented = true; } });
    if (!prevented) fake.quitDone += 1;
  };
});
after(async () => {
  shutdown();
  await sleep(100);
  process.argv = savedArgv;
  for (const k of Object.keys(process.env)) if (!(k in savedEnv)) delete process.env[k];
  process.on('exit', () => rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 })); // 감시를 닫는 중에 지우면 Windows에서 가끔 끝나지 않는다
});

function shutdown() {
  fake.app.emit('will-quit');
  for (const w of fake.BaseWindow.getAllWindows()) w.destroy();
}

const FAKE_AI = `
export async function detectProviders() { return [{ id: 'claude', name: 'Claude (시험)', available: true, version: '1', hint: '' }]; }
export function defaultWorkspace() { return process.env.OFFICEKIT_USER_DATA; }
export function aiMcpEnv() { return {}; }
export function startChat() { let end; const done = new Promise((r) => { end = r; }); return { cancel() { end({}); }, done }; }
`;

/**
 * 앱을 새로 켠다 (main.mjs를 새 사본으로). 지난 세션 = 한글 편집 탭 + PDF 탭.
 * explorer: 탐색기에서 다른 문서(새 글.hwpx)를 열며 시작, update: 저장된 새 버전 설정, ai: 끝나지 않는 가짜 AI
 */
async function boot({ packaged = true, explorer = false, update, openNext, ai = false, everyMs = 20, offline = false } = {}) {
  if (boots++) shutdown();
  fake.app.removeAllListeners();
  fake.ipcMain.handlers.clear(); fake.ipcMain.listeners.clear();
  for (const k of ['windows', 'views', 'dialogs', 'dialogAnswers', 'opened']) fake[k].length = 0;
  Object.assign(fake.app, { quitCalls: 0, relaunches: [], relaunch(o) { this.relaunches.push(o); } });
  // 설치본은 시험용 편집기 폴더(OFFICEKIT_EDITOR_VENDOR)를 쓰지 않는다. 진짜 묶음이 없는 곳(CI)에서도 편집 탭이 열리게,
  // 편집기 폴더를 정하는 동안, 곧 탭 창이 뜨기 전까지만 개발 실행으로 보인다
  let opening = true; let installed = packaged && !ai;
  Object.defineProperty(fake.app, 'isPackaged', { configurable: true, enumerable: true, get: () => installed && !(opening && !fake.windows.length), set: (v) => { opening = false; installed = v; } });
  fake.quitDone = 0;
  const ud = join(base, `ud${boots}`);
  const docs = join(base, `문서${boots}`);
  mkdirSync(docs, { recursive: true });
  process.env.OFFICEKIT_USER_DATA = ud;
  fake.app.paths.documents = docs;
  const a = join(docs, '공문.hwpx');
  await createBlankDocument(a, { title: '가' });
  const b = join(docs, '자료.pdf');
  writeFileSync(b, makePdf(1));
  const last = {
    v: 1, at: 2000, explorer: false, finalized: true,
    windows: [{ bounds: { x: 100, y: 80, width: 1300, height: 850 }, maximized: false, active: 1, tabs: [{ type: 'editor', path: a }, { type: 'doc', path: b }] }],
  };
  put(join(ud, 'settings.json'), JSON.stringify({ lastTabSession: last, tabSession: last, ...(update ? { update } : {}), ...(openNext ? { openNext: openNext(docs) } : {}) }));
  const opened = join(docs, '새 글.hwpx');
  if (explorer) await createBlankDocument(opened, { title: '새' });
  process.argv = explorer ? [savedArgv[0], opened] : [savedArgv[0]];
  // 가짜 AI는 개발 실행에서만 끼울 수 있다 → 켠 뒤에 설치본으로 바꾼다
  delete process.env.OFFICEKIT_AI_MODULE;
  if (ai) { process.env.OFFICEKIT_AI_MODULE = join(base, 'fake-ai.mjs'); put(process.env.OFFICEKIT_AI_MODULE, FAKE_AI); }
  const updates = join(ud, 'updates');
  put(join(updates, 'OfficeKit-Setup-0.3.0.exe'), '지난 설치 파일');

  const app = {
    updates, clock: Date.now(), version: '0.3.1', calls: [], offline, serve: () => new Response(SETUP), spawns: [], spawnError: null,
    readSettings: () => JSON.parse(readFileSync(join(ud, 'settings.json'), 'utf8')),
    setupFiles: () => (existsSync(updates) ? readdirSync(updates) : []),
  };
  const { updateDeps } = await import(`${pathToFileURL(join(ROOT, 'src', 'app', 'main.mjs')).href}?boot=${boots}`);
  Object.assign(updateDeps, {
    firstCheckMs: 20, everyMs, now: () => app.clock,
    async fetch(url, { signal } = {}) {
      app.calls.push(String(url));
      signal?.throwIfAborted();
      if (app.offline) throw new TypeError('fetch failed');
      if (!String(url).startsWith('https://api.github.com/')) return app.serve();
      const name = `OfficeKit-Setup-${app.version}.exe`;
      return new Response(JSON.stringify({ tag_name: `v${app.version}`, draft: false, prerelease: false, body: '## 바뀐 것\n- 알림', assets: [{
        name, size: SETUP.length, digest: `sha256:${createHash('sha256').update(SETUP).digest('hex')}`,
        browser_download_url: `https://github.com/toxh13/office-kit/releases/download/v${app.version}/${name}` }] }));
    },
    spawn(...args) {
      // 설치 프로그램이 뜨는 순간의 앱: 탭 창이 다 닫혔고 세션이 확정돼 있어야 한다
      app.spawns.push({ args, openWindows: fake.windows.filter((w) => !w.isDestroyed()).length, session: app.readSettings().lastTabSession, quitDone: fake.quitDone });
      app.onSpawn?.();
      const child = Object.assign(new EventEmitter(), { unref() {} });
      setImmediate(() => (app.spawnError ? child.emit('error', app.spawnError) : child.emit('spawn')));
      return child;
    },
  });
  const editors = () => fake.views.filter((v) => v.opts?.webPreferences?.partition && !v.webContents.isDestroyed());
  const viewWc = (name) => fake.windows[0].contentView.children.map((v) => v.webContents).find((wc) => wc?.mainFrame.url.endsWith(`?view=${name}`));
  assert.ok(await until(() => fake.windows.length === 1 && viewWc('home'), 20_000), '탭 창');
  const home = viewWc('home');
  const panel = viewWc('panel');
  // 탐색기에서 연 문서는 홈이 준비되면(app:init) 연다
  if (explorer) await fake.invokeFrom(home, 'app:init');
  assert.ok(await until(() => editors().length === 1, 20_000), '편집 탭');
  fake.app.isPackaged = packaged;
  return Object.assign(app, {
    window: fake.windows[0], editor: editors()[0].webContents,
    call: (ch, ...args) => fake.invokeFrom(home, ch, ...args),
    panelCall: (ch, ...args) => fake.invokeFrom(panel, ch, ...args),
    lastTabs: () => tabNames(app.readSettings().lastTabSession),
    state: () => home.sent.filter((s) => s.channel === 'update:state').at(-1)?.data ?? null,
  });
}
/** 세션 → 창마다 탭의 파일 이름 */
const tabNames = (s) => s.windows.map((w) => w.tabs.map((x) => basename(x.path)));
/** 새 버전을 찾아 받아 둔 상태까지 */
async function bootReady(opts) {
  const app = await boot(opts);
  assert.equal((await app.call('update:check')).value.status, 'available');
  assert.equal((await app.call('update:download')).ok, true);
  assert.equal(app.state().phase, 'ready');
  return app;
}

test('저절로 확인: 개발 실행·끔이면 안 하고, 하루에 한 번만, 실패는 조용히 다음에 다시. 지난 설치 파일은 지운다', async () => {
  const app = await boot({ packaged: false });
  await sleep(200);
  assert.deepEqual(app.setupFiles(), [], '지난 설치 파일');
  assert.equal((await app.call('update:check')).value.status, 'dev');
  assert.equal(app.calls.length, 0, '개발 실행은 지금 확인도 인터넷을 쓰지 않는다');

  assert.deepEqual((await app.call('settings:get')).value.update, { auto: true });
  assert.equal((await app.call('settings:set', { update: { auto: false } })).ok, true);
  assert.equal((await app.call('settings:set', { update: { auto: 'yes' } })).ok, false, '잘못된 값');
  fake.app.isPackaged = true;
  await sleep(150);
  assert.equal(app.calls.length, 0, '끔');

  app.offline = true;
  assert.equal((await app.call('settings:set', { update: { auto: true } })).ok, true);
  assert.ok(await until(() => app.calls.length >= 2), '실패하면 다음에 살펴볼 때 다시');
  assert.equal(app.state(), null, '실패는 알리지 않는다');
  assert.equal(app.readSettings().update.lastCheck, 0, '실패는 하루 한 번으로 세지 않는다');

  // 지금 확인: 실패를 알리고, 저절로 확인을 꺼도 된다
  await app.call('settings:set', { update: { auto: false } });
  const bad = await app.call('update:check');
  assert.equal(bad.ok, false);
  assert.match(bad.error, /확인하지 못했어요/);
  assert.equal(app.readSettings().update.lastCheck, 0);
  app.offline = false;
  assert.deepEqual((await app.call('update:check')).value, { status: 'available', version: '0.3.1', current: '0.3.0' });
  assert.deepEqual(app.state(), { phase: 'available', version: '0.3.1', current: '0.3.0', notes: '바뀐 것\n· 알림', percent: 0 });
  assert.deepEqual((await app.call('app:init')).value.update, app.state(), '나중에 뜬 홈도 받는다');
  assert.deepEqual((await app.call('settings:get')).value.update, { auto: false }, '찾아 둔 버전은 화면에 보내지 않는다');
  await app.call('settings:set', { update: { auto: true } });
  let n = app.calls.length;
  await sleep(150);
  assert.equal(app.calls.length, n, '확인했으면 24시간 안에는 다시 하지 않는다');

  // 건너뛴 버전은 다시 알리지 않고, 더 새 버전은 알린다
  assert.equal((await app.call('update:skip')).ok, true);
  assert.equal(app.state(), null);
  assert.deepEqual(app.readSettings().update, { auto: true, lastCheck: app.clock, skip: '0.3.1', found: '0.3.1' });
  n = app.calls.length;
  app.clock += DAY;
  assert.ok(await until(() => app.calls.length === n + 1), '다음 날');
  await sleep(100);
  assert.equal(app.state(), null, '건너뛴 버전');
  app.version = '0.3.2';
  app.clock += DAY;
  assert.ok(await until(() => app.state()?.version === '0.3.2'));
  n = app.calls.length;
  await sleep(100);
  assert.equal(app.calls.length, n);
  app.version = '0.3.0';
  assert.equal((await app.call('update:check')).value.status, 'latest');
  assert.equal(app.state(), null);
  assert.equal(app.readSettings().update.found, '', '이제 새 버전이 없다');
});

test('저절로 확인 실패: 바로가 아니라 다음에 살펴볼 때 다시 한다', async () => {
  const app = await boot({ offline: true, everyMs: 600 });
  assert.ok(await until(() => app.calls.length === 1));
  await sleep(250);
  assert.equal(app.calls.length, 1);
  app.offline = false;
  assert.ok(await until(() => app.state()?.phase === 'available'), '다음에 살펴볼 때');
  assert.equal(app.calls.length, 2);
  assert.deepEqual(app.readSettings().update, { auto: true, lastCheck: app.clock, skip: '', found: '0.3.1' });
});

test('찾아 둔 새 버전: 다시 켜면 24시간 안이어도 새로 확인해 띠가 돌아온다', async () => {
  const kept = { auto: true, lastCheck: Date.now(), skip: '', found: '0.3.1' };
  let app = await boot({ update: kept });
  assert.ok(await until(() => app.state()?.version === '0.3.1'));
  await sleep(100);
  assert.equal(app.calls.length, 1, '띠가 떠 있으면 다시 하지 않는다');

  // 첫 확인이 실패하면 띄우지 않고(저장된 것은 믿지 않는다) 다음에 다시. 띠에는 GitHub의 지금 답만
  app = await boot({ update: kept, offline: true });
  assert.ok(await until(() => app.calls.length >= 2));
  assert.equal(app.state(), null);
  app.version = '0.3.2';
  app.offline = false;
  assert.ok(await until(() => app.state()?.version === '0.3.2'));
  assert.equal(app.readSettings().update.found, '0.3.2');

  // 릴리스를 거둬들였으면 띠 없이 잊는다
  app = await boot({ update: { ...kept, found: '0.3.9' } });
  app.version = '0.3.0';
  assert.ok(await until(() => app.readSettings().update.found === ''));
  assert.equal(app.state(), null);
});

test('찾아 둔 새 버전: 건너뜀·이제 새것이 아님·저절로 확인 끔이면 인터넷을 쓰지 않는다', async () => {
  const kept = { auto: true, lastCheck: Date.now(), skip: '', found: '0.3.1' };
  for (const [why, over, found] of [['건너뜀', { skip: '0.3.1' }, '0.3.1'], ['설치한 버전', { found: '0.3.0' }, ''], ['끔', { auto: false }, '0.3.1']]) {
    const app = await boot({ update: { ...kept, ...over } });
    await sleep(200);
    assert.equal(app.calls.length, 0, why);
    assert.equal(app.state(), null, why);
    assert.equal(app.readSettings().update.found, found, why);
  }
});

test('받기와 설치 확인: 취소·다른 파일·저장 확인에서 취소면 아무것도 설치하지 않는다 (Review Focus 5)', async () => {
  const app = await boot();
  assert.equal((await app.call('update:download')).ok, false, '찾은 새 버전이 없음');
  await app.call('update:check');
  assert.equal((await app.call('update:install')).ok, false, '받기 전');
  app.serve = () => new Response(new ReadableStream({ start(c) { c.enqueue(SETUP.subarray(0, Math.ceil(SETUP.length / 2))); } }));
  const p = app.call('update:download');
  assert.ok(await until(() => app.state()?.phase === 'downloading' && app.state().percent === 50), JSON.stringify(app.state()));
  assert.deepEqual((await app.call('update:download')).value, { already: true }, '빠르게 두 번 눌러도 오류 없이 하나만');
  assert.equal((await app.call('update:skip')).ok, false, '받는 중에는 건너뛰지 않는다');
  await app.call('update:cancel');
  assert.deepEqual((await p).value, { canceled: true });
  assert.equal(app.state().phase, 'available');
  assert.deepEqual(app.setupFiles(), []);
  app.serve = () => new Response(Buffer.from('x'.repeat(SETUP.length)));
  const bad = await app.call('update:download');
  assert.equal(bad.code, 'BAD_FILE');
  assert.match(bad.error, /지웠어요/);
  assert.deepEqual(app.setupFiles(), []);
  app.serve = () => new Response(SETUP);
  assert.equal((await app.call('update:download')).ok, true);
  assert.deepEqual(app.setupFiles(), ['OfficeKit-Setup-0.3.1.exe']);

  // 설치 확인에서 취소. 묻는 동안 다른 창에서 또 누르면 조용히 넘어간다
  fake.dialogAnswers.push(1);
  const both = await Promise.all([app.call('update:install'), app.call('update:install')]);
  assert.deepEqual(both.map((r) => r.value ?? r.error), [{ canceled: true }, { canceled: true }]);
  assert.equal(fake.dialogs.length, 1, '한 번만 묻는다');
  assert.match(fake.dialogs[0].detail, /Office Kit를 닫고 설치해요\. Claude·Codex에 연결해 둔 문서 도구도 잠깐 끊겨요\./);
  assert.equal(fake.dialogs[0].defaultId, 1);
  assert.equal(fake.app.quitCalls, 0);

  // 저장 안 한 문서: 평소 끝내기처럼 묻고, 취소하면 설치도 하지 않는다
  fake.replies.set(app.editor.id, true);
  fake.dialogAnswers.push(0, 2);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => app.state()?.phase === 'ready'), '다시 받아 둔 상태로');
  assert.equal(fake.dialogs.length, 3, '저장 확인');
  assert.equal(app.window.isDestroyed(), false);
  // 그 뒤 그냥 끝내면 (저장 안 함) 설치하지 않고 끝난다
  fake.dialogAnswers.push(1);
  fake.app.quit();
  assert.ok(await until(() => fake.quitDone === 1));
  assert.equal(app.spawns.length, 0);
});

test('설치 직전에 다시 확인: 받은 뒤 바뀐 파일은 지우고 설치하지 않는다', async () => {
  const app = await bootReady();
  const file = join(app.updates, 'OfficeKit-Setup-0.3.1.exe');
  writeFileSync(file, Buffer.from('y'.repeat(SETUP.length)));
  fake.dialogAnswers.push(0);
  const r = await app.call('update:install');
  assert.equal(r.code, 'BAD_FILE');
  assert.equal(fake.app.quitCalls, 0, '창이 열린 채로 알린다');
  assert.equal(app.state().phase, 'available');
  assert.deepEqual(app.setupFiles(), []);
  // 창을 닫는 사이에 바뀌면: 실행하지 않고 알린 뒤 끝낸다
  assert.equal((await app.call('update:download')).ok, true);
  app.window.once('closed', () => writeFileSync(file, Buffer.from('z'.repeat(SETUP.length))));
  fake.dialogAnswers.push(0, 0);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  assert.equal(app.spawns.length, 0);
  assert.equal(existsSync(file), false);
  assert.match(fake.dialogs.at(-1).message, /설치하지 못했어요/);
});

test('설치: 창이 모두 닫히고 세션이 확정된 뒤 정해진 인수로 띄우고 끝낸다', async () => {
  const app = await bootReady();
  fake.dialogAnswers.push(0);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  assert.equal(app.spawns.length, 1);
  const [s] = app.spawns;
  assert.equal(s.args[0], join(app.updates, 'OfficeKit-Setup-0.3.1.exe'));
  assert.deepEqual(s.args[1], ['--updated', '/S', '--force-run']);
  assert.equal(s.args[2].detached, true);
  assert.equal(s.openWindows, 0);
  assert.equal(s.quitDone, 0, '앱이 끝나기 직전');
  assert.equal(s.session.finalized, true);
  assert.deepEqual(s.session.windows.map((w) => w.tabs.map((x) => basename(x.path))), [['공문.hwpx', '자료.pdf']], '새 버전이 다시 열 탭');
  assert.equal(fake.dialogs.length, 1);
});

test('명단으로 만드는 중에 설치: 끝내기처럼 묻고, 취소하면 설치하지 않으며, 멈추면 하던 문서까지 마친 뒤 설치한다', async () => {
  const app = await bootReady();
  const dir = join(base, '명단으로');
  const out = join(dir, '만든 것');
  mkdirSync(out, { recursive: true });
  await createDocument(join(dir, '양식.hwpx'), '성명: {{성명}}');
  writeFileSync(join(dir, '명단.csv'), `성명\n${Array.from({ length: 12 }, (_, i) => `이름${i}`).join('\n')}\n`);
  for (const [ch, p] of [['merge:pickForm', join(dir, '양식.hwpx')], ['merge:pickList', join(dir, '명단.csv')], ['merge:pickOut', out]]) {
    fake.openDialogAnswers.push({ canceled: false, filePaths: [p] });
    assert.equal((await app.call(ch)).ok, true, ch);
  }
  const start = async () => {
    let done = false;
    const n = readdirSync(out).length;
    const p = app.call('merge:start', { map: {}, pdf: true }).then((r) => { done = true; return r; });
    assert.ok(await until(() => done || readdirSync(out).length > n + 1));
    assert.equal(done, false, '아직 만드는 중');
    return { p };
  };
  let run = await start();
  fake.dialogAnswers.push(0, 1);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => app.state().phase === 'ready' && fake.dialogs.length === 2));
  assert.match(fake.dialogs[1].message, /명단으로 만드는 중이에요/);
  assert.equal((await run.p).value.summary.ok, 12, '취소하면 끝까지 만든다');
  assert.equal(app.spawns.length, 0);

  run = await start();
  fake.dialogAnswers.push(0, 0);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  assert.equal(app.spawns.length, 1);
  assert.ok((await run.p).value.summary.cancelled > 0);
  assert.deepEqual(readdirSync(out).filter((f) => f.startsWith('~officekit-')), []);
});

test('탐색기로 연 세션에서 설치: 저장 확인·AI 확인에서 취소하면 지난 탭이 그대로, 설치하면 지금 탭이 돌아온다', async () => {
  const LAST = [['공문.hwpx', '자료.pdf']];
  let app = await bootReady({ explorer: true, ai: true });
  // 저장 확인에서 취소
  fake.replies.set(app.editor.id, true);
  fake.dialogAnswers.push(0, 2);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => app.state().phase === 'ready' && fake.dialogs.length === 2));
  assert.deepEqual(app.lastTabs(), LAST, '저장 확인 취소');
  fake.replies.set(app.editor.id, false);

  // AI 작업 중 확인에서 취소: AI도 창도 그대로
  const sent = await app.panelCall('ai:send', { prompt: '고쳐 줘', editorOk: true });
  assert.equal(sent.ok, true, sent.error);
  fake.dialogAnswers.push(0, 1);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => app.state().phase === 'ready' && fake.dialogs.length === 4));
  assert.match(fake.dialogs.at(-1).message, /AI 작업 중/);
  assert.equal(app.window.isDestroyed(), false);
  assert.equal((await app.panelCall('ai:cancel', sent.value.chatId)).value.canceled, true, 'AI는 그대로 돌고 있었다');
  assert.deepEqual(app.lastTabs(), LAST, 'AI 확인 취소');

  // 그 뒤 그냥 끝내도 여전히 탐색기로 연 세션
  await sleep(50);
  fake.app.quit();
  assert.ok(await until(() => fake.quitDone === 1));
  assert.equal(app.spawns.length, 0);
  assert.deepEqual(app.lastTabs(), LAST, '그 뒤 끝내기');

  app = await bootReady({ explorer: true });
  fake.dialogAnswers.push(0);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  assert.equal(app.spawns.length, 1);
  assert.deepEqual(tabNames(app.spawns[0].session), [['새 글.hwpx']], '설치 프로그램이 뜨기 전에 적는다');
});

test('언어를 바꿔 다시 시작: 취소하면 지난 탭도 그대로고 나중에 끝낼 때 다시 켜지 않는다. 끝내면 지금 탭이 돌아온다', async () => {
  let app = await boot({ explorer: true });
  fake.replies.set(app.editor.id, true);
  fake.dialogAnswers.push(2);
  assert.equal((await app.call('app:relaunch')).ok, true);
  assert.ok(await until(() => fake.dialogs.length === 1));
  await sleep(100);
  assert.deepEqual(app.lastTabs(), [['공문.hwpx', '자료.pdf']]);
  fake.replies.set(app.editor.id, false);
  fake.app.quit();
  assert.ok(await until(() => fake.quitDone === 1));
  assert.deepEqual(fake.app.relaunches, [], '취소한 다시 시작');
  assert.deepEqual(app.lastTabs(), [['공문.hwpx', '자료.pdf']]);

  app = await boot({ explorer: true });
  assert.equal((await app.call('app:relaunch')).ok, true);
  assert.ok(await until(() => fake.quitDone === 1));
  assert.deepEqual(fake.app.relaunches, [{ args: [] }], '열고 시작한 파일은 빼고');
  assert.deepEqual(app.lastTabs(), [['새 글.hwpx']]);
});

test('설치 프로그램을 못 띄우면 파일이 어디 있는지 알리고 끝낸다', async () => {
  const app = await bootReady();
  app.spawnError = Object.assign(new Error('spawn EACCES'), { code: 'EACCES' });
  fake.dialogAnswers.push(0, 0);
  assert.equal((await app.call('update:install')).ok, true);
  assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
  const d = fake.dialogs.at(-1);
  assert.ok(d.detail.includes(join(app.updates, 'OfficeKit-Setup-0.3.1.exe')), d.detail);
  assert.deepEqual(fake.opened, [app.updates], '폴더 열기');
  assert.deepEqual(app.setupFiles(), ['OfficeKit-Setup-0.3.1.exe'], '직접 실행하게 남긴다');
});

test('설치하는 동안 탐색기에서 연 문서: 설치에 실패하면 그 문서로 다시 켜고, 설치되면 새 버전이 연다', async () => {
  const late = async (app) => {
    const p = join(dirname(app.updates), '늦게.hwpx');
    await createBlankDocument(p, { title: '늦게' });
    app.onSpawn = () => fake.app.emit('second-instance', {}, ['OfficeKit.exe', p], base);
    fake.dialogAnswers.push(0, 1);
    assert.equal((await app.call('update:install')).ok, true);
    assert.ok(await until(() => fake.quitDone === 1), '끝낸다');
    fake.app.emit('will-quit');
    return p;
  };
  let app = await bootReady();
  app.spawnError = Object.assign(new Error('spawn EACCES'), { code: 'EACCES' });
  let p = await late(app);
  assert.deepEqual(fake.app.relaunches, [{ args: [p] }]);

  app = await bootReady();
  p = await late(app);
  assert.deepEqual(fake.app.relaunches, [], '설치 프로그램이 새 버전을 켠다');
  assert.deepEqual(app.readSettings().openNext.files, [p]);

  // 새 버전의 첫 시작: 지난 탭을 되돌리고 그 문서도 연다. 한 번만
  const views = () => fake.views.filter((v) => v.opts?.webPreferences?.partition && !v.webContents.isDestroyed()).length;
  app = await boot({ openNext: () => ({ at: Date.now(), files: [p, join(base, '없는 파일.hwpx')] }) });
  assert.equal((await app.call('app:init')).ok, true);
  assert.ok(await until(() => views() === 2), '지난 탭 + 그 문서');
  assert.equal(app.readSettings().openNext, null);
  // 오래된 것은 열지 않는다 (설치를 그만둔 뒤 한참 지나 켰을 때)
  app = await boot({ openNext: () => ({ at: Date.now() - 2 * 60 * 60 * 1000, files: [p] }) });
  assert.equal((await app.call('app:init')).ok, true);
  await sleep(300);
  assert.equal(views(), 1);
  assert.equal(app.readSettings().openNext, null);
});

test('화면: 홈의 띠(단추·진행률·읽어 주는 글)와 설정의 새 버전 알림', async () => {
  const html = readFileSync(join(ROOT, 'src', 'app', 'renderer', 'index.html'), 'utf8');
  const bar = html.slice(html.indexOf('id="update-bar"') - 60, html.indexOf('<section class="viewer"'));
  assert.match(bar, /id="update-bar"[^>]*hidden/);
  assert.match(bar, /id="update-live"[^>]*role="status"/, '읽어 주는 글은 늘 있는 자리에');
  assert.match(bar, /id="update-progress"[^>]*role="progressbar"[^>]*aria-label=/);
  for (const id of ['update-notes', 'update-get', 'update-skip', 'update-cancel']) assert.match(bar, new RegExp(`<button [^>]*id="${id}"`), id);
  const view = html.slice(html.indexOf('data-page="view"'), html.indexOf('</section>', html.indexOf('data-page="view"')));
  assert.match(view, /<label class="check-row"><input type="checkbox" id="opt-update-auto">[^]*?새 버전 알림[^]*?<\/label>/);
  assert.match(view, /id="btn-update-check"[^>]*>[^]*?지금 확인/);
  const js = readFileSync(join(ROOT, 'src', 'app', 'renderer', 'home.js'), 'utf8');
  // 받기 단추: 다 받았을 때만 설치로 넘어간다 (취소했거나 이미 받는 중이면 조용히)
  const src = js.slice(js.indexOf('async function actUpdateGet()'), js.indexOf('function showUpdateNotes()'));
  for (const [got, want] of [[{ version: '0.3.1' }, ['download', 'install']], [{ canceled: true }, ['download']], [{ already: true }, ['download']]]) {
    const said = [];
    const act = new Function('call', 'K', 'showError', `${src}; return actUpdateGet;`)(async (v) => v, { update: {
      download: () => { said.push('download'); return got; }, install: () => { said.push('install'); return {}; } } }, (err) => said.push(err));
    await act();
    assert.deepEqual(said, want, JSON.stringify(got));
  }
  assert.match(js, /class: 'update-notes', 'data-no-i18n': true, text:/, '바뀐 내용은 글자로만 (HTML로 넣지 않는다)');
});
