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
import { createBlankDocument } from '../src/core/create.mjs';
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
  rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
});

function shutdown() {
  fake.app.emit('will-quit');
  for (const w of fake.BaseWindow.getAllWindows()) w.destroy();
}

/** 앱을 새로 켠다 (main.mjs를 새 사본으로). 지난 세션 = 한글 편집 탭 + PDF 탭 */
async function boot({ packaged = true } = {}) {
  if (boots++) shutdown();
  fake.app.removeAllListeners();
  fake.ipcMain.handlers.clear(); fake.ipcMain.listeners.clear();
  for (const k of ['windows', 'views', 'dialogs', 'dialogAnswers', 'opened']) fake[k].length = 0;
  Object.assign(fake.app, { quitCalls: 0, isPackaged: packaged });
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
  put(join(ud, 'settings.json'), JSON.stringify({ lastTabSession: last, tabSession: last }));
  const updates = join(ud, 'updates');
  put(join(updates, 'OfficeKit-Setup-0.3.0.exe'), '지난 설치 파일');

  const app = {
    updates, clock: Date.now(), version: '0.3.1', calls: [], offline: false, serve: () => new Response(SETUP), spawns: [], spawnError: null,
    readSettings: () => JSON.parse(readFileSync(join(ud, 'settings.json'), 'utf8')),
    setupFiles: () => (existsSync(updates) ? readdirSync(updates) : []),
  };
  const { updateDeps } = await import(`${pathToFileURL(join(ROOT, 'src', 'app', 'main.mjs')).href}?boot=${boots}`);
  Object.assign(updateDeps, {
    firstCheckMs: 20, everyMs: 20, now: () => app.clock,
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
      const child = Object.assign(new EventEmitter(), { unref() {} });
      setImmediate(() => (app.spawnError ? child.emit('error', app.spawnError) : child.emit('spawn')));
      return child;
    },
  });
  const editors = () => fake.views.filter((v) => v.opts?.webPreferences?.partition && !v.webContents.isDestroyed());
  assert.ok(await until(() => fake.windows.length === 1 && editors().length === 1, 20_000), '탭 창과 편집 탭');
  const home = fake.windows[0].contentView.children.map((v) => v.webContents).find((wc) => wc && /\?view=home$/.test(wc.mainFrame.url));
  return Object.assign(app, {
    window: fake.windows[0], editor: editors()[0].webContents,
    call: (ch, ...args) => fake.invokeFrom(home, ch, ...args),
    state: () => home.sent.filter((s) => s.channel === 'update:state').at(-1)?.data ?? null,
  });
}
/** 새 버전을 찾아 받아 둔 상태까지 */
async function bootReady() {
  const app = await boot();
  assert.equal((await app.call('update:check')).value.status, 'available');
  assert.equal((await app.call('update:download')).ok, true);
  assert.equal(app.state().phase, 'ready');
  return app;
}

test('저절로 확인: 개발 실행·끔이면 안 하고, 하루에 한 번만, 실패는 조용히. 지난 설치 파일은 지운다', async () => {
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
  assert.ok(await until(() => app.calls.length === 1));
  app.offline = false;
  await sleep(150);
  assert.equal(app.calls.length, 1, '24시간 안에는 다시 하지 않는다');
  assert.equal(app.state(), null, '실패는 알리지 않는다');
  assert.equal(app.readSettings().update.lastCheck, app.clock);

  // 지금 확인: 실패를 알리고, 저절로 확인을 꺼도 된다
  await app.call('settings:set', { update: { auto: false } });
  app.offline = true;
  const bad = await app.call('update:check');
  assert.equal(bad.ok, false);
  assert.match(bad.error, /확인하지 못했어요/);
  app.offline = false;
  assert.deepEqual((await app.call('update:check')).value, { status: 'available', version: '0.3.1', current: '0.3.0' });
  assert.deepEqual(app.state(), { phase: 'available', version: '0.3.1', current: '0.3.0', notes: '바뀐 것\n· 알림', percent: 0 });
  assert.deepEqual((await app.call('app:init')).value.update, app.state(), '나중에 뜬 홈도 받는다');
  await app.call('settings:set', { update: { auto: true } });

  // 건너뛴 버전은 다시 알리지 않고, 더 새 버전은 알린다
  assert.equal((await app.call('update:skip')).ok, true);
  assert.equal(app.state(), null);
  assert.deepEqual(app.readSettings().update, { auto: true, lastCheck: app.clock, skip: '0.3.1' });
  let n = app.calls.length;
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
});

test('받기와 설치 확인: 취소·다른 파일·저장 확인에서 취소면 아무것도 설치하지 않는다 (Review Focus 5)', async () => {
  const app = await boot();
  assert.equal((await app.call('update:download')).ok, false, '찾은 새 버전이 없음');
  await app.call('update:check');
  assert.equal((await app.call('update:install')).ok, false, '받기 전');
  app.serve = () => new Response(new ReadableStream({ start(c) { c.enqueue(SETUP.subarray(0, Math.ceil(SETUP.length / 2))); } }));
  const p = app.call('update:download');
  assert.ok(await until(() => app.state()?.phase === 'downloading' && app.state().percent === 50), JSON.stringify(app.state()));
  assert.equal((await app.call('update:download')).ok, false, '한 번에 하나만');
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

  // 설치 확인에서 취소
  fake.dialogAnswers.push(1);
  assert.deepEqual((await app.call('update:install')).value, { canceled: true });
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

test('화면: 홈의 띠(단추·진행률·읽어 주는 글)와 설정의 새 버전 알림', () => {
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
  assert.match(js, /class: 'update-notes', 'data-no-i18n': true, text:/, '바뀐 내용은 글자로만 (HTML로 넣지 않는다)');
});
