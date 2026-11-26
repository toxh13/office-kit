import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createBlankDocument } from '../src/core/create.mjs';
import { makePdf } from './helpers/fixtures.mjs';
import { makeFakeElectron, installFakeElectron } from './helpers/fake-electron.mjs';


const here = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(here, '..');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const DAY = 24 * 60 * 60 * 1000;

async function until(fn, ms = 8000, step = 40) {
  const end = Date.now() + ms;
  for (;;) {
    const v = await fn();
    if (v) return v;
    if (Date.now() > end) return v;
    await sleep(step);
  }
}

const put = (p, data = 'x') => { mkdirSync(dirname(p), { recursive: true }); writeFileSync(p, data); };

/** 시험용 편집기 묶음 (한글 vendor/rhwp-*, 문서·표·슬라이드 vendor/office-editor 흉내: 있는지 확인하는 파일만) */
function makeVendors(dir) {
  put(join(dir, 'rhwp-studio', 'index.html'), '<!doctype html><title>studio</title>');
  put(join(dir, 'rhwp-studio', 'assets', 'rhwp_bg-test.wasm'), Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]));
  for (const f of ['index.js', 'transport.js', 'document-agent-contract.js']) put(join(dir, 'rhwp-editor-sdk', f), 'export {};');
  const o = join(dir, 'office-editor');
  put(join(o, 'index.html'), '<!doctype html><title>app</title>');
  put(join(o, 'x2t', 'x2t.wasm'), Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]));
  put(join(o, 'x2t', 'x2t.js'), '// x2t');
  put(join(o, 'editor', 'LICENSE.txt'), 'GNU AFFERO GENERAL PUBLIC LICENSE');
  put(join(o, 'VERSION.json'), JSON.stringify({
    name: 'office-editor', officeKitVersion: '0.0.0-test', editorVersion: '9.4.0.129',
    onlyoffice: { version: '9.4.0', build: '9.4.0.129', sourceTag: 'v9.4.0.129' },
    filex: { tag: 'v0.3.1', commit: '57dda3dae99af78eb26b3c64b69f1e3f711f0757' }, files: [],
  }));
}

const FAKE_AI = `
export async function detectProviders() { return [{ id: 'claude', name: 'Claude (시험)', available: true, version: '1', hint: '' }]; }
export function defaultWorkspace() { return process.env.OFFICEKIT_TEST_WS; }
export function aiMcpEnv() { return {}; }
export function startChat({ onEvent }) {
  const done = Promise.resolve().then(() => { onEvent({ type: 'done', sessionId: 's1', text: '네' }); return { sessionId: 's1', text: '네' }; });
  return { cancel() {}, done };
}
`;
const FAKE_FONTS = `
export async function ensureFonts() { return { allFontsJsPath: null, thumbnailsDir: null, fontFileByIndex: () => null }; }
`;
// 강제 종료 뒤 탐색기로 시작: '지난 탭 다시 열기'도 홈을 먼저 보이고(활성 탭을 불러오지 않음),
// 화면 프로세스가 연달아 죽으면 다시 싣기를 멈춘다 (QA 2026-11-26 M3·M1)


// Regression: ISSUE-003 — 강제 종료로 올린 지난 세션을 '지난 탭 다시 열기'로 열면 활성 탭(앱을 죽인 문서일 수 있음)을 곧바로 불러옴
// Found by /qa on 2026-11-26
// Report: .gstack/qa-reports/qa-report-office-kit-tabs-2026-11-26.md
// Regression: ISSUE-001 — 죽은 화면 다시 싣기에 횟수 제한이 없어 시작하자마자 죽는 화면은 끝없이 다시 실림
// Found by /qa on 2026-11-26
// Report: .gstack/qa-reports/qa-report-office-kit-tabs-2026-11-26.md
test('강제 종료 뒤 탐색기 시작: 지난 탭 다시 열기도 홈 먼저, 연달아 죽는 화면은 다시 싣기를 멈춘다 (QA M3·M1)', async (t) => {
  const base = mkdtempSync(join(tmpdir(), 'ok-qa-reg-'));
  const ud = join(base, 'ud');
  const docs = join(base, '문서');
  const vendor = join(base, 'vendor');
  mkdirSync(docs, { recursive: true });
  makeVendors(vendor);
  const a = join(docs, '죽이는 문서.hwpx');
  await createBlankDocument(a, { title: '가' });
  const p = join(docs, '보통.pdf');
  writeFileSync(p, makePdf(1));
  const start = join(docs, '탐색기로 연 문서.pdf');
  writeFileSync(start, makePdf(1));
  const aiModule = join(base, 'fake-ai.mjs');
  writeFileSync(aiModule, FAKE_AI);
  const fontsModule = join(base, 'fake-fonts.mjs');
  writeFileSync(fontsModule, FAKE_FONTS);
  // 확정 못 한 평소 세션 (강제 종료): 활성 탭 = 죽이는 문서.hwpx
  const crashed = {
    v: 1, at: 2000, explorer: false, finalized: false,
    windows: [{ bounds: { x: 100, y: 80, width: 1300, height: 850 }, maximized: false, active: 1,
      tabs: [{ type: 'editor', path: a }, { type: 'doc', path: p }] }],
  };
  put(join(ud, 'settings.json'), JSON.stringify({ lastTabSession: { v: 1, at: 1, explorer: false, finalized: true, windows: [] }, tabSession: crashed }));
  const readSettings = () => JSON.parse(readFileSync(join(ud, 'settings.json'), 'utf8'));

  const saved = { argv: process.argv, env: { ...process.env } };
  Object.assign(process.env, {
    OFFICEKIT_USER_DATA: ud, OFFICEKIT_EDITOR_VENDOR: vendor, OFFICEKIT_AI_MODULE: aiModule, OFFICEKIT_TEST_WS: join(base, 'ws'),
    OFFICEKIT_OFFICE_FONTS_MODULE: fontsModule,
  });
  for (const k of ['OFFICEKIT_SMOKE', 'OFFICEKIT_SMOKE_EDITOR', 'OFFICEKIT_EDITOR_TEST', 'OFFICEKIT_DOC_WINDOW']) delete process.env[k];
  process.argv = [process.argv[0], start];
  const fake = makeFakeElectron({ userData: ud, documents: docs });
  installFakeElectron(fake);
  t.after(async () => {
    fake.app.emit('will-quit');
    for (const w of fake.BaseWindow.getAllWindows()) w.destroy();
    await sleep(100);
    process.argv = saved.argv;
    for (const k of Object.keys(process.env)) if (!(k in saved.env)) delete process.env[k];
    Object.assign(process.env, saved.env);
    rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  });

  await import(pathToFileURL(join(ROOT, 'src', 'app', 'main.mjs')).href);
  assert.ok(await until(() => fake.windows.length >= 1, 20_000), '탭 창');
  const stripOf = (w) => fake.views.map((v) => v.webContents).find((wc) => /tabstrip\.html$/.test(wc.mainFrame.url) && w.contentView.children.some((x) => x.webContents === wc));
  const tabsOf = (w) => stripOf(w).sent.filter((s) => s.channel === 'tabs:list').at(-1)?.data ?? { tabs: [], active: null };
  const editorViews = () => fake.views.filter((v) => v.opts?.webPreferences?.partition && !v.webContents.isDestroyed());
  const viewIn = (w, re) => w.contentView.children.find((v) => re.test(v.webContents?.mainFrame.url ?? ''))?.webContents;

  const [w1] = fake.windows;
  // 첫 홈 뷰가 준비되면(app:init) 줄에 선 탐색기 파일을 연다
  await fake.invokeFrom(viewIn(w1, /\?view=home$/), 'app:init');
  assert.ok(await until(() => tabsOf(w1).tabs.some((x) => x.path && basename(x.path) === basename(start))), '탐색기로 연 문서 탭');
  const home = viewIn(w1, /\?view=home$/);
  const info = await fake.invokeFrom(home, 'session:info');
  assert.equal(info.value.hasLast, true, '올린 세션을 지난 탭으로 보인다');

  // M3: 지난 탭 다시 열기 → 새 창은 홈을 보이고 활성이던 탭도 불러오지 않는다
  const r = await fake.invokeFrom(home, 'session:restoreLast');
  assert.equal(r.ok, true, r.error);
  assert.equal(r.value.windows, 1);
  const w2 = fake.windows.find((w) => w !== w1 && !w.isDestroyed());
  await sleep(500);
  assert.equal(tabsOf(w2).active, 'home', '강제 종료로 올린 세션은 홈을 먼저');
  assert.deepEqual(tabsOf(w2).tabs.map((x) => [x.type, x.path && basename(x.path), x.loaded]),
    [['home', null, true], ['editor', '죽이는 문서.hwpx', false], ['doc', '보통.pdf', false]]);
  assert.equal(editorViews().length, 0, '활성이던 편집 탭도 불러오지 않는다');

  // M1: 같은 화면이 1분 안에 연달아 죽으면 몇 번만 다시 싣고 멈춘다
  const wc = viewIn(w1, /\?view=home$/);
  const loads = [];
  const orig = wc.loadURL.bind(wc);
  wc.loadURL = (u) => { loads.push(u); return orig(u); };
  const err0 = console.error;
  console.error = () => {};
  try {
    for (let i = 0; i < 6; i++) fake.crash(wc, 'crashed');
  } finally {
    console.error = err0;
  }
  assert.ok(loads.length >= 1, '처음에는 다시 싣는다');
  assert.ok(loads.length <= 3, `끝없이 다시 싣지 않는다 (다시 실은 횟수 ${loads.length})`);

  // Regression: ISSUE-002 — 끝내기 차례 확인 중 탐색기에서 연 문서가 버려짐 (끝내기를 취소해도 열리지 않음)
  // M2: 마지막으로 닫는 창의 저장 확인이 떠 있는 동안 탐색기에서 문서를 열고, 끝내기를 취소하면 그 문서가 열린다
  const hwpTab = tabsOf(w2).tabs.find((x) => x.path && basename(x.path) === '죽이는 문서.hwpx');
  const before = new Set(editorViews());
  assert.equal((await fake.invokeFrom(stripOf(w2), 'tabs:activate', hwpTab.id)).ok, true);
  assert.ok(await until(() => editorViews().some((v) => !before.has(v))), '편집 뷰');
  const ed = editorViews().find((v) => !before.has(v)).webContents;
  fake.replies.set(ed.id, true); // 저장 안 한 변경
  const later = join(docs, '끝내기 중 연 문서.pdf');
  writeFileSync(later, makePdf(1));
  // 끝내기 차례: 최근 창(w1, 깨끗)부터 닫히고, 마지막 창 w2에서 저장 확인
  w2.emit('focus');
  w1.emit('focus');
  const show = fake.dialog.showMessageBox;
  let release;
  const gate = new Promise((r) => { release = r; });
  let shown = 0;
  fake.dialog.showMessageBox = async (win, opts) => { shown++; fake.dialogs.push({ ...opts, parent: win }); await gate; return { response: 2 }; }; // 취소
  const quits = fake.app.quitCalls;
  try {
    const ev = { prevented: false, preventDefault() { this.prevented = true; } };
    fake.app.emit('before-quit', ev);
    assert.equal(ev.prevented, true);
    assert.ok(await until(() => shown >= 1), '저장 확인');
    assert.equal(w1.isDestroyed(), true, '깨끗한 창은 먼저 닫혔다');
    fake.app.emit('second-instance', {}, [process.execPath, later], docs);
    await sleep(300);
    release();
  } finally {
    fake.dialog.showMessageBox = show;
  }
  assert.ok(await until(() => tabsOf(w2).tabs.some((x) => x.path && basename(x.path) === basename(later)), 4000), '끝내기를 취소하면 줄에 선 문서가 열린다');
  assert.equal(fake.windows.filter((w) => !w.isDestroyed()).length, 1, '새 창이 아니라 남은 창에 연다');
  assert.equal(fake.app.quitCalls, quits, '끝내지 않는다');
  fake.replies.set(ed.id, false);
});
