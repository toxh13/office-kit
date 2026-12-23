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
// 강제 종료 뒤 평소 시작: 홈을 먼저 보인 창도 세션에는 원래 활성 탭을 남긴다 — 그대로 끝내고 다시 시작하면 그 탭으로 (QA 2026-11-26 M4)


// Regression: ISSUE-004 — 강제 종료 뒤 홈을 먼저 보인 창은 아무것도 누르지 않고 끝내면 다음 시작에 활성 탭이 홈으로 바뀜
// Found by /qa on 2026-11-26
// Report: .gstack/qa-reports/qa-report-office-kit-tabs-2026-11-26.md
test('강제 종료 뒤 평소 시작: 홈을 보여도 세션의 활성 탭은 원래 탭, 사용자가 탭을 고르면 그 탭 (QA M4)', async (t) => {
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
  process.argv = [process.argv[0]];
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
  await sleep(500);
  assert.equal(tabsOf(w1).active, 'home', '홈을 먼저 (F7)');
  // 창을 옮기면 세션을 다시 적는다 (keeper가 1초 모아 쓴다)
  w1.emit('move');
  assert.ok(await until(() => readSettings().tabSession?.at !== 2000 && readSettings().tabSession?.windows?.length === 1, 4000), '세션을 다시 적었다');
  assert.equal(readSettings().tabSession.windows[0].active, 1, '세션에는 원래 활성 탭(죽이는 문서)을 남긴다');
  // 사용자가 다른 탭을 고르면 그때부터는 그 탭
  const pdfTab = tabsOf(w1).tabs.find((x) => x.path && basename(x.path) === '보통.pdf');
  const r = await fake.invokeFrom(stripOf(w1), 'tabs:activate', pdfTab.id);
  assert.equal(r.ok, true, r.error);
  assert.ok(await until(() => readSettings().tabSession.windows[0].active === 2, 4000), '고른 탭으로 바뀐다');
  // 홈을 고르면 홈
  await fake.invokeFrom(stripOf(w1), 'tabs:home');
  assert.ok(await until(() => readSettings().tabSession.windows[0].active === 0, 4000), '홈을 고르면 홈');
});
