// 탭 형식 배지·형식별 묶기 (v0.2.0): main 연결 — 설정 tabGroups, 탭 목록의 형식, 켜면 정렬, 새 탭은 자기 묶음 끝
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


test('형식별 묶기: 탭 목록에 형식, 설정을 켜면 모든 탭 창을 묶고 탐색기로 연 문서는 자기 묶음 끝에', async (t) => {
  const base = mkdtempSync(join(tmpdir(), 'ok-tab-format-'));
  const ud = join(base, 'ud');
  const docs = join(base, '문서');
  const vendor = join(base, 'vendor');
  mkdirSync(docs, { recursive: true });
  makeVendors(vendor);
  const p1 = join(docs, '첫 자료.pdf');
  const p2 = join(docs, '둘째 자료.pdf');
  writeFileSync(p1, makePdf(1));
  writeFileSync(p2, makePdf(1));
  const a = join(docs, '공문.hwpx');
  await createBlankDocument(a, { title: '가' });
  const b = join(docs, '새 공문.hwpx');
  await createBlankDocument(b, { title: '나' });
  const aiModule = join(base, 'fake-ai.mjs');
  writeFileSync(aiModule, FAKE_AI);
  const fontsModule = join(base, 'fake-fonts.mjs');
  writeFileSync(fontsModule, FAKE_FONTS);
  const last = {
    v: 1, at: 2000, explorer: false, finalized: true,
    windows: [{ bounds: { x: 100, y: 80, width: 1300, height: 850 }, maximized: false, active: 1,
      tabs: [{ type: 'doc', path: p1 }, { type: 'editor', path: a }, { type: 'doc', path: p2 }] }],
  };
  put(join(ud, 'settings.json'), JSON.stringify({ lastTabSession: last, tabSession: last }));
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
  const [w1] = fake.windows;
  const strip = fake.views.map((v) => v.webContents).find((wc) => /tabstrip\.html$/.test(wc.mainFrame.url) && w1.contentView.children.some((x) => x.webContents === wc));
  const home = w1.contentView.children.find((v) => /\?view=home$/.test(v.webContents?.mainFrame.url ?? '')).webContents;
  const list = () => strip.sent.filter((s) => s.channel === 'tabs:list').at(-1)?.data ?? { tabs: [] };
  const order = () => list().tabs.map((x) => (x.path ? basename(x.path) : '홈'));
  await fake.invokeFrom(home, 'app:init');
  await sleep(300);

  // 탭 목록에 형식 (배지용): 홈은 null
  assert.deepEqual(list().tabs.map((x) => x.kind), [null, 'PDF', '한글', 'PDF']);
  assert.equal(list().grouped, false);
  assert.equal((await fake.invokeFrom(home, 'settings:get')).value.tabGroups, false, '기본은 끔');

  // 켜면 지금 탭을 형식별로 모은다
  const on = await fake.invokeFrom(home, 'settings:set', { tabGroups: true });
  assert.equal(on.ok, true, on.error);
  assert.ok(await until(() => list().grouped === true), '탭 줄에 묶기 켬');
  assert.deepEqual(order(), ['홈', '공문.hwpx', '첫 자료.pdf', '둘째 자료.pdf']);
  assert.equal(readSettings().tabGroups, true);

  // 탐색기로 연 한글 문서는 한글 묶음 끝에 (활성 탭 옆이 아니라)
  fake.app.emit('second-instance', {}, [process.execPath, b], docs);
  assert.ok(await until(() => order().includes('새 공문.hwpx'), 8000), '새 탭');
  assert.deepEqual(order(), ['홈', '공문.hwpx', '새 공문.hwpx', '첫 자료.pdf', '둘째 자료.pdf']);

  // 끄면 차례는 그대로 두고 묶기만 끈다
  assert.equal((await fake.invokeFrom(home, 'settings:set', { tabGroups: false })).ok, true);
  assert.ok(await until(() => list().grouped === false));
  assert.deepEqual(order(), ['홈', '공문.hwpx', '새 공문.hwpx', '첫 자료.pdf', '둘째 자료.pdf']);

  // 잘못된 값은 거절
  assert.equal((await fake.invokeFrom(home, 'settings:set', { tabGroups: 'yes' })).ok, false);
});
