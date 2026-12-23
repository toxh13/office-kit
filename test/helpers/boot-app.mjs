// main.mjs를 가짜 electron으로 띄운다 (한 프로세스에 한 번). 사용자 폴더·AI·글꼴·powershell·인터넷은 모두 시험용이다.
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { installFakeElectron, makeFakeElectron } from './fake-electron.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..', '..');
export const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
export async function until(fn, ms = 10_000) {
  for (const end = Date.now() + ms; ;) {
    const v = await fn();
    if (v || Date.now() > end) return v;
    await sleep(20);
  }
}
export const put = (p, data = 'x') => { mkdirSync(dirname(p), { recursive: true }); writeFileSync(p, data); };

const FAKE_AI = `
export async function detectProviders() { return []; }
export function defaultWorkspace() { return process.env.OFFICEKIT_TEST_WS; }
export function aiMcpEnv() { return {}; }
export function startChat() { throw new Error('시험에서는 AI를 부르지 않는다'); }
`;
const FAKE_FONTS = 'export async function ensureFonts() { return { allFontsJsPath: null, thumbnailsDir: null, fontFileByIndex: () => null }; }\n';
const WASM = Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]);

function makeVendors(dir) {
  put(join(dir, 'rhwp-studio', 'index.html'));
  put(join(dir, 'rhwp-studio', 'assets', 'rhwp_bg-test.wasm'), WASM);
  for (const f of ['index.js', 'transport.js', 'document-agent-contract.js']) put(join(dir, 'rhwp-editor-sdk', f), 'export {};');
  const o = join(dir, 'office-editor');
  put(join(o, 'index.html'));
  put(join(o, 'x2t', 'x2t.wasm'), WASM);
  put(join(o, 'x2t', 'x2t.js'), '//');
  put(join(o, 'editor', 'LICENSE.txt'));
  put(join(o, 'VERSION.json'), JSON.stringify({ onlyoffice: { version: '9', build: '9' }, files: [] }));
}

/**
 * prepare({ base, docs, ud }) → { settings, argv } (둘 다 없어도 된다): 띄우기 전에 파일·설정·명령줄 파일을 만든다.
 * init: false면 홈 화면이 아직 준비되지 않은 채로 둔다 (app:init을 부르지 않음).
 * → { base, ud, docs, fake, home, editors(), settings(), relaunched, quitDone() }
 */
export async function bootApp(prepare = async () => ({}), { init = true } = {}) {
  const base = mkdtempSync(join(tmpdir(), 'ok-boot-'));
  process.on('exit', () => { try { rmSync(base, { recursive: true, force: true }); } catch {} });
  const ud = join(base, 'ud');
  const docs = join(base, '문서');
  const vendor = join(base, 'vendor');
  mkdirSync(docs, { recursive: true });
  makeVendors(vendor);
  put(join(base, 'fake-ai.mjs'), FAKE_AI);
  put(join(base, 'fake-fonts.mjs'), FAKE_FONTS);
  const { settings, argv = [] } = await prepare({ base, docs, ud });
  if (settings) put(join(ud, 'settings.json'), JSON.stringify(settings));
  Object.assign(process.env, {
    OFFICEKIT_USER_DATA: ud, OFFICEKIT_EDITOR_VENDOR: vendor, OFFICEKIT_TEST_WS: join(base, 'ws'), OFFICEKIT_POWERSHELL: join(base, 'none.exe'),
    OFFICEKIT_AI_MODULE: join(base, 'fake-ai.mjs'), OFFICEKIT_OFFICE_FONTS_MODULE: join(base, 'fake-fonts.mjs'),
  });
  for (const k of ['OFFICEKIT_SMOKE', 'OFFICEKIT_SMOKE_EDITOR', 'OFFICEKIT_EDITOR_TEST', 'OFFICEKIT_DOC_WINDOW']) delete process.env[k];
  globalThis.fetch = async () => { throw new Error('시험에서는 인터넷을 쓰지 않는다'); };
  const fake = makeFakeElectron({ userData: ud, documents: docs });
  installFakeElectron(fake);
  const relaunched = [];
  let quits = 0;
  // 진짜처럼: before-quit을 막지 않으면 will-quit까지 간다
  fake.app.quit = function quit() {
    this.quitCalls += 1;
    let stop = false;
    this.emit('before-quit', { preventDefault() { stop = true; } });
    if (!stop && !quits) { quits += 1; this.emit('will-quit', {}); }
  };
  fake.app.relaunch = (o) => { relaunched.push(o); };
  process.argv = [process.argv[0], ...argv];
  await import(pathToFileURL(join(ROOT, 'src', 'app', 'main.mjs')).href);
  const home = await until(() => fake.views.map((v) => v.webContents).find((w) => w.mainFrame.url.endsWith('?view=home')));
  if (init) await fake.invokeFrom(home, 'app:init');
  return {
    base, ud, docs, fake, home, relaunched,
    quitDone: () => quits > 0,
    editors: () => fake.views.filter((v) => v.opts?.webPreferences?.partition && !v.webContents.isDestroyed()).map((v) => v.webContents),
    settings: () => JSON.parse(readFileSync(join(ud, 'settings.json'), 'utf8')),
  };
}
