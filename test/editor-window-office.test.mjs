// editor-window.mjs의 Office 종류(docx·xlsx·pptx) 시험 — 가짜 electron으로 창 관리자만 (서버·파일·IPC는 진짜)
//   글꼴 모듈(W5)·저장 뒤 고치기 모듈(W6)은 흉내 낸 것을 넣는다
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, renameSync, rmdirSync, rmSync, statSync, utimesSync, writeFileSync } from 'node:fs';
import { request } from 'node:http';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { makeFakeElectron } from './helpers/fake-electron.mjs';
import { deleted, makeHwpx } from './helpers/hwpx.mjs';
import { createTabWindow } from '../src/app/tab-window.mjs';
import { createBlankDocument } from '../src/core/create.mjs';
import {
  ALL_EDITABLE_EXTS, checkOoxmlBytes, cleanConvertedCopies, createEditorManager, draftFilesFor, draftPathFor, EDITABLE_EXTS, EDITOR_KINDS, editorKindOf,
  officeOpenProblem, OFFICE_DRAFTS_DIR, OFFICE_EXTS,
} from '../src/app/editor-window.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const sha = (b) => createHash('sha1').update(b).digest('hex');
async function until(fn, ms = 5000, step = 20) {
  const end = Date.now() + ms;
  for (;;) { const v = await fn(); if (v || Date.now() > end) return v; await sleep(step); }
}
const put = (p, data = 'x') => { mkdirSync(dirname(p), { recursive: true }); writeFileSync(p, data); };

function get(url) {
  return new Promise((ok, fail) => {
    const req = request(url, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => ok({ status: res.statusCode, headers: res.headers, body: Buffer.concat(chunks) }));
    });
    req.on('error', fail);
    req.end();
  });
}

/** 시험용 묶음: 한글(studio·sdk) + Office(vendor/office-editor) + Office host 폴더 */
function makeBundles(dir) {
  put(join(dir, 'rhwp-studio', 'index.html'), '<!doctype html><title>studio</title>');
  put(join(dir, 'rhwp-studio', 'rhwp_bg.wasm'), Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]));
  for (const f of ['index.js', 'transport.js', 'document-agent-contract.js']) put(join(dir, 'rhwp-editor-sdk', f), 'export {};');
  const office = join(dir, 'office-editor');
  put(join(office, 'index.html'), '<!doctype html><title>app</title>');
  put(join(office, 'x2t', 'x2t.js'), 'var x;');
  put(join(office, 'x2t', 'x2t.wasm'), Buffer.from([0, 0x61, 0x73, 0x6d, 1, 0, 0, 0]));
  put(join(office, 'editor', 'LICENSE.txt'), 'AGPL');
  put(join(office, 'editor', 'sdkjs', 'common', 'AllFonts.js'), '// 묶음 글꼴');
  put(join(office, 'VERSION.json'), JSON.stringify({ onlyoffice: { version: '9.4.0', build: '9.4.0.129' }, filex: { tag: 'v0.3.1' }, files: { a: 1 } }));
  const officeHost = join(dir, 'office-host');
  for (const f of ['host.html', 'host.js', 'host.css', 'office-preload.cjs']) put(join(officeHost, f), '//');
  return { studio: join(dir, 'rhwp-studio'), sdk: join(dir, 'rhwp-editor-sdk'), host: join(ROOT, 'src', 'app', 'editor'), office, officeHost };
}

/**
 * 탭 창 시험 묶음: 편집 뷰를 붙일 탭 창(문서마다 하나, main 임시 연결과 같은 모양)과 탭 제목 기록.
 * tab(i): partition이 있는 i번째 편집 뷰 → { view, wc, host, webContents } (음수면 뒤에서)
 */
function tabHarness(fake, mgrOf) {
  const titles = new Map(); // 문서 경로 → 탭 제목 (onTabChange)
  const closed = [];        // onTabChange closed를 받은 경로
  const hostOf = new Map(); // 편집 뷰 → 붙은 탭 창
  const opts = {
    WebContentsView: fake.WebContentsView,
    hostFor: () => {
      const host = createTabWindow({ BaseWindow: fake.BaseWindow, WebContentsView: fake.WebContentsView, show: false });
      const attach = host.attach;
      host.attach = (view, role) => { hostOf.set(view, host); return attach(view, role); };
      return host;
    },
    onTabChange: (p, c) => { if (c.title) titles.set(p, c.title); if (c.closed) closed.push(p); },
  };
  const tabs = () => fake.views.filter((v) => v.opts?.webPreferences?.partition)
    .map((view) => ({ view, wc: view.webContents, host: hostOf.get(view), webContents: view.webContents }));
  const tab = (i) => tabs().at(i);
  const pathOf = (tb) => mgrOf().entryOfWc(tb.wc.id)?.path;
  const title = (tb) => titles.get(pathOf(tb));
  return { opts, titles, closed, tabs, tab, pathOf, title };
}

/** OOXML 바이트에 부분 하나를 더한 사본 (고치기 흉내) */
async function withPart(bytes, name, text) {
  const z = await JSZip.loadAsync(bytes);
  z.file(name, text);
  return new Uint8Array(await z.generateAsync({ type: 'uint8array' }));
}

test('종류 나누기: 확장자로 hwp / office', () => {
  assert.deepEqual(EDITABLE_EXTS, ['hwp', 'hwpx', 'hwt'], 'main.mjs가 쓰는 이름은 한글만 (예전 그대로)');
  assert.deepEqual(OFFICE_EXTS, ['docx', 'xlsx', 'pptx']);
  assert.deepEqual(ALL_EDITABLE_EXTS, ['hwp', 'hwpx', 'hwt', 'docx', 'xlsx', 'pptx']);
  assert.deepEqual(EDITOR_KINDS, { hwp: EDITABLE_EXTS, office: OFFICE_EXTS });
  for (const p of ['a.hwp', 'C:\\x\\b.HWPX', 'c.hwt', 'hwpx']) assert.equal(editorKindOf(p), 'hwp', p);
  for (const p of ['a.docx', 'C:\\x\\b.XLSX', 'c.pptx', 'pptx']) assert.equal(editorKindOf(p), 'office', p);
  for (const p of ['a.doc', 'b.xlsm', 'c.pdf', 'd', '', null]) assert.equal(editorKindOf(p), null, String(p));
});

test('Office 편집 창 (가짜 electron)', async (t) => {
  const base = mkdtempSync(join(tmpdir(), 'ok-office-win-'));
  const ud = join(base, 'ud');
  const docs = join(base, '문서');
  mkdirSync(docs, { recursive: true });
  const dirs = makeBundles(join(base, 'vendor'));
  const docx = join(docs, '메모.docx');
  const xlsx = join(docs, '표.xlsx');
  const pptx = join(docs, '발표.pptx');
  const hwpx = join(docs, '보고서.hwpx');
  for (const p of [docx, xlsx, pptx, hwpx]) await createBlankDocument(p);

  const fake = makeFakeElectron({ version: '0.2.0-test' });
  const logs = [];
  const fontsCalls = [];
  const fontsDir = join(base, 'fonts');
  put(join(fontsDir, 'AllFonts.js'), '// 이 PC 글꼴');
  const fixCalls = []; const fixOriginals = [];
  let fixMode = 'add';
  const saved = []; const downloaded = []; const dirtyChanges = []; const backups = [];
  const stateStore = new Map();
  const h = tabHarness(fake, () => mgr);
  const mgr = createEditorManager({
    app: fake.app, ...h.opts, ipcMain: fake.ipcMain, session: fake.session, dialog: fake.dialog,
    shell: fake.shell, nativeTheme: fake.nativeTheme, appRoot: base, userData: ud, dirs,
    getBackups: () => ({ backup: (p) => { backups.push(p); return { file: `${p}.bak` }; } }),
    onSaved: (p) => saved.push(p), onDownloaded: (p) => downloaded.push(p), onDirtyChange: (p, d) => dirtyChanges.push([p, d]),
    officeState: { get: (k) => stateStore.get(k), set: (k, v) => { stateStore.set(k, v); } },
    fonts: {
      async ensureFonts(o) {
        fontsCalls.push(o);
        return { allFontsJsPath: join(fontsDir, 'AllFonts.js'), thumbnailsDir: join(fontsDir, 'thumbs'), fontFileByIndex: () => null };
      },
    },
    fixups: {
      async applyFixups(ext, bytes, o) {
        fixCalls.push(ext);
        fixOriginals.push(o?.original ? sha(o.original) : null);
        if (fixMode === 'throw') throw new Error('고치기 실패 흉내');
        if (fixMode === 'broken') return { bytes: new Uint8Array([1, 2, 3]), applied: ['깨뜨림'] };
        if (fixMode === 'none') return { bytes, applied: [] };
        return { bytes: await withPart(bytes, 'okfix.txt', ext), applied: [`${ext} 고침`] };
      },
    },
    log: (...a) => logs.push(a.join(' ')),
    userName: '시험 사용자',
    limits: { printIntervalMs: 300 },
  });
  t.after(async () => {
    await mgr.closeAll({ force: true });
    fake.app.emit('will-quit');
    await mgr.dispose();
    rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  });

  const { tab, title, pathOf } = h;
  const call = (w, channel, ...args) => fake.invoke(w.webContents, channel, ...args);

  let dw;
  await t.test('열기: 제목·partition·preload·host 주소·WebRTC 정책', async () => {
    assert.deepEqual(mgr.available('office'), { available: true, reason: null });
    assert.equal(mgr.available().available, true, '기본은 한글 묶음 확인 (main.mjs 그대로)');
    const r = await mgr.openEditor(docx);
    assert.deepEqual({ ...r }, { path: docx, kind: 'office', reused: false, available: true, reason: null, notice: null });
    dw = tab(0);
    assert.equal(title(dw), '메모.docx - 문서 편집 (Office Kit)');
    assert.equal(dw.view.opts.webPreferences.partition, 'officekit-office');
    assert.equal(dw.view.opts.webPreferences.preload, join(dirs.officeHost, 'office-preload.cjs'));
    assert.equal(dw.view.opts.webPreferences.sandbox, true);
    assert.equal(dw.view.opts.webPreferences.contextIsolation, true);
    assert.equal(dw.view.opts.webPreferences.nodeIntegrationInSubFrames, false);
    assert.match(dw.webContents.mainFrame.url, /^http:\/\/127\.0\.0\.1:\d+\/office-host\/host\.html$/);
    assert.equal(dw.webContents.webrtcPolicy, 'disable_non_proxied_udp');
    assert.doesNotMatch(title(dw), /ONLYOFFICE/i);
    await mgr.openEditor(xlsx);
    await mgr.openEditor(pptx);
    assert.equal(title(tab(1)), '표.xlsx - 표 편집 (Office Kit)');
    assert.equal(title(tab(2)), '발표.pptx - 슬라이드 편집 (Office Kit)');
    const again = await mgr.openEditor(docx);
    assert.equal(again.reused, true);
    assert.equal(h.tabs().length, 3);
    assert.equal(mgr.isOpen(docx), true);
    assert.equal(mgr.kindOf(docx), 'office');
  });

  await t.test('세션: officekit-office — 죽은 프록시(127.0.0.3만 바로), 맞춤법 사전 주소 죽임, 요청 막기, 권한', async () => {
    const s = fake.sessions.get('officekit-office');
    const info = mgr.serverInfo();
    const officeHost = new URL(info.officeOrigin).hostname;
    // 바로 가는 것은 우리 서버 두 곳의 주소:포트뿐 (<-loopback>: 이 PC의 다른 포트는 죽은 프록시로 → TURN-TCP로 이 PC 서비스에 못 닿음)
    assert.deepEqual(s.proxy, { mode: 'fixed_servers', proxyRules: 'socks5://127.0.0.1:9', proxyBypassRules: `<-loopback>;${new URL(info.origin).host};${new URL(info.officeOrigin).host}` });
    if (process.platform === 'win32') assert.equal(officeHost, '127.0.0.3');
    assert.equal(s.dictionaryUrl, 'http://127.0.0.1:9/');
    assert.equal(s.spellcheck, false);
    const allowed = (url) => new Promise((r) => s.handlers.beforeRequest({ url }, (x) => r(!x.cancel)));
    const pkg = `${info.officeOrigin}/office/${info.officeKey}/`;
    for (const url of [`${info.origin}/office-host/host.html`, `${pkg}index.html`, `${pkg}x2t/x2t.wasm`, 'blob:null/abc', 'data:text/plain,a', 'about:blank']) {
      assert.equal(await allowed(url), true, url);
    }
    for (const url of ['https://example.com/', 'http://example.com/', `${info.origin}/host/host.html`, `${info.origin}/sdk/index.js`,
      `${info.studioOrigin}/studio/index.html`, `${info.officeOrigin}/office/other/index.html`, `ws://${new URL(info.officeOrigin).host}/`,
      'https://www.onlyoffice.com/', 'http://127.0.0.1:9/', 'file:///C:/Windows/win.ini']) {
      assert.equal(await allowed(url), false, url);
    }
    // 권한: 클립보드 쓰기만, 이 관리자의 Office 창에서만
    const perm = (wc, p) => new Promise((r) => s.handlers.permission(wc, p, r, {}));
    assert.equal(await perm(dw.webContents, 'clipboard-sanitized-write'), true);
    for (const p of ['local-fonts', 'media', 'geolocation', 'notifications', 'display-capture', 'clipboard-read', 'openExternal']) {
      assert.equal(await perm(dw.webContents, p), false, p);
    }
    assert.equal(await perm({ id: 9999 }, 'clipboard-sanitized-write'), false);
    assert.equal(s.handlers.permissionCheck(dw.webContents, 'clipboard-sanitized-write'), true);
    assert.equal(s.handlers.permissionCheck(dw.webContents, 'local-fonts'), false);
  });

  await t.test('한글 창과 같이: 세션·주소가 따로 (한글 세션은 예전 그대로)', async () => {
    const r = await mgr.openEditor(hwpx);
    assert.equal(r.kind, 'hwp');
    const hw = tab(-1);
    assert.equal(title(hw), '보고서.hwpx - 한글 편집 (Office Kit)');
    assert.equal(hw.view.opts.webPreferences.partition, 'officekit-editor');
    assert.match(hw.view.opts.webPreferences.preload, /editor[\\/]editor-preload\.cjs$/);
    assert.match(hw.webContents.mainFrame.url, /\/host\/host\.html$/);
    const s = fake.sessions.get('officekit-editor');
    const info = mgr.serverInfo();
    assert.deepEqual(s.proxy, { mode: 'fixed_servers', proxyRules: 'socks5://127.0.0.1:9', proxyBypassRules: `<-loopback>;${new URL(info.origin).host};${new URL(info.studioOrigin).host}` });
    const allowed = (url) => new Promise((res) => s.handlers.beforeRequest({ url }, (x) => res(!x.cancel)));
    assert.equal(await allowed(`${info.studioOrigin}/studio/index.html`), true);
    assert.equal(await allowed(`${info.officeOrigin}/office/${info.officeKey}/index.html`), false, '한글 창은 Office 출처에 닿지 않는다');
    const perm = (wc, p) => new Promise((res) => s.handlers.permission(wc, p, res, {}));
    assert.equal(await perm(hw.webContents, 'local-fonts'), true, '한글 창 권한은 예전 그대로');
    assert.equal(await perm(dw.webContents, 'local-fonts'), false, 'Office 창은 한글 세션 권한을 받지 못한다');
    // 한글 창은 Office 전용 IPC를 못 쓴다
    const d = await call(hw, 'editor:download', 'a.pdf', new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d]), 'application/pdf');
    assert.equal(d.ok, false);
    assert.match(d.error, /허용되지 않은 요청/);
    const doc = await call(hw, 'editor:get-document');
    assert.equal(doc.ok, true, doc.error);
    assert.equal(doc.value.kind, 'hwp');
    assert.ok(doc.value.studioUrl);
    assert.equal(doc.value.appUrl, undefined);
    assert.equal(doc.value.notice, undefined);
    hw.wc.close();
    // 변경 추적이 든 HWPX: 읽기 전용 + 알림, 저장하면 거절하고 파일은 그대로
    const tracked = await makeHwpx(join(base, '추적.hwpx'), { body: deleted('지운 글') });
    const before = readFileSync(tracked);
    await mgr.openEditor(tracked);
    const tw = h.tabs().at(-1);
    const td = await call(tw, 'editor:get-document');
    assert.equal(td.value.readOnly, true);
    assert.match(td.value.notice, /변경 추적/);
    const saved = await call(tw, 'editor:save', new Uint8Array(before));
    assert.equal(saved.ok, false);
    assert.match(saved.error, /변경 추적/);
    assert.deepEqual(readFileSync(tracked), before);
    tw.wc.close();
  });

  await t.test('보낸 쪽 확인: host 최상위 틀 + /office-host/ 경로만', async () => {
    const wc = dw.webContents;
    const orig = wc.mainFrame.url;
    const fn = fake.ipcMain.handlers.get('editor:get-document');
    // 하위 틀에서 온 요청
    let r = await fn(fake.evOf(wc, { url: orig }));
    assert.equal(r.ok, false);
    // 같은 출처라도 한글 host 경로면 거절
    wc.mainFrame.url = orig.replace('/office-host/', '/host/');
    r = await fn(fake.evOf(wc));
    assert.equal(r.ok, false);
    wc.mainFrame.url = orig;
    r = await fn(fake.evOf(wc));
    assert.equal(r.ok, true, r.error);
  });

  await t.test('editor:get-document: 앱 주소·locale·about, 글꼴 목록을 먼저 준비 (W5 ensureFonts)', async () => {
    const r = await call(dw, 'editor:get-document');
    assert.equal(r.ok, true, r.error);
    const v = r.value;
    const info = mgr.serverInfo();
    assert.equal(v.kind, 'office');
    assert.equal(v.name, '메모.docx');
    assert.equal(v.ext, 'docx');
    assert.equal(v.appUrl, `${info.officeOrigin}/office/${info.officeKey}/index.html`);
    assert.equal(v.locale, 'ko-KR');
    assert.equal(v.mime, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    assert.equal(v.title, '문서 편집');
    assert.equal(v.theme, 'light');
    assert.equal(v.readOnly, false);
    assert.equal(v.available, true);
    assert.equal(v.draft, null);
    assert.equal(v.userName, '시험 사용자', '변경 내용 추적·메모 작성자 (\'나\'가 아님)');
    assert.equal(v.fontsWarning, null);
    assert.ok(v.bytes instanceof Uint8Array);
    assert.equal(sha(v.bytes), sha(readFileSync(docx)));
    assert.equal(v.about.appVersion, '0.2.0-test');
    assert.deepEqual(v.about.bundle, { onlyoffice: { version: '9.4.0', build: '9.4.0.129' }, filex: { tag: 'v0.3.1' } }, '파일 목록은 빼고');
    assert.equal(fontsCalls.length, 1, '글꼴 준비는 한 번');
    assert.deepEqual(fontsCalls[0], { userData: ud, editorVersion: info.officeVersion });
    // 서버가 이 PC 글꼴 목록을 내준다
    const all = await get(`${info.officeOrigin}/office/${info.officeKey}/editor/sdkjs/common/AllFonts.js`);
    assert.match(all.body.toString(), /이 PC 글꼴/);
    const x = await call(tab(1), 'editor:get-document');
    assert.equal(x.value.title, '표 편집');
    assert.equal(fontsCalls.length, 1);
  });

  await t.test('저장: 형식 확인 → 고치기(W6) → 백업 → 쓰기 → onSaved', async () => {
    const before = readFileSync(docx);
    // 형식이 아닌 바이트는 저장하지 않는다
    for (const bad of [new Uint8Array([1, 2, 3]), new Uint8Array(readFileSync(hwpx)), new Uint8Array(readFileSync(xlsx))]) {
      const r = await call(dw, 'editor:save', bad, { reason: 'user' });
      assert.equal(r.ok, false);
      assert.equal(r.code, 'BAD_FORMAT');
      assert.match(r.error, /Word 문서\(\.docx\)/);
    }
    assert.equal(sha(readFileSync(docx)), sha(before));
    assert.equal(fixCalls.length, 0);
    const edited = await withPart(readFileSync(docx), 'edited.txt', '편집');
    // 사용자 조작 없이(편집기 틀이 혼자) 보낸 저장·내려받기·인쇄는 거절
    fake.noUserAct = true;
    const realNow = Date.now;
    Date.now = () => realNow() + 60_000; // 마지막 조작 뒤 1분이 지난 것처럼
    try {
      for (const [ch, ...a] of [['editor:save', edited, { reason: 'user' }], ['editor:download', 'x.pdf', new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d]), ''], ['editor:print', new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d])]]) {
        const no = await call(dw, ch, ...a);
        assert.equal(no.code, 'NO_USER_ACTION', `${ch}: ${no.error}`);
      }
    } finally { fake.noUserAct = false; Date.now = realNow; }
    const r = await call(dw, 'editor:save', edited, { reason: 'user' });
    assert.equal(r.ok, true, r.error);
    assert.deepEqual(fixCalls, ['docx']);
    assert.deepEqual(fixOriginals, [sha(before)], '고치기에 덮어쓰기 전 원래 파일을 넘긴다 (원본에서 옮기기)');
    assert.deepEqual(r.value.fixups, ['docx 고침']);
    assert.equal(r.value.warning, null);
    assert.equal(r.value.backup, `${docx}.bak`);
    assert.deepEqual(backups, [docx]);
    assert.deepEqual(saved, [docx]);
    const z = await JSZip.loadAsync(readFileSync(docx));
    assert.equal(await z.file('okfix.txt')?.async('string'), 'docx', '고친 바이트를 저장');
    assert.equal(await z.file('edited.txt')?.async('string'), '편집');
    // reason이 없어도 사용자 저장
    fixMode = 'none';
    const r2 = await call(dw, 'editor:save', edited);
    assert.equal(r2.ok, true, r2.error);
    assert.equal(sha(readFileSync(docx)), sha(edited));
    // 바깥 변경으로 보지 않는다 (자기 저장)
    assert.equal(mgr.notifyExternalChange(docx), false);
  });

  await t.test('고치기가 실패하면 원래 바이트로 저장, pptx만 알림 띠(warning)', async () => {
    fixMode = 'throw';
    const d = await withPart(readFileSync(docx), 'v3.txt', '3');
    let r = await call(dw, 'editor:save', d);
    assert.equal(r.ok, true, r.error);
    assert.equal(r.value.warning, null);
    assert.equal(sha(readFileSync(docx)), sha(d));
    const pw = tab(2);
    assert.equal((await call(pw, 'editor:get-document')).ok, true);
    const p = await withPart(readFileSync(pptx), 'v.txt', 'p');
    r = await call(pw, 'editor:save', p);
    assert.equal(r.ok, true, r.error);
    assert.match(r.value.warning, /PowerPoint/);
    assert.equal(sha(readFileSync(pptx)), sha(p));
    // 고친 결과가 형식에 맞지 않으면 원래 바이트
    fixMode = 'broken';
    const p2 = await withPart(readFileSync(pptx), 'v2.txt', 'p');
    r = await call(pw, 'editor:save', p2);
    assert.equal(r.ok, true, r.error);
    assert.equal(sha(readFileSync(pptx)), sha(p2));
    assert.match(r.value.warning, /PowerPoint/);
    assert.ok(logs.some((l) => /고친 결과가 형식에 맞지 않습니다/.test(l)));
    fixMode = 'add';
  });

  await t.test('fixOoxml 모양(W6 실제 모듈 이름)도 받는다: { bytes, fixes, error, notify }', async () => {
    const base2 = mkdtempSync(join(tmpdir(), 'ok-office-fix-'));
    const fake2 = makeFakeElectron({ version: '0.2.0-test' });
    const doc = join(base2, '발표.pptx');
    await createBlankDocument(doc);
    const h2 = tabHarness(fake2, () => m2);
    const m2 = createEditorManager({
      app: fake2.app, ...h2.opts, ipcMain: fake2.ipcMain, session: fake2.session, dialog: fake2.dialog,
      shell: fake2.shell, appRoot: base2, userData: join(base2, 'ud'), dirs, log: () => {},
      fonts: { ensureFonts: async () => { throw new Error('글꼴 실패 흉내'); } },
      fixups: { async fixOoxml(bytes, ext) { return { bytes, changed: false, fixes: [], error: `${ext} 고치기 실패 (흉내)`, notify: true }; } },
    });
    try {
      await m2.openEditor(doc);
      const w = h2.tab(0);
      const g = await fake2.invoke(w.webContents, 'editor:get-document');
      assert.equal(g.ok, true, g.error);
      assert.match(g.value.fontsWarning, /글꼴 목록을 만들지 못해/, '글꼴을 못 만들어도 연다');
      const r = await fake2.invoke(w.webContents, 'editor:save', new Uint8Array(readFileSync(doc)));
      assert.equal(r.ok, true, r.error);
      assert.equal(r.value.warning, 'pptx 고치기 실패 (흉내)');
    } finally {
      await m2.closeAll({ force: true }); // 창 감시(폴더)를 먼저 끈다
      await m2.dispose();
      rmSync(base2, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
    }
  });

  await t.test('글꼴 준비가 너무 늦으면 기다리지 않고 묶음 글꼴로 연다 (limits.fontsTimeoutMs)', async () => {
    const base3 = mkdtempSync(join(tmpdir(), 'ok-office-slow-'));
    const fake3 = makeFakeElectron({ version: '0.2.0-test' });
    const doc = join(base3, '느림.docx');
    await createBlankDocument(doc);
    const lines = [];
    const h3 = tabHarness(fake3, () => m3);
    const m3 = createEditorManager({
      app: fake3.app, ...h3.opts, ipcMain: fake3.ipcMain, session: fake3.session, dialog: fake3.dialog,
      shell: fake3.shell, appRoot: base3, userData: join(base3, 'ud'), dirs, log: (...a) => lines.push(a.join(' ')),
      limits: { fontsTimeoutMs: 150 },
      fonts: { ensureFonts: () => new Promise(() => {}) }, // 끝나지 않는 글꼴 준비
    });
    try {
      await m3.openEditor(doc);
      const t0 = Date.now();
      const g = await fake3.invoke(h3.tab(0).wc, 'editor:get-document');
      assert.equal(g.ok, true, g.error);
      assert.ok(Date.now() - t0 < 3000);
      assert.ok(lines.some((l) => /글꼴 목록 준비가 늦어/.test(l)));
      // 설정 값: 함수처럼 JSON으로 못 바꾸는 값은 거절 (메모리 보관)
      const w = h3.tab(0).wc;
      assert.equal((await fake3.invoke(w, 'editor:state', 'set', 'k', 1)).ok, true);
      assert.equal((await fake3.invoke(w, 'editor:state', 'get', 'k')).value, 1);
      assert.equal((await fake3.invoke(w, 'editor:state', 'set', 'k', null)).ok, true);
      assert.equal((await fake3.invoke(w, 'editor:state', 'get', 'k')).value, null);
      assert.equal((await fake3.invoke(w, 'editor:state', 'set', 'f', () => 1)).code, 'BAD_VALUE');
    } finally {
      await m3.closeAll({ force: true });
      await m3.dispose();
      rmSync(base3, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
    }
  });

  await t.test('자동 저장(reason:auto): 원본은 그대로, userData/office-drafts/<sha1>.<ext> 사본 → 다음 열기에 복구 제안', async () => {
    const before = sha(readFileSync(docx));
    const n0 = saved.length; const b0 = backups.length; const f0 = fixCalls.length;
    const draftBytes = await withPart(readFileSync(docx), 'draft.txt', '자동 저장');
    const r = await call(dw, 'editor:save', draftBytes, { reason: 'auto' });
    assert.equal(r.ok, true, r.error);
    assert.equal(r.value.draft, true);
    const file = draftPathFor(ud, docx);
    assert.equal(file, join(ud, OFFICE_DRAFTS_DIR, `${sha(process.platform === 'win32' ? docx.toLowerCase() : docx)}.docx`));
    assert.equal(mgr.draftPath(docx), file);
    assert.equal(sha(readFileSync(file)), sha(draftBytes));
    assert.equal(sha(readFileSync(docx)), before, '사용자 파일을 몰래 덮어쓰지 않는다');
    assert.equal(saved.length, n0, 'onSaved 없음');
    assert.equal(backups.length, b0, '백업 없음');
    assert.equal(fixCalls.length, f0, '사본에는 고치기 없음');
    // 형식이 아니면 사본도 쓰지 않는다
    assert.equal((await call(dw, 'editor:save', new Uint8Array([9]), { reason: 'auto' })).ok, false);
    // 사본이 파일보다 새로우면 제안
    const old = new Date(Date.now() - 60_000);
    utimesSync(docx, old, old);
    let g = await call(dw, 'editor:get-document');
    assert.equal(g.value.draft.size, draftBytes.length);
    assert.ok(g.value.draft.mtimeMs > g.value.mtimeMs);
    assert.equal(g.value.draft.bytes, undefined, '바이트는 editor:draft read로');
    const rd = await call(dw, 'editor:draft', 'read');
    assert.equal(rd.ok, true, rd.error);
    assert.equal(sha(rd.value.bytes), sha(draftBytes));
    // 버리기
    g = await call(dw, 'editor:get-document');
    assert.equal(g.value.draft.size, draftBytes.length, '답하지 않았으면 다시 불러와도 권한다');
    const dd = await call(dw, 'editor:draft', 'discard');
    assert.deepEqual(dd.value, { discarded: true });
    assert.deepEqual(draftFilesFor(ud, docx), []);
    // 파일이 더 새로우면 제안하지 않는다
    assert.equal((await call(dw, 'editor:save', draftBytes, { reason: 'auto' })).ok, true);
    const future = new Date(Date.now() + 60_000);
    utimesSync(docx, future, future);
    g = await call(dw, 'editor:get-document');
    assert.equal(g.value.draft, null);
    const none = await call(dw, 'editor:draft', 'read');
    assert.equal(none.ok, false);
    assert.equal(none.code, 'NO_DRAFT');
    assert.equal((await call(dw, 'editor:draft', 'write')).ok, false);
    // 정상 저장하면 사본을 지운다
    assert.equal((await call(dw, 'editor:save', draftBytes, { reason: 'auto' })).ok, true);
    assert.equal(existsSync(file), true);
    assert.equal((await call(dw, 'editor:save', draftBytes, { reason: 'user' })).ok, true);
    assert.equal(existsSync(file), false);
  });

  await t.test('복구 / 버리기에 답하지 않고 닫으면 복구 사본을 남기고 다음에 다시 묻는다', async () => {
    const doc = join(docs, '복구.docx');
    await createBlankDocument(doc);
    await mgr.openEditor(doc);
    let w = tab(-1);
    const draftBytes = await withPart(readFileSync(doc), 'draft.txt', '자동 저장');
    assert.equal((await call(w, 'editor:save', draftBytes, { reason: 'auto' })).ok, true);
    const file = draftPathFor(ud, doc);
    // 앱이 죽은 뒤 다시 연 것처럼: 파일이 사본보다 오래됨 → 띠
    w.wc.close(); // 앱이 죽은 것처럼: 정상 닫기가 아니다
    const old = new Date(Date.now() - 60_000);
    utimesSync(doc, old, old);
    await mgr.openEditor(doc);
    w = tab(-1);
    let g = await call(w, 'editor:get-document');
    assert.equal(g.value.draft?.size, draftBytes.length);
    // 답하지 않고 Ctrl+W (편집한 것 없음 → 묻지 않고 닫힘)
    void mgr.close(pathOf(w));
    assert.ok(await until(() => w.wc.isDestroyed()));
    assert.equal(draftFilesFor(ud, doc).length, 1, '유일한 사본을 지우지 않는다');
    await mgr.openEditor(doc);
    w = tab(-1);
    g = await call(w, 'editor:get-document');
    assert.equal(g.value.draft?.size, draftBytes.length, '다시 연 창에서 다시 묻는다');
    // 사용자 저장도 답하기 전에는 사본을 지우지 않는다
    fixMode = 'none';
    assert.equal((await call(w, 'editor:save', new Uint8Array(readFileSync(doc)), { reason: 'user' })).ok, true);
    assert.equal(draftFilesFor(ud, doc).length, 1);
    // 복구한 내용은 편집 창이 '저장 안 함' 상태로 들고 있다 → 닫을 때 묻고, '저장 안 함'을 고르면 지운다
    utimesSync(doc, old, old);
    g = await call(w, 'editor:get-document');
    assert.ok(g.value.draft);
    assert.equal((await call(w, 'editor:draft', 'read')).ok, true);
    fake.replies.set(w.wc.id, true);
    fake.dialogAnswers.push(1);
    void mgr.close(pathOf(w));
    assert.ok(await until(() => w.wc.isDestroyed()));
    assert.deepEqual(draftFilesFor(ud, doc), []);
  });

  await t.test('다른 이름으로 저장: 같은 형식만, 다른 형식은 내려받기로', async () => {
    const bytes = new Uint8Array(readFileSync(docx));
    let r = await call(dw, 'editor:save-as', bytes, 'pdf');
    assert.equal(r.ok, false);
    assert.equal(r.code, 'UNSUPPORTED');
    assert.match(r.error, /다른 형식으로 내려받기/);
    r = await call(dw, 'editor:save-as', new Uint8Array(readFileSync(xlsx)), 'xlsx');
    assert.equal(r.ok, false);
    fake.saveDialogAnswers.push({ canceled: false, filePath: join(docs, '메모 사본') });
    r = await call(dw, 'editor:save-as', bytes, 'docx');
    assert.equal(r.ok, true, r.error);
    assert.equal(r.value.name, '메모 사본.docx');
    assert.deepEqual(fake.saveDialogs.at(-1).filters, [{ name: 'Word 문서 (.docx)', extensions: ['docx'] }]);
    assert.equal(title(dw), '메모 사본.docx - 문서 편집 (Office Kit)');
    assert.equal(mgr.isOpen(join(docs, '메모 사본.docx')), true);
    assert.equal(mgr.isOpen(docx), false);
    // 취소
    fake.saveDialogAnswers.push({ canceled: true });
    r = await call(dw, 'editor:save-as', bytes, 'docx');
    assert.deepEqual(r.value, { canceled: true });
  });

  await t.test('editor:download: 저장 대화상자 → 파일, 형식 허용 목록·바이트 확인·열린 문서 거절', async () => {
    const pdf = new Uint8Array(Buffer.from('%PDF-1.7\n가나다'));
    fake.saveDialogAnswers.push({ canceled: false, filePath: join(docs, '내보낸.pdf') });
    let r = await call(dw, 'editor:download', '메모.pdf', pdf, 'application/pdf');
    assert.equal(r.ok, true, r.error);
    assert.deepEqual(r.value, { saved: true, name: '내보낸.pdf', ext: 'pdf', size: pdf.length, path: join(docs, '내보낸.pdf') });
    assert.equal(readFileSync(join(docs, '내보낸.pdf'), 'utf8'), '%PDF-1.7\n가나다');
    const sd = fake.saveDialogs.at(-1);
    assert.equal(sd.defaultPath, join(docs, '메모.pdf'));
    assert.deepEqual(sd.filters, [{ name: 'PDF 문서 (.pdf)', extensions: ['pdf'] }]);
    assert.deepEqual(downloaded, [join(docs, '내보낸.pdf')]);
    // 이름의 경로 구분자는 지운다
    fake.saveDialogAnswers.push({ canceled: true });
    r = await call(dw, 'editor:download', '..\\..\\evil/x.pdf', pdf, 'application/pdf');
    assert.deepEqual(r.value, { canceled: true });
    assert.equal(fake.saveDialogs.at(-1).defaultPath, join(docs, '.._.._evil_x.pdf'));
    // 받지 않는 형식, 형식과 다른 바이트
    for (const [name, bytes] of [['a.exe', pdf], ['a.bat', pdf], ['a.docm', pdf], ['a.lnk', pdf]]) {
      r = await call(dw, 'editor:download', name, bytes, '');
      assert.equal(r.ok, false, name);
      assert.equal(r.code, 'UNSUPPORTED', name);
    }
    for (const [name, bytes] of [['a.pdf', new Uint8Array([1, 2])], ['a.odt', pdf], ['a.docx', pdf], ['a.png', pdf]]) {
      r = await call(dw, 'editor:download', name, bytes, '');
      assert.equal(r.ok, false, name);
      assert.equal(r.code, 'BAD_FORMAT', name);
    }
    assert.equal((await call(dw, 'editor:download', 'a.pdf', new Uint8Array(0), '')).ok, false);
    // 편집 창에 열린 문서로는 내려받지 않는다
    fake.saveDialogAnswers.push({ canceled: false, filePath: xlsx });
    r = await call(dw, 'editor:download', '표.xlsx', new Uint8Array(readFileSync(xlsx)), '');
    assert.equal(r.ok, false);
    assert.equal(r.code, 'IN_USE');
    // 텍스트 형식은 그대로, 확장자가 없으면 붙인다
    fake.saveDialogAnswers.push({ canceled: false, filePath: join(docs, '글') });
    r = await call(dw, 'editor:download', '메모.txt', new Uint8Array(Buffer.from('글')), 'text/plain');
    assert.equal(r.ok, true, r.error);
    assert.equal(r.value.name, '글.txt');
  });

  await t.test('editor:print: 임시 PDF → 기본 PDF 앱, 없으면 저장 대화상자', async () => {
    const pdf = new Uint8Array(Buffer.from('%PDF-1.4\n인쇄'));
    // 창마다 처음 한 번은 묻는다 (취소 → 열지 않음)
    let d0 = fake.dialogs.length; const o0 = fake.opened.length;
    fake.dialogAnswers.push(1);
    let r = await call(dw, 'editor:print', pdf);
    assert.equal(r.ok, true, r.error);
    assert.deepEqual(r.value, { canceled: true });
    assert.equal(fake.dialogs[d0].message, '인쇄용 PDF를 기본 PDF 앱으로 열까요?');
    assert.equal(fake.opened.length, o0);
    await sleep(350);
    fake.dialogAnswers.push(0);
    r = await call(dw, 'editor:print', pdf);
    assert.equal(r.ok, true, r.error);
    assert.equal(r.value.opened, true);
    // 바로 다시 부르면 거절 (편집기 틀이 PDF 앱을 연달아 띄우지 못하게), 간격이 지나면 묻지 않고 연다
    const busy = await call(dw, 'editor:print', pdf);
    assert.equal(busy.ok, false);
    assert.equal(busy.code, 'BUSY');
    await sleep(350);
    d0 = fake.dialogs.length;
    r = await call(dw, 'editor:print', pdf);
    assert.equal(r.value.opened, true);
    assert.equal(fake.dialogs.length, d0, '두 번째부터는 묻지 않는다');
    rmSync(dirname(fake.opened.at(-2)), { recursive: true, force: true });
    const file = fake.opened.at(-1);
    assert.equal(r.value.path, file);
    assert.match(file, /officekit-print[\\/][0-9a-f]{12}[\\/]메모 사본\.pdf$/);
    assert.equal(readFileSync(file, 'utf8'), '%PDF-1.4\n인쇄');
    // PDF가 아니면 거절
    r = await call(dw, 'editor:print', new Uint8Array([1, 2, 3, 4, 5]));
    assert.equal(r.ok, false);
    assert.equal(r.code, 'BAD_FORMAT');
    // PDF 앱이 없으면 저장
    fake.openPathResult = '연결된 앱 없음';
    fake.saveDialogAnswers.push({ canceled: false, filePath: join(docs, '인쇄본.pdf') });
    await sleep(350);
    r = await call(dw, 'editor:print', pdf);
    assert.equal(r.ok, true, r.error);
    assert.equal(r.value.opened, false);
    assert.equal(r.value.saved, true);
    assert.equal(readFileSync(join(docs, '인쇄본.pdf'), 'utf8'), '%PDF-1.4\n인쇄');
    fake.openPathResult = '';
    assert.notEqual(fake.opened.at(-1), file);
    assert.equal(existsSync(dirname(fake.opened.at(-1))), false, '열지 못한 인쇄용 사본은 남기지 않는다');
    rmSync(dirname(file), { recursive: true, force: true });
    try { rmdirSync(dirname(dirname(file))); } catch {} // 다른 사본이 있으면 둔다
  });

  await t.test('editor:state: 설정 get/set, 값마다 8KB, 이름 확인', async () => {
    let r = await call(dw, 'editor:state', 'set', 'de-settings.zoom', { zoom: 120, list: [1, 2] });
    assert.equal(r.ok, true, r.error);
    assert.deepEqual(stateStore.get('de-settings.zoom'), { zoom: 120, list: [1, 2] });
    r = await call(dw, 'editor:state', 'get', 'de-settings.zoom');
    assert.deepEqual(r.value, { zoom: 120, list: [1, 2] });
    assert.equal((await call(dw, 'editor:state', 'get', 'none')).value, null);
    r = await call(dw, 'editor:state', 'set', 'big', 'x'.repeat(9000));
    assert.equal(r.ok, false);
    assert.equal(r.code, 'TOO_BIG');
    for (const key of ['', 'a b', '../x', 'x'.repeat(200), 5]) {
      assert.equal((await call(dw, 'editor:state', 'get', key)).ok, false, String(key));
    }
    assert.equal((await call(dw, 'editor:state', 'delete', 'x')).ok, false);
  });

  await t.test('dirty → 제목 *·onDirtyChange, Ctrl+S → host에 저장 명령', async () => {
    const p = mgr.list().find((x) => x.endsWith('.docx'));
    fake.emit('editor:dirty', dw.webContents, true);
    assert.equal(title(dw), '* 메모 사본.docx - 문서 편집 (Office Kit)');
    assert.equal(mgr.isDirty(p), true);
    assert.deepEqual(dirtyChanges.at(-1), [p, true]);
    let prevented = false;
    dw.webContents.emit('before-input-event', { preventDefault: () => { prevented = true; } }, { type: 'keyDown', code: 'KeyS', control: true });
    assert.equal(prevented, true);
    assert.equal(fake.commands.at(-1), 'save');
    fake.emit('editor:dirty', dw.webContents, false);
    assert.equal(title(dw), '메모 사본.docx - 문서 편집 (Office Kit)');
  });

  await t.test('틀 이동: Office 묶음 주소만 (studio·바깥은 막음)', async () => {
    const info = mgr.serverInfo();
    const nav = (url, isMainFrame = false) => { let p = false; dw.webContents.emit('will-frame-navigate', { url, isMainFrame, preventDefault: () => { p = true; } }); return !p; };
    assert.equal(nav(`${info.officeOrigin}/office/${info.officeKey}/editor/web-apps/apps/documenteditor/main/index.html`), true);
    assert.equal(nav('about:blank'), true);
    assert.equal(nav(`${info.studioOrigin}/studio/index.html`), false);
    assert.equal(nav(`${info.officeOrigin}/office/x/index.html`), false);
    assert.equal(nav('https://example.com/'), false);
    assert.equal(nav(`${info.origin}/office-host/host.html`, true), false, '최상위 이동은 늘 막음');
    // 새 창: 내부 주소는 열지 않는다
    assert.deepEqual(dw.webContents.openHandler({ url: `${info.officeOrigin}/x` }), { action: 'deny' });
    await sleep(20);
    assert.deepEqual(fake.external, []);
  });

  await t.test('열기 전 거르기: 암호 문서·옛 형식·손상·너무 큼 → 한국어 오류, 창을 열지 않음', async () => {
    const n = h.tabs().length;
    const enc = join(docs, '암호.docx');
    const cfb = Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.alloc(500), Buffer.from('EncryptionInfo', 'utf16le'), Buffer.alloc(100)]);
    writeFileSync(enc, cfb);
    await assert.rejects(mgr.openEditor(enc), (e) => e.code === 'ENCRYPTED' && e.message === '암호가 걸린 문서는 직접 편집할 수 없습니다. 프로그램에서 여세요.');
    const enc2 = join(docs, '암호2.pptx');
    writeFileSync(enc2, Buffer.concat([cfb.subarray(0, 8), Buffer.alloc(64), Buffer.from('EncryptedPackage', 'utf16le')]));
    await assert.rejects(mgr.openEditor(enc2), { code: 'ENCRYPTED' });
    const legacy = join(docs, '옛날.xlsx');
    writeFileSync(legacy, Buffer.concat([cfb.subarray(0, 8), Buffer.alloc(64), Buffer.from('Workbook', 'utf16le')]));
    await assert.rejects(mgr.openEditor(legacy), (e) => e.code === 'OLD_FORMAT' && /프로그램에서 여세요/.test(e.message));
    const notzip = join(docs, '글.docx');
    writeFileSync(notzip, '그냥 글');
    await assert.rejects(mgr.openEditor(notzip), (e) => e.code === 'BAD_FORMAT' && /Word 문서\(\.docx\) 형식이 아닙니다/.test(e.message));
    const hwpxAsDocx = join(docs, '한글.docx');
    writeFileSync(hwpxAsDocx, readFileSync(hwpx));
    await assert.rejects(mgr.openEditor(hwpxAsDocx), (e) => e.code === 'BAD_FORMAT' && /Content_Types/.test(e.message));
    const xlsxAsDocx = join(docs, '표인데.docx');
    writeFileSync(xlsxAsDocx, readFileSync(xlsx));
    await assert.rejects(mgr.openEditor(xlsxAsDocx), (e) => e.code === 'BAD_FORMAT' && /word\/document\.xml/.test(e.message));
    const empty = join(docs, '빈.pptx');
    writeFileSync(empty, '');
    await assert.rejects(mgr.openEditor(empty), { code: 'BAD_FORMAT' });
    assert.equal(officeOpenProblem(docx.replace('메모', '없음')).code, 'NOT_FOUND');
    assert.equal(officeOpenProblem(pptx, { maxBytes: 10 }).code, 'TOO_BIG');
    assert.equal(officeOpenProblem(pptx), null);
    assert.equal(h.tabs().length, n, '창을 열지 않는다');
    await assert.rejects(mgr.openEditor(join(docs, '없음.docx')), { code: 'NOT_FOUND' });
    writeFileSync(join(docs, 'a.doc'), 'x');
    await assert.rejects(mgr.openEditor(join(docs, 'a.doc')), (e) => e.code === 'UNSUPPORTED' && /\.docx/.test(e.message));
  });

  await t.test('checkOoxmlBytes: 주 부분 이름이 달라도 _rels/.rels가 가리키면 맞음', async () => {
    const z = await JSZip.loadAsync(readFileSync(docx));
    const doc = await z.file('word/document.xml').async('string');
    z.remove('word/document.xml');
    z.file('word/document2.xml', doc);
    const rels = (await z.file('_rels/.rels').async('string')).replace(/word\/document\.xml/, 'word/document2.xml');
    z.file('_rels/.rels', rels);
    const b = new Uint8Array(await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
    assert.equal(checkOoxmlBytes(b, 'docx'), null);
    assert.match(checkOoxmlBytes(b, 'xlsx'), /xl\/workbook\.xml/);
    assert.equal(checkOoxmlBytes(new Uint8Array(readFileSync(xlsx)), 'xlsx'), null);
    assert.equal(checkOoxmlBytes(new Uint8Array(readFileSync(pptx)), 'pptx'), null);
    assert.match(checkOoxmlBytes(new Uint8Array([0x50, 0x4b, 3, 4, 0, 0]), 'docx'), /손상/);
  });

  await t.test('메모리 안내: Office 편집 창이 4개를 넘으면 notice', async () => {
    const extra = [];
    for (let i = 0; i < 3; i++) { const p = join(docs, `더${i}.docx`); await createBlankDocument(p); extra.push(p); }
    const counts = [];
    for (const p of extra) counts.push((await mgr.openEditor(p)).notice);
    // 지금 열린 Office 창: 메모 사본·표·발표 + 3
    assert.equal(counts[0], null);
    assert.match(counts[1], /문서 편집 탭이 5개 열려 있습니다/);
    assert.match(counts[2], /6개/);
  });

  await t.test('렌더러가 죽으면 안내 후 host를 다시 연다 (복구 사본 안내)', async () => {
    const d0 = fake.dialogs.length;
    dw.webContents.mainFrame.url = 'about:blank';
    dw.webContents.emit('render-process-gone', {}, { reason: 'crashed' });
    await until(() => fake.dialogs.length > d0);
    const d = fake.dialogs.at(-1);
    assert.equal(d.title, '문서 편집');
    assert.equal(d.message, '편집 창이 예기치 않게 멈췄습니다.');
    assert.match(d.detail, /자동 저장된 편집 내용이 있으면/);
    assert.ok(await until(() => /\/office-host\/host\.html$/.test(dw.webContents.mainFrame.url)));
  });

  await t.test('닫기: 고친 창은 묻고(저장 → host 저장 명령), 정상 닫기는 복구 사본을 지운다, 강제 닫기는 남긴다', async () => {
    // 저장 → host가 editor:save → 닫힘
    const pw = tab(2);
    fake.replies.set(pw.webContents.id, true);
    fake.dialogAnswers.push(0); // 저장
    const s0 = saved.length;
    fake.commandAnswer = async (wc, command) => {
      if (command !== 'save') return false;
      const r = await fake.invoke(wc, 'editor:save', new Uint8Array(readFileSync(pptx)), { reason: 'user' });
      return r.ok;
    };
    let d0 = fake.dialogs.length;
    void mgr.close(pathOf(pw));
    assert.ok(await until(() => pw.wc.isDestroyed()), '저장 뒤 닫힌다');
    assert.equal(fake.dialogs[d0].title, '슬라이드 편집');
    assert.deepEqual(fake.dialogs[d0].buttons, ['저장', '저장 안 함', '취소']);
    assert.equal(saved.length, s0 + 1);
    // 저장 안 함 → 닫히고 복구 사본도 지운다 (정상 닫기)
    const xw = tab(1);
    assert.equal((await call(xw, 'editor:save', new Uint8Array(readFileSync(xlsx)), { reason: 'auto' })).ok, true);
    const draft = draftPathFor(ud, xlsx);
    assert.equal(existsSync(draft), true);
    fake.replies.set(xw.webContents.id, true);
    fake.dialogAnswers.push(1); // 저장 안 함
    d0 = fake.dialogs.length;
    void mgr.close(pathOf(xw));
    assert.ok(await until(() => xw.wc.isDestroyed()));
    assert.equal(fake.dialogs[d0].title, '표 편집');
    assert.equal(existsSync(draft), false, '정상 닫기 → 복구 사본 지움');
    // 취소 → 그대로
    const ow = h.tabs().find((w) => !w.wc.isDestroyed() && /더0\.docx/.test(title(w)));
    const od = draftPathFor(ud, join(docs, '더0.docx'));
    assert.equal((await call(ow, 'editor:save', new Uint8Array(readFileSync(join(docs, '더0.docx'))), { reason: 'auto' })).ok, true);
    fake.replies.set(ow.webContents.id, true);
    fake.dialogAnswers.push(2); // 취소
    assert.equal(await mgr.closeAll(), false);
    assert.equal(ow.wc.isDestroyed(), false);
    // 강제 닫기(closeAll force)는 사본을 남긴다
    fake.commandAnswer = null;
    await mgr.closeAll({ force: true });
    assert.equal(ow.wc.isDestroyed(), true);
    assert.equal(existsSync(od), true, '강제로 닫으면 복구 사본을 남긴다');
    assert.deepEqual(mgr.list(), []);
  });
});

// 옛 형식에서 바꿔 연 문서(convertedFrom)를 '다른 이름으로 저장'한 뒤 사용자 폴더가 지워지지 않는다 (v0.1.13 버그 1·15)
test('바꿔 연 문서: 다른 이름으로 저장 뒤 사용자 폴더를 지우지 않는다', async (t) => {
  const base = mkdtempSync(join(tmpdir(), 'ok-office-conv-'));
  const ud = join(base, 'ud');
  const userDir = join(base, '사용자 문서');
  mkdirSync(userDir, { recursive: true });
  const dirs = makeBundles(join(base, 'vendor'));
  const original = join(userDir, '옛 문서.doc');
  put(original, 'old');
  const fake = makeFakeElectron({ version: '0.2.0-test' });
  const logs = [];
  let onSavedHook = null;
  const h = tabHarness(fake, () => mgr);
  const { pathOf } = h;
  const mgr = createEditorManager({
    app: fake.app, ...h.opts, ipcMain: fake.ipcMain, session: fake.session, dialog: fake.dialog,
    shell: fake.shell, nativeTheme: fake.nativeTheme, appRoot: base, userData: ud, dirs,
    onSaved: (p) => onSavedHook?.(p),
    fonts: { async ensureFonts() { return { allFontsJsPath: join(base, 'AllFonts.js'), thumbnailsDir: join(base, 'thumbs'), fontFileByIndex: () => null }; } },
    fixups: { async applyFixups(_ext, bytes) { return { bytes, applied: [] }; } },
    log: (...a) => logs.push(a.join(' ')),
    userName: '홍길동',
  });
  t.after(async () => {
    await mgr.closeAll({ force: true });
    fake.app.emit('will-quit');
    await mgr.dispose();
    rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  });
  const call = (w, channel, ...args) => fake.invoke(w.webContents, channel, ...args);
  let seq = 0;
  /** userData/converted/<id>/옛 문서.docx 를 만들어 바꿔 연 문서로 연다 → { w, temp, tempDir, bytes } */
  async function openConverted() {
    const tempDir = join(ud, 'converted', `시험-${++seq}`);
    mkdirSync(tempDir, { recursive: true });
    const temp = join(tempDir, '옛 문서.docx');
    await createBlankDocument(temp);
    await mgr.openEditor(temp, { convertedFrom: original });
    const w = h.tab(-1);
    return { w, temp, tempDir, bytes: new Uint8Array(readFileSync(temp)) };
  }

  await t.test('converted 문서를 다른 이름으로 저장하고 닫아도 저장한 폴더는 남는다', async () => {
    const { w, tempDir, bytes } = await openConverted();
    const target = join(userDir, 'a.docx');
    fake.saveDialogAnswers.push({ canceled: false, filePath: target });
    const r = await call(w, 'editor:save-as', bytes, 'docx');
    assert.equal(r.ok, true, r.error);
    void mgr.close(pathOf(w));
    assert.ok(await until(() => w.wc.isDestroyed()));
    assert.equal(existsSync(target), true, '저장한 파일은 남는다');
    assert.equal(existsSync(userDir), true, '사용자 폴더는 남는다');
    assert.equal(existsSync(original), true, '원본도 그대로');
    assert.equal(existsSync(tempDir), false, '임시 사본 폴더는 지운다');
  });

  await t.test('converted 문서를 다른 이름으로 저장한 뒤 Ctrl+S도 사용자 폴더를 지우지 않는다', async () => {
    const { w, tempDir, bytes } = await openConverted();
    const myDir = join(base, '사용자 문서 2'); // 시험마다 따로 (앞 시험이 실패해도 영향 없게)
    mkdirSync(myDir, { recursive: true });
    const target = join(myDir, 'b.docx');
    fake.saveDialogAnswers.push({ canceled: false, filePath: target });
    assert.equal((await call(w, 'editor:save-as', bytes, 'docx')).ok, true);
    // 예전에는 Ctrl+S가 바꿔 연 문서의 첫 저장으로 다시 묻고, 저장 뒤 '임시' 폴더(=사용자 폴더)를 지웠다
    const d0 = fake.saveDialogs.length;
    fake.saveDialogAnswers.push({ canceled: false, filePath: join(myDir, 'c.docx') });
    const r = await call(w, 'editor:save', bytes, { reason: 'user' });
    assert.equal(r.ok, true, r.error);
    assert.equal(fake.saveDialogs.length, d0, '같은 파일에 바로 저장 (다시 묻지 않는다)');
    fake.saveDialogAnswers.length = 0;
    assert.equal(existsSync(target), true);
    assert.equal(existsSync(myDir), true);
    assert.equal(existsSync(tempDir), false);
    void mgr.close(pathOf(w));
    assert.ok(await until(() => w.wc.isDestroyed()));
    assert.equal(existsSync(target), true);
    assert.equal(existsSync(original), true);
  });

  await t.test('다른 이름으로 저장 직후 다시 읽기가 EBUSY여도 저장 성공으로 돌려준다', async () => {
    const { w, bytes } = await openConverted();
    const myDir = join(base, '사용자 문서 3');
    mkdirSync(myDir, { recursive: true });
    const target = join(myDir, 'd.docx');
    const aside = `${target}.잠김`;
    // 저장 직후 다른 프로그램(백신·동기화)이 파일을 잡은 흉내: 잠깐 치워 두어 다시 읽기가 실패하게 한다
    onSavedHook = (p) => { if (p === target) renameSync(target, aside); };
    fake.saveDialogAnswers.push({ canceled: false, filePath: target });
    const r = await call(w, 'editor:save-as', bytes, 'docx');
    onSavedHook = null;
    if (existsSync(aside)) renameSync(aside, target);
    assert.equal(r.ok, true, r.error);
    assert.equal(mgr.isOpen(target), true, '창은 새 파일을 편집한다');
    assert.deepEqual(mgr.list().filter((p) => p === target), [target]);
    // 감시가 켜져 있다: 처음 본 내용은 기준으로만 삼고, 그다음 바깥 변경은 알린다
    const sent = () => w.webContents.sent.filter((s) => s.channel === 'editor:external-change').length;
    const s0 = sent();
    assert.equal(mgr.notifyExternalChange(target), false, '모르는 상태 → 기준만 잡는다');
    writeFileSync(target, await withPart(bytes, 'changed.txt', '바깥'));
    assert.equal(mgr.notifyExternalChange(target), true, '다음 바깥 변경은 알린다');
    assert.equal(sent(), s0 + 1);
    assert.equal(existsSync(myDir), true);
  });

  await t.test('임시 경로가 userData/converted 밖인 바꿔 연 문서는 닫아도 그 폴더를 지우지 않고 기록만 남긴다', async () => {
    const outside = join(base, '밖 폴더');
    mkdirSync(outside, { recursive: true });
    const temp = join(outside, '옛 문서.docx');
    await createBlankDocument(temp);
    const keep = join(outside, '사용자 파일.txt');
    put(keep, '지우면 안 됨');
    await mgr.openEditor(temp, { convertedFrom: original });
    const w = h.tab(-1);
    const l0 = logs.length;
    void mgr.close(pathOf(w));
    assert.ok(await until(() => w.wc.isDestroyed()));
    assert.equal(existsSync(temp), true, '임시 사본이라던 파일이 지워졌다');
    assert.equal(existsSync(keep), true, '같은 폴더의 다른 파일이 지워졌다');
    assert.ok(logs.slice(l0).some((l) => l.includes('지우지 않았습니다')), logs.slice(l0).join('\n'));
  });

  // v0.1.13 버그 9: 바꿀 때마다 임시 경로가 달라 자동 저장 사본을 다시 찾지 못했다
  await t.test('바꿔 연 문서의 자동 저장 사본은 원본 경로로 찾는다', async () => {
    const first = await openConverted();
    const draftBytes = await withPart(first.bytes, 'draft.txt', '자동 저장');
    const r = await call(first.w, 'editor:save', draftBytes, { reason: 'auto' });
    assert.equal(r.ok, true, r.error);
    // 앱이 죽은 뒤 같은 옛 문서를 다시 바꿔 연 것처럼 (임시 경로가 다르다)
    first.w.wc.close(); // 앱이 죽은 것처럼
    const old = new Date(Date.now() - 60_000);
    utimesSync(original, old, old);
    const again = await openConverted();
    assert.notEqual(again.temp, first.temp);
    const g = await call(again.w, 'editor:get-document');
    assert.equal(g.ok, true, g.error);
    assert.equal(g.value.draft?.size, draftBytes.length, '첫 번째 사본의 복구 안내');
    const rd = await call(again.w, 'editor:draft', 'read');
    assert.equal(rd.ok, true, rd.error);
    assert.equal(sha(rd.value.bytes), sha(draftBytes));
    // 사본 이름: 원본 경로의 sha1 + 지금 편집하는 형식의 확장자 (시작 정리의 이름 규칙에 맞게)
    const file = draftPathFor(ud, original, 'docx');
    assert.equal(file, join(ud, OFFICE_DRAFTS_DIR, `${sha(process.platform === 'win32' ? original.toLowerCase() : original)}.docx`));
    assert.equal(draftFilesFor(ud, original, 'docx').length, 1);
    assert.equal(mgr.draftPath(again.temp), file, '열린 바꿔 연 문서의 사본 경로도 원본 기준');
    // 복구한 뒤 새 형식으로 저장 → 원본 기준 사본은 지운다
    const target = join(userDir, '복구됨.docx');
    fake.saveDialogAnswers.push({ canceled: false, filePath: target });
    const s = await call(again.w, 'editor:save', draftBytes, { reason: 'user' });
    assert.equal(s.ok, true, s.error);
    assert.equal(existsSync(target), true);
    assert.deepEqual(draftFilesFor(ud, original, 'docx'), [], '저장했으니 원본 기준 사본은 지운다');
    assert.equal(existsSync(again.tempDir), false);
    void mgr.close(pathOf(again.w));
    assert.ok(await until(() => again.w.wc.isDestroyed()));
    assert.equal(existsSync(original), true);
  });
});

test('끝내기 중 저장 확인에서 취소하면 onQuitCanceled가 한 번 불린다', async () => {
  const base = mkdtempSync(join(tmpdir(), 'ok-office-quit-'));
  const dirs = makeBundles(join(base, 'vendor'));
  const doc = join(base, '메모.docx');
  await createBlankDocument(doc);
  const fake = makeFakeElectron({ version: '0.2.0-test' });
  let canceled = 0;
  const h = tabHarness(fake, () => mgr);
  const mgr = createEditorManager({
    app: fake.app, ...h.opts, ipcMain: fake.ipcMain, session: fake.session, dialog: fake.dialog,
    shell: fake.shell, appRoot: base, userData: join(base, 'ud'), dirs, log: () => {},
    fonts: { ensureFonts: async () => { throw new Error('글꼴 실패 흉내'); } },
    onQuitCanceled: () => { canceled++; },
  });
  try {
    await mgr.openEditor(doc);
    const w = h.tab(0);
    fake.replies.set(w.webContents.id, true); // 바뀐 내용이 있다
    fake.dialogAnswers.push(2); // 저장 확인에서 취소
    fake.app.emit('before-quit');
    void mgr.closeMany([doc]);
    await sleep(100);
    assert.equal(canceled, 1);
    assert.equal(w.wc.isDestroyed(), false, '취소하면 창이 남는다');
    // 끝내는 중이 아닐 때의 취소는 알리지 않는다
    fake.dialogAnswers.push(2);
    void mgr.closeMany([doc]);
    await sleep(100);
    assert.equal(canceled, 1);
  } finally {
    fake.replies.clear();
    await mgr.closeAll({ force: true });
    fake.app.emit('will-quit');
    await mgr.dispose();
    rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  }
});

test('시작 정리가 converted 폴더를 비운다', () => {
  const base = mkdtempSync(join(tmpdir(), 'ok-office-conv-clean-'));
  try {
    const ud = join(base, 'ud');
    const root = join(ud, 'converted');
    put(join(root, '1-aaaa', '옛 문서.docx'), 'x');
    put(join(root, '2-bbbb', '표.xlsx'), 'x');
    put(join(root, '남은 파일.tmp'), 'x');
    const keep = join(ud, OFFICE_DRAFTS_DIR, 'a.docx');
    put(keep, 'x');
    assert.equal(cleanConvertedCopies(ud), 3);
    assert.equal(existsSync(root), true, '폴더 자체는 남겨도 된다');
    assert.deepEqual(readdirSync(root), []);
    assert.equal(existsSync(keep), true, 'converted 밖은 건드리지 않는다');
    assert.equal(cleanConvertedCopies(join(base, '없는 폴더')), 0, '폴더가 없으면 0');
    assert.equal(cleanConvertedCopies(null), 0);
  } finally {
    rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  }
});

// 편집 문서는 탭 창(BaseWindow)에 붙는 WebContentsView다 (D3·D12·D13). 뷰와 그 정리는 editor-window가 맡는다
test('편집 탭 뷰: 탭 창에 붙는 WebContentsView (가짜 electron)', async (t) => {
  const base = mkdtempSync(join(tmpdir(), 'ok-office-tab-'));
  const dirs = makeBundles(join(base, 'vendor'));
  const docs = join(base, '문서');
  mkdirSync(docs, { recursive: true });
  const doc = join(docs, '메모.docx');
  const doc2 = join(docs, '표.xlsx');
  for (const p of [doc, doc2]) await createBlankDocument(p);
  const fake = makeFakeElectron({ version: '0.2.0-test' });
  const h = tabHarness(fake, () => mgr);
  const { tab, closed } = h;
  const commands = []; const panels = [];
  const mgr = createEditorManager({
    app: fake.app, ...h.opts, ipcMain: fake.ipcMain, session: fake.session, dialog: fake.dialog,
    shell: fake.shell, appRoot: base, userData: join(base, 'ud'), dirs, log: () => {},
    fonts: { ensureFonts: async () => { throw new Error('글꼴 실패 흉내'); } },
    onTabCommand: (p, cmd) => commands.push([p, cmd]),
    onPanelRequest: (p) => panels.push(p),
  });
  t.after(async () => {
    fake.replies.clear();
    await mgr.closeAll({ force: true });
    fake.app.emit('will-quit');
    await mgr.dispose();
    rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  });
  const key = (wc, code, mods = {}) => fake.keyDown(wc, { type: 'keyDown', code, control: true, ...mods });

  await t.test('열면 탭 창에 content로 붙고 보인다, 공개 면 viewOf·entryOfWc·focus', async () => {
    await mgr.openEditor(doc);
    const { view, wc, host } = tab(0);
    assert.ok(host, 'hostFor가 준 탭 창에 붙는다');
    assert.ok(host.win.contentView.children.includes(view));
    assert.equal(view.getVisible(), true, 'focusTab으로 보인다');
    assert.equal(mgr.viewOf(doc), view);
    assert.equal(mgr.viewOf(join(docs, '없음.docx')), null);
    assert.deepEqual(mgr.entryOfWc(wc.id), { path: doc, kind: 'office' });
    assert.equal(mgr.entryOfWc(9999), null);
    assert.equal(mgr.focus(doc), true);
    assert.equal(mgr.focus(join(docs, '없음.docx')), false);
    assert.equal(h.titles.get(doc), '메모.docx - 문서 편집 (Office Kit)', '제목은 onTabChange로');
    assert.equal(host.win.getTitle(), 'Office Kit', '창 제목은 main이 정한다');
  });

  await t.test('편집 뷰는 숨겨도 멈추지 않는다 (D13)', async () => {
    assert.equal(tab(0).view.opts.webPreferences.backgroundThrottling, false);
    assert.equal(tab(0).view.opts.webPreferences.sandbox, true);
  });

  await t.test("편집기 'AI · 도구' 단추 → onPanelRequest(path)", async () => {
    fake.emit('editor:panel', tab(0).wc);
    assert.deepEqual(panels, [doc]);
  });

  await t.test('저장 안 함 표시는 onTabChange dirty로', async () => {
    const seen = [];
    const wc = tab(0).wc;
    fake.emit('editor:dirty', wc, true);
    seen.push(h.titles.get(doc));
    fake.emit('editor:dirty', wc, false);
    seen.push(h.titles.get(doc));
    assert.deepEqual(seen, ['* 메모.docx - 문서 편집 (Office Kit)', '메모.docx - 문서 편집 (Office Kit)']);
  });

  await t.test('탭 명령: Ctrl+Tab·Ctrl+N은 onTabCommand로, Ctrl+Shift+W는 아님', async () => {
    const wc = tab(0).wc;
    assert.equal(key(wc, 'Tab').prevented, true);
    assert.equal(key(wc, 'Tab', { shift: true }).prevented, true);
    assert.equal(key(wc, 'Digit1').prevented, false, 'Ctrl+1~9 passes through to the editor');
    assert.equal(key(wc, 'Digit9').prevented, false);
    assert.equal(key(wc, 'KeyN').prevented, true);
    assert.equal(key(wc, 'KeyT').prevented, true);
    assert.deepEqual(commands, [
      [doc, { cmd: 'next' }], [doc, { cmd: 'prev' }], [doc, { cmd: 'new-window' }], [doc, { cmd: 'home' }],
    ]);
    assert.equal(key(wc, 'KeyW', { shift: true }).prevented, false);
    assert.equal(commands.length, 4);
    assert.equal(wc.isDestroyed(), false);
  });

  await t.test('대화상자 부모는 탭 창(BaseWindow)', async () => {
    const { wc, host } = tab(0);
    fake.replies.set(wc.id, true); // 바뀐 내용이 있다
    fake.dialogAnswers.push(2); // 취소
    assert.equal(await mgr.close(doc), false);
    assert.equal(fake.dialogs.at(-1).parent, host.win);
    assert.equal(wc.isDestroyed(), false, '취소하면 탭이 남는다');
    fake.dialogAnswers.push(2);
    assert.equal(await mgr.closeMany([doc]), false);
    assert.equal(fake.dialogs.at(-1).parent, host.win);
    fake.replies.delete(wc.id);
  });

  await t.test('Ctrl+W: main의 탭 닫기로 넘기고(AI 작업 중 확인 D17), main이 닫으면 그 탭만 닫힌다 (저장 확인 그대로, 창은 남음) — 의도한 변경', async () => {
    const { wc, view, host } = tab(0);
    const n = commands.length;
    assert.equal(key(wc, 'KeyW').prevented, true);
    assert.deepEqual(commands.slice(n), [[doc, { cmd: 'close' }]], '닫기는 onTabCommand로');
    assert.equal(wc.isDestroyed(), false, '편집 창이 혼자 닫지 않는다');
    // main의 탭 닫기(closeTab → editors.close)
    assert.equal(await mgr.close(doc), true);
    assert.ok(await until(() => wc.isDestroyed()), '깨끗하면 묻지 않고 닫힌다');
    assert.equal(host.win.isDestroyed(), false, '탭 창은 main이 닫는다');
    assert.equal(host.win.contentView.children.includes(view), false, '탭 창에서 뗀다');
    assert.deepEqual(closed, [doc], 'onTabChange closed');
    assert.equal(mgr.isOpen(doc), false);
  });

  await t.test('정리는 wc destroyed에서: 닫은 뒤 같은 문서를 다시 열 수 있다', async () => {
    const r = await mgr.openEditor(doc);
    assert.equal(r.reused, false);
    const { wc } = tab(-1);
    assert.equal(mgr.isOpen(doc), true);
    assert.equal(await mgr.close(doc), true);
    assert.equal(wc.isDestroyed(), true);
    assert.equal(mgr.isOpen(doc), false);
    assert.deepEqual(mgr.list(), []);
    assert.equal(mgr.viewOf(doc), null);
    assert.equal(mgr.entryOfWc(wc.id), null);
    assert.equal(await mgr.close(doc), null, '열려 있지 않으면 null');
    // 뷰가 밖에서 없어져도(화면 프로세스 정리 등) 같은 곳에서 정리한다
    await mgr.openEditor(doc);
    tab(-1).wc.close();
    assert.equal(mgr.isOpen(doc), false);
    assert.equal((await mgr.openEditor(doc)).reused, false);
  });

  await t.test('closeAll = closeMany(list()), force는 묻지 않고 wc.close', async () => {
    await mgr.openEditor(doc2);
    assert.deepEqual(mgr.list().length, 2);
    const wcs = mgr.list().map((p) => mgr.viewOf(p).webContents);
    fake.replies.set(wcs[0].id, true);
    fake.dialogAnswers.push(2);
    assert.equal(await mgr.closeAll(), false);
    assert.equal(mgr.list().length, 2);
    assert.equal(await mgr.closeAll({ force: true }), true);
    assert.ok(wcs.every((w) => w.isDestroyed()));
    assert.deepEqual(mgr.list(), []);
  });
});
