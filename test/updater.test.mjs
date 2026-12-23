// 새 버전 확인·내려받기·설치 실행 (src/app/updater.mjs): 가짜 fetch·spawn으로 (진짜 인터넷·설치 파일은 쓰지 않는다)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createUpdater, newerThan, plainNotes, RELEASE_API, runInstaller } from '../src/app/updater.mjs';
import { createSettings } from '../src/app/store.mjs';

const DAY = 24 * 60 * 60 * 1000;
const SETUP = Buffer.from('가짜 설치 파일 '.repeat(5000));
const sha = (b) => createHash('sha256').update(b).digest('hex');

/** GitHub의 releases/latest 답 흉내 */
function releaseJson(v = '0.3.1', { name = `OfficeKit-Setup-${v}.exe`, body = SETUP, asset = {}, ...over } = {}) {
  return {
    tag_name: `v${v}`, draft: false, prerelease: false, body: '바뀐 내용', assets: [
      { name: 'office-editor-source-0.3.1.zip', size: 3, digest: `sha256:${sha(Buffer.from('zip'))}`, browser_download_url: `https://github.com/toxh13/office-kit/releases/download/v${v}/office-editor-source-0.3.1.zip` },
      { name, size: body.length, digest: `sha256:${sha(body)}`, browser_download_url: `https://github.com/toxh13/office-kit/releases/download/v${v}/${name}`, ...asset },
    ], ...over,
  };
}

const CDN = 'https://release-assets.githubusercontent.com/github-production-release-asset/1?sig=x';
/** 가짜 fetch: API는 json, 설치 파일 주소는 CDN으로 넘기고 CDN은 file을 준다. calls에 주소·옵션을 적는다 */
function fakeFetch({ json = releaseJson(), file = () => new Response(SETUP), location = CDN } = {}) {
  const calls = [];
  const fn = async (url, opts = {}) => {
    calls.push({ url: String(url), opts });
    opts.signal?.throwIfAborted();
    if (String(url) === RELEASE_API) return typeof json === 'function' ? json() : new Response(JSON.stringify(json));
    if (String(url).startsWith('https://github.com/')) return new Response(null, { status: 302, headers: { location } });
    return file(opts);
  };
  fn.calls = calls;
  return fn;
}

function tempDir(t) {
  const base = mkdtempSync(join(tmpdir(), 'ok-updater-'));
  t.after(() => rmSync(base, { recursive: true, force: true, maxRetries: 5, retryDelay: 50 }));
  return join(base, 'updates');
}
const files = (dir) => (existsSync(dir) ? readdirSync(dir) : []);
const make = (dir, fetch, over = {}) => createUpdater({ version: '0.3.0', dir, fetch, now: () => 5 * DAY, ...over });

test('newerThan: 숫자로 견준다, x.y.z가 아니면 false', () => {
  assert.equal(newerThan('0.10.0', '0.9.9'), true);
  assert.equal(newerThan('0.9.9', '0.10.0'), false);
  assert.equal(newerThan('1.0.0', '0.99.99'), true);
  assert.equal(newerThan('0.3.0', '0.3.0'), false);
  for (const bad of ['v0.4.0', '0.4', '0.4.0-beta', '0.4.0.1', '', null, undefined, '0.4.0 ', 'a.b.c']) assert.equal(newerThan(bad, '0.3.0'), false, String(bad));
  assert.equal(newerThan('0.4.0', '0.0.0-test'), false);
});

test('check: 새 버전 정보, 버전·사용자 정보는 보내지 않는다', async (t) => {
  const fetch = fakeFetch({ json: releaseJson('0.3.1', { body: SETUP }) });
  const r = await make(tempDir(t), fetch).check();
  assert.deepEqual(r, {
    version: '0.3.1', notes: '바뀐 내용',
    asset: { name: 'OfficeKit-Setup-0.3.1.exe', size: SETUP.length, sha256: sha(SETUP), url: 'https://github.com/toxh13/office-kit/releases/download/v0.3.1/OfficeKit-Setup-0.3.1.exe' },
  });
  assert.equal(fetch.calls.length, 1);
  assert.equal(fetch.calls[0].url, 'https://api.github.com/repos/toxh13/office-kit/releases/latest');
  assert.equal(fetch.calls[0].opts.headers['user-agent'], 'office-kit-update-check');
  assert.doesNotMatch(JSON.stringify(fetch.calls[0].opts), /0\.3\.0/, '지금 버전을 보내지 않는다');
  assert.equal(fetch.calls[0].opts.redirect, 'error', '확인은 그 주소에서만');
});

test('check: 초안·시험판·같거나 낮은 버전은 null (설치 파일 정보가 틀려도)', async (t) => {
  const dir = tempDir(t);
  for (const json of [releaseJson('0.4.0', { draft: true }), releaseJson('0.4.0', { prerelease: true }), releaseJson('0.3.0'), releaseJson('0.2.9', { assets: [] }),
    releaseJson('0.4.0', { tag_name: 'v0.4.0-beta.1' }), releaseJson('0.4.0', { tag_name: 'nightly' })]) {
    assert.equal(await make(dir, fakeFetch({ json })).check(), null, json.tag_name);
  }
});

test('check: 설치 파일이 없거나, sha256 digest가 없거나, 다른 곳의 주소면 BAD_RELEASE', async (t) => {
  const dir = tempDir(t);
  const cases = {
    '설치 파일 없음': releaseJson('0.3.1', { assets: [] }),
    'assets 없음': releaseJson('0.3.1', { assets: null }),
    '다른 이름': releaseJson('0.3.1', { name: 'OfficeKit-Setup-0.3.2.exe' }),
    'digest 없음': releaseJson('0.3.1', { asset: { digest: null } }),
    'sha256이 아님': releaseJson('0.3.1', { asset: { digest: 'sha512:' + 'a'.repeat(128) } }),
    '짧은 digest': releaseJson('0.3.1', { asset: { digest: 'sha256:abcd' } }),
    '크기 0': releaseJson('0.3.1', { asset: { size: 0 } }),
    '크기가 글자': releaseJson('0.3.1', { asset: { size: '10' } }),
    '너무 큼': releaseJson('0.3.1', { asset: { size: 5 * 1024 ** 3 } }),
    'http': releaseJson('0.3.1', { asset: { browser_download_url: 'http://github.com/toxh13/office-kit/releases/download/v0.3.1/OfficeKit-Setup-0.3.1.exe' } }),
    '다른 저장소': releaseJson('0.3.1', { asset: { browser_download_url: 'https://github.com/evil/office-kit/releases/download/v0.3.1/OfficeKit-Setup-0.3.1.exe' } }),
    '앞만 같은 주소': releaseJson('0.3.1', { asset: { browser_download_url: 'https://github.com/toxh13/office-kit/releases/download/../../../../evil/x/OfficeKit-Setup-0.3.1.exe' } }),
    '다른 호스트': releaseJson('0.3.1', { asset: { browser_download_url: 'https://github.com.evil.com/toxh13/office-kit/releases/download/v0.3.1/OfficeKit-Setup-0.3.1.exe' } }),
  };
  for (const [name, json] of Object.entries(cases)) await assert.rejects(make(dir, fakeFetch({ json })).check(), { code: 'BAD_RELEASE' }, name);
});

test('check: 인터넷이 안 되거나 답이 이상하면 CHECK_FAILED (한국어 안내)', async (t) => {
  const dir = tempDir(t);
  for (const json of [() => { throw new TypeError('fetch failed'); }, () => new Response('{}', { status: 403 }), () => new Response('<html>'), () => new Response('null'), () => new Response('x'.repeat(3 * 1024 * 1024))]) {
    await assert.rejects(make(dir, fakeFetch({ json })).check(), (e) => e.code === 'CHECK_FAILED' && /확인하지 못했어요/.test(e.message));
  }
});

test('바뀐 내용은 길이를 자른 보통 글로 (HTML·링크·꾸밈 없이)', () => {
  const s = plainNotes('## 0.3.1\r\n\r\n- **새 버전** 알림 ([설명](https://example.com/a))\r\n<script>alert(1)</script><img src=x onerror=y>\r\n<!-- 숨은 글 -->\n\n\n\n* `코드`\u202e끝');
  assert.equal(s, '0.3.1\n\n· 새 버전 알림 (설명)\nalert(1)\n\n· 코드끝');
  assert.ok(plainNotes('가'.repeat(100_000)).length <= 4001);
  assert.equal(plainNotes(null), '');
  assert.equal(plainNotes({ a: 1 }), '');
});

test('download: GitHub의 다른 주소로 넘어가 받고, 크기·해시가 맞으면 이름을 바꾼다', async (t) => {
  const dir = tempDir(t);
  const fetch = fakeFetch();
  const up = make(dir, fetch);
  const seen = [];
  const r = await up.check();
  const file = await up.download(r, { onProgress: (p) => seen.push(p) });
  assert.equal(file, join(dir, 'OfficeKit-Setup-0.3.1.exe'));
  assert.deepEqual(readFileSync(file), SETUP);
  assert.deepEqual(files(dir), ['OfficeKit-Setup-0.3.1.exe'], '.part가 남지 않는다');
  assert.deepEqual(seen.at(-1), { received: SETUP.length, total: SETUP.length });
  assert.deepEqual(fetch.calls.map((c) => c.url), [RELEASE_API, r.asset.url, CDN]);
  for (const c of fetch.calls.slice(1)) assert.equal(c.opts.redirect, 'manual');
  // 이미 받은 온전한 파일은 다시 받지 않는다
  assert.equal(await up.download(r), file);
  assert.equal(fetch.calls.length, 3);
  // 받은 뒤 바뀐 파일은 버리고 다시 받는다
  writeFileSync(file, 'x');
  assert.equal(await up.download(r), file);
  assert.deepEqual(readFileSync(file), SETUP);
});

test('download: 크기나 해시가 다르거나 도중에 끊기면 BAD_FILE, 파일은 남지 않는다', async (t) => {
  const dir = tempDir(t);
  const wrong = Buffer.from(SETUP); wrong[10] ^= 1;
  for (const [name, body] of Object.entries({ '해시 다름': wrong, '짧음(끊김)': SETUP.subarray(0, 100), '김': Buffer.concat([SETUP, Buffer.from('x')]), '빈 파일': Buffer.alloc(0) })) {
    const up = make(dir, fakeFetch({ file: () => new Response(body) }));
    await assert.rejects(up.download(await up.check()), { code: 'BAD_FILE' }, name);
    assert.deepEqual(files(dir), [], name);
  }
});

test('download: https의 GitHub 주소가 아닌 곳으로는 넘어가지 않는다', async (t) => {
  const dir = tempDir(t);
  for (const location of ['http://release-assets.githubusercontent.com/a', 'https://evil.com/a', 'https://githubusercontent.com.evil.com/a', 'https://evilgithubusercontent.com/a', 'https://u:p@github.com/a', 'https://github.com:8443/a', 'file:///c:/a']) {
    const fetch = fakeFetch({ location });
    const up = make(dir, fetch);
    await assert.rejects(up.download(await up.check()), { code: 'DOWNLOAD_FAILED' }, location);
    assert.equal(fetch.calls.length, 2, location);
    assert.deepEqual(files(dir), []);
  }
  // 끝없이 넘기기
  const fetch = fakeFetch({ location: 'https://github.com/loop' });
  const up = make(dir, fetch);
  await assert.rejects(up.download(await up.check()), { code: 'DOWNLOAD_FAILED' });
  assert.ok(fetch.calls.length < 10);
});

test('download: 취소하면 CANCELED, 연결이 끊기면 DOWNLOAD_FAILED, 둘 다 파일이 남지 않는다', async (t) => {
  const dir = tempDir(t);
  const stall = () => new Response(new ReadableStream({ start(c) { c.enqueue(SETUP.subarray(0, 1000)); } }));
  const ac = new AbortController();
  const up = make(dir, fakeFetch({ file: stall }));
  const p = up.download(await up.check(), { signal: ac.signal, onProgress: () => ac.abort() });
  await assert.rejects(p, { code: 'CANCELED' });
  assert.deepEqual(files(dir), []);
  // 시작하기 전에 취소
  await assert.rejects(up.download(await up.check(), { signal: AbortSignal.abort() }), { code: 'CANCELED' });
  const cut = () => { let n = 0; return new Response(new ReadableStream({ pull(c) { if (n++) c.error(new TypeError('terminated')); else c.enqueue(SETUP.subarray(0, 1000)); } })); };
  const up2 = make(dir, fakeFetch({ file: cut }));
  await assert.rejects(up2.download(await up2.check()), (e) => e.code === 'DOWNLOAD_FAILED' && /내려받지 못했어요/.test(e.message));
  const up3 = make(dir, fakeFetch({ file: () => new Response('no', { status: 500 }) }));
  await assert.rejects(up3.download(await up3.check()), { code: 'DOWNLOAD_FAILED' });
  assert.deepEqual(files(dir), []);
});

test('download: 다 받아 이름을 바꾸는 사이에 취소해도 CANCELED, 파일이 남지 않는다', async (t) => {
  const dir = tempDir(t);
  const up = make(dir, fakeFetch());
  const r = await up.check();
  const ac = new AbortController();
  // 해시를 견주는 때 = 흘려 쓰기가 끝나고 이름을 바꾸기 직전
  const asset = { ...r.asset, get sha256() { ac.abort(); return r.asset.sha256; } };
  await assert.rejects(up.download({ ...r, asset }, { signal: ac.signal }), { code: 'CANCELED' });
  assert.deepEqual(files(dir), []);
});

test('recheck: 실행 직전에 다시 확인하고, 다르거나 없으면 지우고 BAD_FILE', async (t) => {
  const dir = tempDir(t);
  const up = make(dir, fakeFetch());
  const r = await up.check();
  const file = await up.download(r);
  await up.recheck(r, file);
  const bad = Buffer.from(SETUP); bad[0] ^= 1;
  writeFileSync(file, bad);
  await assert.rejects(up.recheck(r, file), { code: 'BAD_FILE' });
  assert.equal(existsSync(file), false);
  await assert.rejects(up.recheck(r, file), { code: 'BAD_FILE' }, '없는 파일');
});

test('clean: 받은 설치 파일을 지운다 (폴더가 없어도 조용히)', (t) => {
  const dir = tempDir(t);
  const up = make(dir, fakeFetch());
  up.clean();
  mkdirSync(dir, { recursive: true });
  writeFileSync(join(dir, 'OfficeKit-Setup-0.3.0.exe'), 'x');
  writeFileSync(join(dir, 'OfficeKit-Setup-0.3.1.exe.part'), 'x');
  up.clean();
  assert.deepEqual(files(dir), []);
});

test('due: 저절로 확인은 켜져 있고 24시간이 지났을 때만 (시계가 뒤로 갔으면 확인)', (t) => {
  const up = make(tempDir(t), fakeFetch());
  assert.equal(up.due({ auto: true, lastCheck: 0, skip: '' }), true);
  assert.equal(up.due({ auto: true, lastCheck: 4 * DAY, skip: '' }), true);
  assert.equal(up.due({ auto: true, lastCheck: 4 * DAY + 1, skip: '' }), false);
  assert.equal(up.due({ auto: true, lastCheck: 9 * DAY, skip: '' }), true);
  assert.equal(up.due({ auto: false, lastCheck: 0, skip: '' }), false);
});

test('due: 찾아 둔 새 버전이 있으면 24시간 안이어도 (건너뛴 버전·이제 새것이 아닌 버전·끔은 아니다)', (t) => {
  const up = make(tempDir(t), fakeFetch());
  const at = { auto: true, lastCheck: 5 * DAY, skip: '' };
  assert.equal(up.due({ ...at, found: '0.3.1' }), true);
  assert.equal(up.due({ ...at, found: '0.3.2', skip: '0.3.1' }), true);
  assert.equal(up.due({ ...at, found: '0.3.1', skip: '0.3.1' }), false);
  for (const found of ['0.3.0', '0.2.9', '', undefined, 'x']) assert.equal(up.due({ ...at, found }), false, String(found));
  assert.equal(up.due({ ...at, auto: false, found: '0.3.1' }), false);
});

test('runInstaller: 조용히 설치하고 다시 켜기 인수로, 앱과 떨어뜨려 띄운다. 못 띄우면 던진다', async () => {
  const calls = [];
  const spawn = (how) => (...args) => {
    calls.push(args);
    if (how === 'throw') throw new Error('spawn UNKNOWN');
    const child = Object.assign(new EventEmitter(), { unref() { child.unrefed = true; } });
    calls.child = child;
    setImmediate(() => (how === 'error' ? child.emit('error', new Error('spawn EACCES')) : child.emit('spawn')));
    return child;
  };
  await runInstaller('C:\\u\\OfficeKit-Setup-0.3.1.exe', { spawn: spawn('ok') });
  const [file, args, opts] = calls[0];
  assert.equal(file, 'C:\\u\\OfficeKit-Setup-0.3.1.exe');
  assert.deepEqual(args, ['--updated', '/S', '--force-run']);
  assert.equal(opts.detached, true);
  assert.equal(opts.stdio, 'ignore');
  assert.ok(!opts.shell);
  assert.ok(opts.cwd, '작업 폴더가 설치 폴더면 그 폴더를 바꾸지 못한다');
  assert.equal(calls.child.unrefed, true);
  await assert.rejects(runInstaller('x', { spawn: spawn('error') }), /EACCES/);
  await assert.rejects(runInstaller('x', { spawn: spawn('throw') }), /UNKNOWN/);
});

test('설정 update: 기본값, 잘못된 값은 기본으로, 모양이 맞으면 그대로', (t) => {
  const dir = tempDir(t);
  mkdirSync(dir, { recursive: true });
  const file = join(dir, 'settings.json');
  const read = (update) => { writeFileSync(file, JSON.stringify(update === undefined ? {} : { update })); return createSettings(dir).get('update'); };
  const base = { auto: true, lastCheck: 0, skip: '', found: '' };
  assert.deepEqual(read(undefined), base);
  for (const bad of [null, 'x', [], { auto: 'false', lastCheck: 'x', skip: 3 }, { lastCheck: -1, skip: '<b>', found: 'v0.3.1' }, { found: 31 }, { found: '0.3.1-beta' }]) assert.deepEqual(read(bad), base, JSON.stringify(bad));
  assert.deepEqual(read({ auto: false, lastCheck: 123, skip: '0.3.1', found: '0.3.2', other: 1 }), { auto: false, lastCheck: 123, skip: '0.3.1', found: '0.3.2' });
});
