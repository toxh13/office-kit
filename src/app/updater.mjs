// updater.mjs — 새 버전 확인 · 설치 파일 받기 · 설치 실행. Electron 없이도 동작하도록 폴더·fetch·시계·spawn을 주입받는다.
// 믿는 것: https의 GitHub 이 저장소 릴리스와, GitHub가 알려 주는 크기·SHA-256. 코드 서명이 없으므로 그 둘이 맞는 파일만 실행한다.
// 보내는 것: 일반 요청뿐 (지금 버전·문서·사용 정보 없음).
import { createHash } from 'node:crypto';
import { createReadStream, createWriteStream, rmSync } from 'node:fs';
import { mkdir, rename, rm, stat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable } from 'node:stream';
import { pipeline } from 'node:stream/promises';

export const RELEASE_API = 'https://api.github.com/repos/toxh13/office-kit/releases/latest';
export const ASSET_PREFIX = 'https://github.com/toxh13/office-kit/releases/download/';
/** NSIS(electron-builder): 업데이트로 설치 · 조용히 · 끝나면 앱을 다시 켠다 */
export const INSTALL_ARGS = Object.freeze(['--updated', '/S', '--force-run']);
/** 저절로 확인은 하루 한 번 */
export const CHECK_EVERY_MS = 24 * 60 * 60 * 1000;

const HEADERS = { 'user-agent': 'office-kit-update-check' };
const CHECK_TIMEOUT_MS = 20_000;
const JSON_MAX = 2 * 1024 * 1024;
const SETUP_MAX = 1024 * 1024 * 1024;
const NOTES_MAX = 4000;
const REDIRECTS_MAX = 5;
const VERSION = /^\d{1,6}\.\d{1,6}\.\d{1,6}$/;

const fault = (code, message, cause) => Object.assign(new Error(message, cause ? { cause } : undefined), { code, expected: true }, cause ? { detail: String(cause?.message ?? cause) } : {});
// why: 화면의 '자세히'에만 나오는 기술 정보 (번역하지 않게 영어로)
const badRelease = (why) => fault('BAD_RELEASE', '새 버전의 설치 파일 정보가 올바르지 않아 받지 않았어요. 잠시 뒤 다시 확인해 주세요.', new Error(why));
const badFile = (why) => fault('BAD_FILE', '받은 설치 파일이 GitHub에 올라온 것과 달라 지웠어요. 잠시 뒤 다시 받아 주세요.', new Error(why));
const checkFailed = (cause) => fault('CHECK_FAILED', '새 버전을 확인하지 못했어요. 인터넷 연결을 확인하고 잠시 뒤 다시 해 주세요.', cause);
const downloadFailed = (cause) => (cause?.code === 'ENOSPC'
  ? fault('DOWNLOAD_FAILED', '디스크 공간이 모자라 설치 파일을 내려받지 못했어요.', cause)
  : fault('DOWNLOAD_FAILED', '설치 파일을 내려받지 못했어요. 인터넷 연결을 확인하고 다시 받아 주세요.', cause));

/** a가 b보다 새 버전인가 (x.y.z 숫자만, 아니면 false) */
export function newerThan(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || !VERSION.test(a) || !VERSION.test(b)) return false;
  const x = a.split('.').map(Number); const y = b.split('.').map(Number);
  const i = x.findIndex((n, k) => n !== y[k]);
  return i >= 0 && x[i] > y[i];
}

/** 릴리스 글(마크다운) → 길이를 자른 보통 글. 화면은 글자로만 보인다 (HTML로 넣지 않는다) */
export function plainNotes(body) {
  const s = (typeof body === 'string' ? body.slice(0, NOTES_MAX * 5) : '')
    .replace(/\r\n?/g, '\n')
    .replace(/<!--[\s\S]*?(?:-->|$)/g, '')
    .replace(/<\/?[a-z][^<>]*>/gi, '')
    .replace(/!?\[([^[\]\n]*)\]\([^()\s]*\)/g, '$1')
    .replace(/^[ \t]*#{1,6}[ \t]+/gm, '')
    .replace(/^([ \t]*)[-*+][ \t]+/gm, '$1· ')
    .replace(/\*\*|`+/g, '')
    // 제어 문자와 글 방향을 바꾸는 문자
    .replace(/[\u0000-\u0008\u000b-\u001f\u007f-\u009f\u200e\u200f\u202a-\u202e\u2066-\u2069]/g, '')
    .replace(/\n{3,}/g, '\n\n').trim();
  return s.length > NOTES_MAX ? `${s.slice(0, NOTES_MAX).replace(/[\uD800-\uDBFF]$/, '')}…` : s;
}

/** 답 본문을 글로 (max바이트를 넘으면 던진다) */
async function readText(res, max) {
  const chunks = []; let size = 0;
  for await (const c of res.body ?? []) {
    size += c.byteLength;
    if (size > max) throw new Error('response too large');
    chunks.push(c);
  }
  return Buffer.concat(chunks).toString('utf8');
}

/** 설치 파일을 받을 때 넘어가도 되는 주소: https의 github.com · *.githubusercontent.com */
function redirectAllowed(u) {
  return u.protocol === 'https:' && !u.port && !u.username && !u.password
    && (u.hostname === 'github.com' || u.hostname.endsWith('.githubusercontent.com'));
}

/** 릴리스에서 설치 파일 정보. 이름·주소·크기·SHA-256 중 하나라도 어긋나면 BAD_RELEASE */
function setupAsset(data, version) {
  const name = `OfficeKit-Setup-${version}.exe`;
  const a = Array.isArray(data.assets) ? data.assets.find((x) => x?.name === name) : null;
  if (!a) throw badRelease(`${name} is missing`);
  const sha256 = /^sha256:([0-9a-f]{64})$/i.exec(typeof a.digest === 'string' ? a.digest : '')?.[1]?.toLowerCase();
  if (!sha256) throw badRelease('no SHA-256 digest');
  if (!Number.isSafeInteger(a.size) || a.size <= 0 || a.size > SETUP_MAX) throw badRelease('bad size');
  // '..'로 다른 저장소를 가리키지 못하게 앞부분이 아니라 주소 전체를 맞춰 본다
  const url = `${ASSET_PREFIX}${data.tag_name}/${name}`;
  if (a.browser_download_url !== url) throw badRelease('URL is not a release of this repository');
  return { name, size: a.size, sha256, url };
}

/** dir = userData/updates (받은 설치 파일만 두는 폴더) */
export function createUpdater({ version, dir, fetch, now = Date.now }) {
  /** 새 버전 → { version, notes, asset } | null (초안·시험판·같거나 낮은 버전) */
  async function check() {
    let data;
    try {
      const res = await fetch(RELEASE_API, {
        headers: { ...HEADERS, accept: 'application/vnd.github+json' }, redirect: 'error', signal: AbortSignal.timeout(CHECK_TIMEOUT_MS),
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      data = JSON.parse(await readText(res, JSON_MAX));
      if (!data || typeof data !== 'object') throw new Error('unexpected response');
    } catch (err) { throw checkFailed(err); }
    if (data.draft || data.prerelease) return null;
    const latest = String(data.tag_name ?? '').replace(/^v/, '');
    if (!newerThan(latest, version)) return null;
    return { version: latest, notes: plainNotes(data.body), asset: setupAsset(data, latest) };
  }

  /** 넘어갈 때마다 주소를 확인하며 설치 파일 답을 연다 */
  async function openAsset(url, signal) {
    let u = new URL(url);
    if (!u.href.startsWith(ASSET_PREFIX)) throw new Error('URL not allowed');
    for (let hop = 0; ; hop++) {
      const res = await fetch(u.href, { headers: { ...HEADERS, accept: 'application/octet-stream', 'accept-encoding': 'identity' }, redirect: 'manual', signal });
      if (res.status === 200) return res;
      await res.body?.cancel().catch(() => {});
      const to = [301, 302, 303, 307, 308].includes(res.status) ? res.headers.get('location') : null;
      if (!to) throw new Error(`HTTP ${res.status}`);
      u = new URL(to, u);
      if (hop >= REDIRECTS_MAX || !redirectAllowed(u)) throw new Error('redirect not allowed');
    }
  }

  /** 파일이 릴리스와 같은지 다시 본다 (실행 직전에도). 없거나 다르면 지우고 BAD_FILE */
  async function recheck({ asset }, file) {
    let why = null;
    try {
      if ((await stat(file)).size !== asset.size) why = 'size mismatch';
      else {
        const hash = createHash('sha256');
        await pipeline(createReadStream(file), hash);
        if (hash.digest('hex') !== asset.sha256) why = 'SHA-256 mismatch';
      }
    } catch (err) { why = err?.message ?? String(err); }
    if (!why) return;
    await rm(file, { force: true, maxRetries: 5, retryDelay: 100 }).catch(() => {});
    throw badFile(why);
  }

  /**
   * 설치 파일 받기 → 파일 경로. 디스크로 바로 흘려 쓰고(.part) 크기·해시가 맞을 때만 제 이름으로 바꾼다. 실패·취소하면 남기지 않는다.
   * onProgress({ received, total }), signal: 취소 → CANCELED
   */
  async function download(release, { onProgress, signal } = {}) {
    const { asset } = release;
    const file = join(dir, asset.name);
    const part = `${file}.part`;
    try {
      signal?.throwIfAborted();
      await mkdir(dir, { recursive: true });
      // 이미 받아 둔 온전한 파일이면 그대로 쓴다
      const kept = await stat(file).then(() => recheck(release, file)).then(() => true, () => false);
      if (kept) return file;
      const res = await openAsset(asset.url, signal);
      const hash = createHash('sha256');
      let received = 0;
      await pipeline(Readable.fromWeb(res.body), async function* count(chunks) {
        for await (const c of chunks) {
          received += c.byteLength;
          if (received > asset.size) throw badFile('size mismatch');
          hash.update(c);
          yield c;
          onProgress?.({ received, total: asset.size });
        }
      }, createWriteStream(part, { flush: true }), { signal });
      if (received !== asset.size) throw badFile('size mismatch (cut off)');
      if (hash.digest('hex') !== asset.sha256) throw badFile('SHA-256 mismatch');
      // 백신이 막 만든 파일을 잠깐 잡고 있으면 몇 번 다시
      for (let i = 0; ; i++) {
        try { await rename(part, file); break; } catch (err) {
          if (i >= 9) throw err;
          await new Promise((r) => setTimeout(r, 100 * (i + 1)));
        }
      }
      signal?.throwIfAborted();
      return file;
    } catch (err) {
      // 이름을 바꾸는 사이에 취소했으면 다 받은 파일도 지운다
      for (const p of signal?.aborted ? [part, file] : [part]) await rm(p, { force: true, maxRetries: 5, retryDelay: 100 }).catch(() => {});
      if (signal?.aborted) throw fault('CANCELED', '내려받기를 취소했어요');
      throw err?.code === 'BAD_FILE' ? err : downloadFailed(err);
    }
  }

  /** 받은 설치 파일 지우기 (설치 프로그램이 아직 쓰고 있어 못 지우면 다음에) */
  function clean() {
    try { rmSync(dir, { recursive: true, force: true }); } catch { /* 다음에 지운다 */ }
  }

  /**
   * 지금 저절로 확인할 때인가 (설정 update). 마지막 확인이 앞날이면(시계를 되돌림) 확인한다.
   * 찾아 둔 새 버전(found)이 있으면 24시간 안이어도 확인한다: 버전 글자만 적어 두므로 띠에 보일 것은 새로 받아야 한다
   */
  function due({ auto, lastCheck, found, skip }) {
    const past = now() - lastCheck;
    return auto === true && (past < 0 || past >= CHECK_EVERY_MS || (newerThan(found, version) && found !== skip));
  }

  return { check, download, recheck, clean, due };
}

/** 설치 프로그램을 앱과 떨어뜨려 띄운다. 뜨면 풀리고, 못 띄우면 던진다 */
export function runInstaller(file, { spawn }) {
  return new Promise((ok, no) => {
    // 작업 폴더가 설치 폴더면 설치 프로그램이 그 폴더를 바꾸지 못하므로 임시 폴더로
    const child = spawn(file, [...INSTALL_ARGS], { detached: true, stdio: 'ignore', cwd: tmpdir() });
    child.once('error', no);
    child.once('spawn', () => { child.unref(); ok(); });
  });
}
