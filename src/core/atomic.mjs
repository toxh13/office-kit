// atomic.mjs — 파일을 원자적으로 쓴다 (동기 판). 도중에 실패해도 원본은 그대로 남는다.
// editor-window.mjs의 atomicWrite와 같은 규칙: 같은 폴더 임시 파일에 쓰고 fsync → 기존 파일이면 덮어 복사(ACL·숨김 유지),
// 안 되면 이름 바꾸기 → 끝에 임시 파일 삭제.
import { randomBytes } from 'node:crypto';
import {
  closeSync, copyFileSync, existsSync, fsyncSync, openSync, readFileSync, renameSync, rmSync, statSync, writeFileSync, writeSync,
} from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';

const sleepSync = (ms) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
const busy = (err) => ['EBUSY', 'EPERM', 'EACCES'].includes(err?.code);

// Windows '웹에서 받은 파일' 표시(Zone.Identifier 스트림): 바꿔 끼우면 사라질 수 있어 읽어 두었다가 다시 쓴다 (최선만)
function readZone(path) {
  if (process.platform !== 'win32') return null;
  try { return readFileSync(`${path}:Zone.Identifier`); } catch { return null; }
}
function restoreZone(path, zone) {
  if (!zone) return;
  try {
    const now = readZone(path);
    if (!now || !now.equals(zone)) writeFileSync(`${path}:Zone.Identifier`, zone);
  } catch { /* 표시를 다시 쓰지 못해도 저장은 끝났다 */ }
}

/** 두 경로가 같은 파일인지: 대소문자 차이, 폴더·파일 링크(하드 링크 포함)로 이름만 다른 것도 */
export function sameFile(a, b) {
  const [x, y] = [resolve(a), resolve(b)];
  if (process.platform === 'win32' ? x.toLowerCase() === y.toLowerCase() : x === y) return true;
  try {
    const [s, t] = [statSync(x, { bigint: true }), statSync(y, { bigint: true })];
    return s.ino !== 0n && s.ino === t.ino && s.dev === t.dev;
  } catch { return false; } // 아직 없는 파일
}

/** 다른 이름으로 저장한 파일에도 원본의 '웹에서 받은 파일' 표시를 잇는다 (이미 표시가 있으면 그대로) */
export function carryZone(from, to) {
  if (resolve(from).toLowerCase() === resolve(to).toLowerCase() || readZone(to)) return;
  restoreZone(to, readZone(from));
}

/** 같은 폴더의 임시 파일 이름. 원래 이름을 붙이면 긴 이름이 255자를 넘을 수 있어 짧게 */
export const tempBeside = (path) => join(dirname(path), `.ok-${process.pid}-${randomBytes(6).toString('hex')}.tmp`);

/** 덮어쓰기 전 모습 (있던 파일이 도중에 깨졌는지 견주려고) */
export function stampOf(path) {
  try { const st = statSync(path); return `${st.size}:${st.mtimeMs}`; } catch { return ''; }
}

/**
 * 덮어 복사도 이름 바꾸기도 실패한 뒤: 있던 파일이 그대로면 null (임시 파일은 지워도 된다).
 * 달라졌거나 없어졌으면 새 내용은 임시 파일에만 있다 → 지우지 말고 그 자리를 알리는 오류
 */
export function damagedError(path, before, tmp, cause) {
  if (before && stampOf(path) === before) return null;
  return Object.assign(new Error(`‘${basename(path)}’ 저장이 도중에 끊겨 파일이 온전하지 않을 수 있어요. 새 내용은 ‘${tmp}’에 남겨 두었어요.`), { code: 'DAMAGED', keptAt: tmp, cause });
}

/** data(Buffer)를 path에 원자적으로 쓴다. 실패하면 원본은 그대로이고 첫 오류를 던진다 */
export function writeFileAtomic(path, data, opts = {}) {
  const zone = readZone(path);
  replaceAtomic(path, data, opts);
  restoreZone(path, zone);
}

function replaceAtomic(path, data, { retries = 8, copy = copyFileSync, rename = renameSync } = {}) {
  const tmp = tempBeside(path);
  const fd = openSync(tmp, 'wx');
  try {
    for (let off = 0; off < data.length;) off += writeSync(fd, data, off, data.length - off);
    fsyncSync(fd);
  } catch (err) {
    try { closeSync(fd); } catch {}
    rmSync(tmp, { force: true });
    throw err;
  }
  closeSync(fd);
  let keep = false;
  try {
    if (existsSync(path)) {
      const before = stampOf(path);
      for (let i = 0; ; i++) {
        try { copy(tmp, path); return; } catch (err) {
          if (busy(err) && i < retries) { sleepSync(60 * (i + 1)); continue; }
          // 숨김 속성 등으로 덮어 복사가 안 되거나 도중에 끊겼으면 이름 바꾸기로 (그래도 안 되면 처음 오류)
          try { rename(tmp, path); return; } catch {
            const damaged = damagedError(path, before, tmp, err);
            keep = Boolean(damaged);
            throw damaged ?? err;
          }
        }
      }
    }
    for (let i = 0; ; i++) {
      try { rename(tmp, path); return; } catch (err) {
        if (!busy(err) || i >= retries) throw err;
        sleepSync(60 * (i + 1));
      }
    }
  } finally {
    if (!keep) rmSync(tmp, { force: true });
  }
}

/** from의 내용을 to에 원자적으로 복사한다 */
export function copyFileAtomic(from, to) {
  writeFileAtomic(to, readFileSync(from));
}
