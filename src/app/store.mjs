// store.mjs — 앱 설정(JSON), 최근 파일, 원본 백업. Electron 없이도 동작하도록 폴더를 주입받는다.
import { createHash } from 'node:crypto';
import {
  closeSync, copyFileSync, existsSync, fsyncSync, mkdirSync, openSync, readdirSync, readFileSync, renameSync, rmSync, statSync, utimesSync, writeFileSync,
} from 'node:fs';
import { basename, extname, join, resolve } from 'node:path';
import { copyFileAtomic } from '../core/atomic.mjs';

export const DEFAULT_SETTINGS = Object.freeze({
  provider: null,          // 'claude' | 'codex' | null(자동)
  models: {},              // AI별 모델 { claude: 'sonnet', codex: 'gpt-5' }. 없으면 기본 모델
  previewMode: 'auto',     // 'auto'(빠르게) | 'exact'(설치된 프로그램)
  openAction: 'edit',      // 문서를 열면: 'edit'(편집 창도 바로 — 한글·docx·xlsx·pptx) | 'preview'(미리보기만)
  theme: 'system',         // 'system' | 'light' | 'dark'
  lang: 'system',          // 화면 언어 'system'(Windows 언어) | 'ko' | 'en' | 'ja'
  chatWidth: 400,
  chatCollapsed: false,
  tabGroups: false,        // 탭을 형식별로 묶기 (한글 → Word → Excel → PowerPoint → PDF → 기타)
  window: null,            // { x, y, width, height, maximized }
  recent: [],              // [{ path, openedAt }]
  tabSession: null,        // 지금 세션 (모양은 tab-session.mjs)
  lastTabSession: null,    // 지난 세션 (모양은 tab-session.mjs)
  openNext: null,          // 새 버전을 설치하는 동안 탐색기에서 연 문서 { at, files } → 다음 시작이 한 번 연다
  update: Object.freeze({ auto: true, lastCheck: 0, skip: '', found: '' }), // 새 버전 알림: 저절로 확인, 마지막으로 확인한 때, 건너뛴 버전, 찾아 둔 새 버전
  officeEditor: { settings: {} }, // 문서·표·슬라이드 편집기가 보관하는 설정 (편집기의 state.get/set, 값마다 8KB)
});

const RECENT_MAX = 10;
const PINNED_MAX = 20;
/** 고정은 PINNED_MAX개, 고정 안 한 것은 RECENT_MAX개까지 (순서는 그대로) */
function keepWithin(list) {
  const pinned = new Set(list.filter((r) => r.pinned).slice(0, PINNED_MAX));
  const recent = new Set(list.filter((r) => !r.pinned).slice(0, RECENT_MAX));
  return list.filter((r) => pinned.has(r) || recent.has(r));
}
/** Office 편집기 설정: 이름 규칙·값 크기(JSON 바이트)·개수 한도 */
export const OFFICE_STATE_KEY = /^[\w.:-]{1,128}$/;
export const OFFICE_STATE_VALUE_MAX = 8 * 1024;
export const OFFICE_STATE_MAX_KEYS = 128;
// 백업(문서 버전): 모두 합쳐 이만큼까지 (개수·바이트). 문서마다 몫은 main이 maxPerSource로 (최근 30개)
export const BACKUP_KEEP = 200;
export const BACKUP_MAX_BYTES = 2 * 1024 * 1024 * 1024;
// 일괄 변환이 덮어쓴 버전(reason 'batch')의 몫은 따로: 한 번에 수백 개가 생겨도 다른 버전을 밀어내지 않고, 다른 버전도 이 몫을 줄이지 않는다.
// 1GB = 한글 문서 하나를 2MB로 넉넉히 쳐서 500개 (디스크에는 평소 몫과 합쳐 3GB까지)
export const BATCH_BACKUP_KEEP = 500;
export const BATCH_BACKUP_MAX_BYTES = 1024 * 1024 * 1024;
/** 백업을 만든 까닭 → 버전 목록에 보일 말 (화면도 같은 이름을 쓴다) */
export const BACKUP_REASONS = ['open', 'editor', 'ai', 'restore', 'batch'];

// 같은 경로인지 (Windows는 대소문자 무시)
export const samePath = (a, b) => process.platform === 'win32'
  ? resolve(a).toLowerCase() === resolve(b).toLowerCase()
  : resolve(a) === resolve(b);

/** 임시 파일에 쓴 뒤 바꿔치기 (쓰다 끊겨도 원본이 깨지지 않게) */
export function writeJsonAtomic(path, data) {
  const tmp = `${path}.${process.pid}.tmp`;
  // 이름을 바꾸기 전에 디스크까지 쓴다 (전원이 끊겨도 빈 파일로 바뀌지 않게)
  const fd = openSync(tmp, 'w');
  try { writeFileSync(fd, JSON.stringify(data, null, 2), 'utf8'); try { fsyncSync(fd); } catch {} } finally { closeSync(fd); }
  // 백신 등이 잠깐 잡고 있으면 실패하므로 몇 번 다시 시도
  for (let i = 0; ; i++) {
    try { renameSync(tmp, path); return; } catch (err) {
      if (i >= 4) { rmSync(tmp, { force: true }); throw err; }
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 30 * (i + 1));
    }
  }
}

/**
 * JSON 읽기. 없으면 fallback. 깨졌거나 모양(배열·객체)이 fallback과 다르면 <파일>.bad로 남기고
 * salvage(원문) 또는 fallback — 그대로 두면 다음 저장이 덮어써 되살릴 수 없다.
 * 잠겨서 못 읽는 것은 tries번 해 보고(5번에 약 0.3초) strict면 던진다 (빈 것으로 알고 덮어쓰지 않게)
 */
function readJson(path, fallback, { salvage, strict = false, tries = 5 } = {}) {
  let raw;
  for (let i = 0; ; i++) {
    try { raw = readFileSync(path, 'utf8').replace(/^\uFEFF/, ''); break; } catch (err) {
      if (err?.code === 'ENOENT') return fallback;
      if (i >= tries - 1) { if (strict) throw err; return fallback; }
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 30 * (i + 1));
    }
  }
  try {
    const data = JSON.parse(raw);
    if (data && typeof data === 'object' && Array.isArray(data) === Array.isArray(fallback)) return data;
  } catch { /* 아래에서 남긴다 */ }
  try { renameSync(path, `${path}.bad`); } catch { /* 못 남겨도 계속 */ }
  return salvage ? salvage(raw) : fallback;
}

/** 깨진 목록 파일에서 온전한 항목({ … }, 속에 다른 묶음이 없는 것)만 되살린다 */
function salvageEntries(raw) {
  const out = [];
  for (const m of raw.matchAll(/\{(?:[^{}"]|"(?:[^"\\]|\\.)*")*\}/g)) { try { out.push(JSON.parse(m[0])); } catch { /* 이 항목은 버린다 */ } }
  return out;
}

/** 파일 이름을 max자로 줄인다 (확장자는 지키고, 두 자리 글자를 반으로 자르지 않게) */
function shortName(name, max) {
  if (name.length <= max) return name;
  const ext = extname(name).slice(0, 20);
  return name.slice(0, max - ext.length).replace(/[\uD800-\uDBFF]$/, '') + ext;
}

/** 모델 이름으로 어느 AI 것인지 짐작 (모르면 null) */
export function guessModelProvider(model) {
  const m = String(model ?? '').trim().toLowerCase();
  if (/^(claude|sonnet|opus|haiku)\b/.test(m)) return 'claude';
  if (/^(gpt|o\d|codex)/.test(m)) return 'codex';
  return null;
}

/** 옛 설정(model 하나)을 AI별 모델로 옮긴다. 어느 AI 것인지 모르면 버린다 (엉뚱한 AI에 넘기지 않게) */
function migrate(data) {
  const models = {};
  if (data.models && typeof data.models === 'object' && !Array.isArray(data.models)) {
    for (const [k, v] of Object.entries(data.models)) if (typeof v === 'string' && v.trim()) models[k] = v.trim();
  }
  if (typeof data.model === 'string' && data.model.trim()) {
    const owner = guessModelProvider(data.model) ?? (typeof data.provider === 'string' ? data.provider : null);
    if (owner && !models[owner]) models[owner] = data.model.trim();
  }
  delete data.model;
  data.models = models;
  data.recent = Array.isArray(data.recent) ? data.recent.filter((r) => r && typeof r.path === 'string' && r.path) : [];
  if (typeof data.tabGroups !== 'boolean') data.tabGroups = false; // "false" 같은 글자가 켬으로 읽히지 않게
  data.update = cleanUpdate(data.update);
  data.officeEditor = { settings: cleanOfficeState(data.officeEditor?.settings) };
  return data;
}

/** 새 버전 알림 설정: 모양이 틀린 값은 기본값으로 */
function cleanUpdate(raw) {
  const base = DEFAULT_SETTINGS.update;
  const ver = (v) => (typeof v === 'string' && /^\d{1,6}\.\d{1,6}\.\d{1,6}$/.test(v) ? v : '');
  return {
    auto: typeof raw?.auto === 'boolean' ? raw.auto : base.auto,
    lastCheck: Number.isFinite(raw?.lastCheck) && raw.lastCheck >= 0 ? raw.lastCheck : base.lastCheck,
    skip: ver(raw?.skip),
    found: ver(raw?.found),
  };
}

/** 저장된 Office 편집기 설정 걸러 내기 (이름 규칙·크기에 맞는 것만, 자기 속성으로) */
function cleanOfficeState(raw) {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {};
  const out = [];
  for (const [k, v] of Object.entries(raw)) {
    if (!OFFICE_STATE_KEY.test(k) || v === null || v === undefined) continue;
    let json;
    try { json = JSON.stringify(v); } catch { continue; }
    if (typeof json === 'string' && Buffer.byteLength(json) <= OFFICE_STATE_VALUE_MAX) out.push([k, v]);
  }
  // Object.fromEntries는 '__proto__' 같은 이름도 자기 속성으로 둔다 (프로토타입을 바꾸지 않음)
  return Object.fromEntries(out.slice(-OFFICE_STATE_MAX_KEYS));
}

/** 설정 저장소. dir = app.getPath('userData') */
export function createSettings(dir) {
  mkdirSync(dir, { recursive: true });
  const file = join(dir, 'settings.json');
  let data = migrate({ ...DEFAULT_SETTINGS });
  // 한 번이라도 읽었는가 (파일이 없는 것도 읽은 것). 백신·동기화가 잡고 있어 못 읽었으면 우선 기본값으로 뜨되 읽을 때까지 쓰지 않는다:
  // 기본값 위에 쓰면 최근 파일·고정·세션이 모두 사라진다
  let loaded = false;
  let triedAt = 0;
  const load = (tries) => {
    data = migrate({ ...DEFAULT_SETTINGS, ...readJson(file, {}, { strict: true, tries }) });
    loaded = true;
  };
  try { load(14); } catch (err) { console.error('[settings] 설정 파일을 읽지 못했습니다:', err?.message ?? err); triedAt = Date.now(); } // 약 3초까지 기다린다
  /** 시작 뒤에 늦게 읽었을 때 */
  const loadLate = (tries) => {
    load(tries);
    // 시작할 때 못 한 promoteCrashed(tab-session.mjs): 확정 못 한 세션을 지금 세션으로 덮기 전에 지난 세션으로
    const s = data.tabSession;
    if (s?.finalized === false && s.explorer === false) data.lastTabSession = s;
  };
  const read = () => {
    if (!loaded && Date.now() - triedAt > 1000) { try { loadLate(1); } catch { triedAt = Date.now(); } }
    return data;
  };
  /** 바꾸기 전에 부른다: 아직 못 읽었으면 다시 읽고, 그래도 안 되면 던진다 */
  const needLoaded = () => {
    if (loaded) return;
    try { loadLate(5); } catch (err) { throw new Error('설정 파일을 읽지 못해 바꾸지 않았습니다. 잠시 뒤 다시 하세요.', { cause: err }); }
  };

  const save = () => writeJsonAtomic(file, data);
  return {
    file,
    get: (key) => (key ? read()[key] : { ...read() }),
    /** 일부만 바꾸기 */
    set(patch) { needLoaded(); data = { ...data, ...patch }; save(); return { ...data }; },

    // ── 최근 파일 ───────────────────────────────────────
    /** 고정한 것이 먼저, 그다음 최근에 연 것 */
    recent() {
      const list = read().recent.map((r) => ({ ...r, pinned: r.pinned === true, name: basename(r.path), exists: existsSync(r.path) }));
      return [...list.filter((r) => r.pinned), ...list.filter((r) => !r.pinned)];
    },
    /** 연 문서를 맨 앞에 (고정은 그대로). 고정 안 한 것은 최근 RECENT_MAX개, 고정은 PINNED_MAX개까지 */
    addRecent(path) {
      needLoaded();
      const old = data.recent.find((r) => samePath(r.path, path));
      const all = [{ path, openedAt: Date.now(), ...(old?.pinned ? { pinned: true } : {}) }, ...data.recent.filter((r) => !samePath(r.path, path))];
      data.recent = keepWithin(all);
      save();
    },
    /** 목록에 고정 · 풀기 (목록에 없으면 넣는다) */
    pinRecent(path, on) {
      needLoaded();
      let list = data.recent;
      if (!list.some((r) => samePath(r.path, path))) list = [{ path, openedAt: Date.now() }, ...list];
      if (on && list.filter((r) => r.pinned && !samePath(r.path, path)).length >= PINNED_MAX) throw new Error(`고정은 ${PINNED_MAX}개까지 할 수 있어요`);
      list = list.map((r) => {
        if (!samePath(r.path, path)) return r;
        const { pinned: _old, ...rest } = r;
        return on ? { ...rest, pinned: true } : rest;
      });
      data.recent = keepWithin(list);
      save();
    },
    removeRecent(path) { needLoaded(); data.recent = data.recent.filter((r) => !samePath(r.path, path)); save(); },
    /** 지우기: 고정한 것은 남긴다 */
    clearRecent() { needLoaded(); data.recent = data.recent.filter((r) => r.pinned); save(); },

    // ── Office 편집기 설정 (편집 창의 editor:state) ─────────
    /** 값 하나 → 값(사본) | null */
    officeGet(key) {
      if (typeof key !== 'string' || !OFFICE_STATE_KEY.test(key)) return null;
      const all = read().officeEditor.settings;
      return Object.hasOwn(all, key) ? structuredClone(all[key]) : null;
    },
    /**
     * 값 하나 보관 (null = 지우기). 같은 값이면 파일을 다시 쓰지 않는다.
     * 개수가 한도를 넘으면 오래된 것부터 지운다 → 바뀌었으면 true
     */
    officeSet(key, value) {
      if (typeof key !== 'string' || !OFFICE_STATE_KEY.test(key)) throw new Error('잘못된 설정 이름입니다');
      needLoaded();
      const all = data.officeEditor.settings;
      const entries = Object.entries(all).filter(([k]) => k !== key);
      if (value === null || value === undefined) {
        if (!Object.hasOwn(all, key)) return false;
      } else {
        const json = JSON.stringify(value);
        if (typeof json !== 'string' || Buffer.byteLength(json) > OFFICE_STATE_VALUE_MAX) throw new Error('설정 값이 너무 큽니다 (8KB 넘음)');
        if (Object.hasOwn(all, key) && JSON.stringify(all[key]) === json) return false;
        entries.push([key, JSON.parse(json)]);
      }
      data = { ...data, officeEditor: { ...data.officeEditor, settings: Object.fromEntries(entries.slice(-OFFICE_STATE_MAX_KEYS)) } };
      save();
      return true;
    },
  };
}

// ── 백업 ─────────────────────────────────────────────────

const pad = (n) => String(n).padStart(2, '0');
export function stamp(d = new Date()) {
  return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
}

export function hashFile(path) { return createHash('sha1').update(readFileSync(path)).digest('hex'); }

/**
 * 원본 백업 = 문서 버전. dir = userData/backups
 * 파일 이름은 <yyyyMMdd-HHmmss>-<원래이름>, 원래 경로·까닭(reason)·내용 해시는 index.json에 적어 둔다.
 * keep: 모두 합쳐 몇 개까지, maxBytes: 모두 합쳐 몇 바이트까지 (방금 것·protect는 넘어도 남긴다). batchKeep·batchMaxBytes: 일괄 변환 몫
 */
export function createBackups(dir, { keep = BACKUP_KEEP, maxBytes = BACKUP_MAX_BYTES, batchKeep = BATCH_BACKUP_KEEP, batchMaxBytes = BATCH_BACKUP_MAX_BYTES } = {}) {
  mkdirSync(dir, { recursive: true });
  const indexFile = join(dir, 'index.json');
  // 색인을 잃으면 '원래대로'·버전 목록이 모두 사라지므로 깨진 것은 살리고, 못 읽은 것은 덮어쓰지 않는다 (strict)
  const load = () => {
    const raw = readJson(indexFile, [], { salvage: (text) => { const list = salvageEntries(text); if (list.length) store(list); return list; }, strict: true });
    return raw.filter((e) => e && typeof e.file === 'string' && e.file && typeof e.source === 'string' && e.source && existsSync(join(dir, e.file)));
  };
  const store = (list) => writeJsonAtomic(indexFile, list);

  // 마지막으로 쓴 시각 (같은 내용이라 다시 쓴 백업은 usedAt이 새로워진다)
  const lastUse = (e) => Math.max(e.time ?? 0, e.usedAt ?? 0);
  // 최근 것부터. 같은 시각이면 나중에 추가한 것이 앞 (정렬은 안정적이므로 뒤집은 뒤 정렬)
  const forSource = (list, source) => list.filter((e) => samePath(e.source, source)).reverse().sort((a, b) => lastUse(b) - lastUse(a));
  const nameOf = (x) => (typeof x === 'string' ? x : x?.file);
  const isBatch = (e) => e.reason === 'batch';

  return {
    dir,
    /**
     * 원본 복사. 같은 내용의 백업이 이미 있으면 새로 만들지 않고 그것을 돌려준다 → { file, path, time, source, reused }
     * protect: 정리할 때 지우면 안 되는 백업(파일 이름 또는 항목) — 열린 문서의 '원래대로' 기준 등
     * maxPerSource: 이 문서의 백업은 최근 n개만 (protect·방금 것은 남기고 개수에 센다. 일괄 변환 몫은 따로 n개). 0이면 따로 세지 않음
     * reason: 왜 만드는지 ('open' 문서를 열 때 | 'editor' 편집 창 저장 전 | 'ai' AI 대화 전 | 'restore' 원래대로 전 | 'batch' HWPX 일괄 변환이 덮어쓰기 전).
     *   같은 내용의 백업을 다시 쓰면 처음 까닭을 그대로 둔다 (그 내용이 처음 생긴 때를 말하므로). 단 일괄 변환 몫은 새 까닭으로 바꿔 평소 몫으로 옮긴다
     */
    backup(source, now = new Date(), { protect = [], maxPerSource = 0, reason = null } = {}) {
      source = resolve(source);
      const list = load();
      const hash = hashFile(source);
      let entry = forSource(list, source).find((e) => e.hash === hash);
      const reused = !!entry;
      if (entry) {
        // 다시 쓴 백업은 가장 최근 것으로 쳐서 정리 순서에서 뒤로 보낸다
        entry.usedAt = now.getTime();
        if (isBatch(entry) && !isBatch({ reason })) { if (BACKUP_REASONS.includes(reason)) entry.reason = reason; else delete entry.reason; }
      } else {
        const name = shortName(basename(source), 220); // 앞에 붙는 시각·번호까지 255자를 넘지 않게
        let file = `${stamp(now)}-${name}`;
        for (let i = 2; existsSync(join(dir, file)); i++) file = `${stamp(now)}-${i}-${name}`;
        copyFileSync(source, join(dir, file));
        entry = { file, source, time: now.getTime(), hash, size: statSync(source).size, ...(BACKUP_REASONS.includes(reason) ? { reason } : {}) };
        list.push(entry);
      }
      // 방금 것과 protect는 정리해도 남긴다
      const keepSet = new Set([entry.file, ...[].concat(protect).map(nameOf).filter(Boolean)]);
      // 이 문서 몫: 자주 저장해도 다른 문서의 백업을 밀어내지 않게 최근 maxPerSource개만
      if (maxPerSource > 0) {
        const kept = { true: 0, false: 0 };
        for (const e of forSource(list, source)) {
          if (keepSet.has(e.file) || kept[isBatch(e)] < maxPerSource) { kept[isBatch(e)]++; continue; }
          try { rmSync(join(dir, e.file), { force: true }); } catch { continue; }
          list.splice(list.indexOf(e), 1);
        }
      }
      list.sort((a, b) => lastUse(a) - lastUse(b));
      // 몫마다 오래 안 쓴 것부터 지워 개수·바이트 한도를 맞춘다 (큰 문서를 자주 저장해도 디스크를 다 쓰지 않게)
      const trim = (part, max, maxSize) => {
        let count = part.length;
        let bytes = part.reduce((n, e) => n + (e.size ?? 0), 0);
        for (const e of part) {
          if (count <= max && bytes <= maxSize) break;
          if (keepSet.has(e.file)) continue;
          // 다른 프로그램이 잡고 있어 못 지우면 목록에 남겨 두고 다음에 다시 지운다
          try { rmSync(join(dir, e.file), { force: true }); } catch { continue; }
          list.splice(list.indexOf(e), 1);
          count -= 1;
          bytes -= e.size ?? 0;
        }
      };
      trim(list.filter((e) => isBatch(e)), batchKeep, batchMaxBytes);
      trim(list.filter((e) => !isBatch(e)), keep, maxBytes);
      store(list);
      return { ...entry, path: join(dir, entry.file), reused };
    },
    /** 일괄 변환이 덮어쓸 파일들의 크기(바꾸는 차례) → 버전이 끝까지 남지 않을 수 (한도를 넘으면 먼저 바꾼 것부터 지운다) */
    batchOverflow(sizes) {
      let bytes = 0;
      for (let i = sizes.length - 1, n = 1; i >= 0; i--, n++) {
        bytes += sizes[i];
        if (n > batchKeep || bytes > batchMaxBytes) return i + 1;
      }
      return 0;
    },
    /** 이 문서의 가장 최근 백업 */
    latest(source) {
      const e = forSource(load(), resolve(source))[0];
      return e ? { ...e, path: join(dir, e.file) } : null;
    },
    /** 이 문서의 백업(버전)들, 최근에 쓴 것부터 */
    list(source) { return forSource(load(), resolve(source)).map((e) => ({ ...e, path: join(dir, e.file) })); },
    /** 파일 이름으로 이 문서의 백업 하나 (없으면 null) */
    find(source, file) {
      const e = forSource(load(), resolve(source)).find((x) => x.file === file);
      return e ? { ...e, path: join(dir, e.file) } : null;
    },
    /** 백업을 원래 자리에 덮어쓴다. entry 생략 시 가장 최근 것 */
    restore(source, entry) {
      source = resolve(source);
      const e = entry ?? this.latest(source);
      if (!e) throw new Error('이 문서의 백업이 없습니다');
      const from = join(dir, e.file);
      if (!existsSync(from)) throw new Error('백업 파일을 찾을 수 없습니다');
      copyFileAtomic(from, source); // 도중에 실패해도 지금 문서는 그대로
      // 복사는 백업의 옛 수정 시각을 그대로 옮긴다 → 지금 바뀐 파일로 보이게 시각을 새로 찍는다 (동기화·백업 프로그램용)
      try { const now = new Date(); utimesSync(source, now, now); } catch {}
      return { ...e, path: from };
    },
  };
}

// ── 미리보기 PDF 기억 ────────────────────────────────────

export const PREVIEW_CACHE_KEEP = 40;
export const PREVIEW_CACHE_MAX_BYTES = 512 * 1024 * 1024;
// 만드는 방법이 바뀌면 올린다 → 옛 PDF는 쓰지 않는다 (2: Excel 시트마다 한 쪽 너비)
export const PREVIEW_CACHE_VERSION = 2;

/**
 * 미리보기 폴더(userData/preview) 정리. 열려 있는 문서(여러 탭·창)마다 가장 새 미리보기 PDF 하나만 남기고 나머지는 지운다.
 * 어느 PDF가 어느 문서 몫인지는 이번 실행에서 놓은 것만 안다. 주인 모를 파일은 지난 실행의 남은 것이거나
 * 다른 탭이 지금 만드는 중인 PDF일 수 있으므로, 실행 중에는 두고 시작·끝낼 때(clean(null))만 지운다
 */
export function createPreviewFiles(dir) {
  const docKeyOf = (p) => (process.platform === 'win32' ? resolve(p).toLowerCase() : resolve(p));
  // 놓은 PDF(폴더, 옮기지 못했으면 파일) 경로 → { doc: 문서 키, seq: 놓은 차례 }
  const owners = new Map();

  /** keep: 남길 문서 경로들 (그 문서마다 가장 새 PDF만 남김, 주인 모를 파일은 그대로). null이면 남은 것까지 모두 지운다 */
  function clean(keep) {
    const all = keep == null;
    const want = new Set((keep ?? []).filter(Boolean).map(docKeyOf));
    // 문서마다 가장 새 것
    const newest = new Map();
    for (const [full, o] of owners) {
      if (!want.has(o.doc)) continue;
      const cur = newest.get(o.doc);
      if (!cur || owners.get(cur).seq < o.seq) newest.set(o.doc, full);
    }
    const keepFull = new Set(newest.values());
    try {
      for (const f of readdirSync(dir)) {
        const full = join(dir, f);
        if ([...keepFull].some((k) => samePath(full, k))) continue;
        if (!all && ![...owners.keys()].some((k) => samePath(full, k))) continue;
        try {
          rmSync(full, { recursive: true, force: true });
          owners.delete(full);
        } catch {} // PDF 뷰어가 잡고 있으면 다음에 지운다
      }
    } catch {}
  }

  // PDF 뷰어 제목에 내부 이름(s.xlsx.123.pdf) 대신 문서 이름이 보이도록 폴더를 나눠 옮긴다
  let seq = 0;
  function tidy(file, docPath) {
    const n = ++seq;
    let pdf;
    try {
      const sub = join(dir, `${Date.now()}-${n}`);
      mkdirSync(sub, { recursive: true });
      const out = join(sub, `${basename(docPath).replace(/\.[^.]+$/, '')}.pdf`);
      renameSync(file, out);
      pdf = { file: out, dir: sub };
    } catch { pdf = { file, dir: null }; }
    owners.set(pdf.dir ?? pdf.file, { doc: docKeyOf(docPath), seq: n });
    return pdf;
  }

  /**
   * 다 만든 미리보기 PDF를 둔다 → { file, dir }. keep: 지금 열린 다른 문서들 (그 문서들의 가장 새 PDF는 남긴다).
   * 늦게 끝난 것(그 사이 그 탭이 다른 문서로 넘어감)은 이 PDF만 지우고 null (다른 미리보기는 그대로 둔다)
   */
  function settle(file, docPath, { current = true, keep = [] } = {}) {
    if (!current) {
      try { rmSync(file, { force: true }); } catch {}
      return null;
    }
    const pdf = tidy(file, docPath);
    clean([...(keep ?? []), docPath]);
    return pdf;
  }

  return { dir, clean, tidy, settle };
}

/**
 * 프로그램(Word·Excel·PowerPoint·한컴)으로 만든 미리보기 PDF를 기억한다. dir = userData/preview-cache
 * 열쇠 = 문서 경로·크기·수정 시각·미리보기 방식(엔진) → 파일이 그대로면 다시 변환하지 않는다 (5~25초 걸리는 변환).
 * 경로는 해시로만 적는다. 최근에 쓴 것부터 keep개·maxBytes까지.
 */
export function createPreviewCache(dir, { keep = PREVIEW_CACHE_KEEP, maxBytes = PREVIEW_CACHE_MAX_BYTES } = {}) {
  const indexFile = join(dir, 'index.json');
  const load = () => readJson(indexFile, []).filter((e) => e && typeof e.key === 'string' && existsSync(join(dir, `${e.key}.pdf`)));
  const keyOf = ({ path, size, mtimeMs, mode }) => createHash('sha1')
    .update(`${PREVIEW_CACHE_VERSION}|${process.platform === 'win32' ? resolve(path).toLowerCase() : resolve(path)}|${size}|${mtimeMs}|${mode}`).digest('hex');
  // 쓴 시각: 목록의 가장 늦은 것보다 늘 뒤로 (같은 밀리초에 여러 번 써도 순서가 남게)
  const stampAfter = (list) => Math.max(Date.now(), ...list.map((x) => (x.usedAt ?? 0) + 1));
  return {
    dir,
    /** → { file(기억해 둔 PDF), engine, pages } | null. 쓴 시각을 새로 적는다 */
    get(what) {
      const k = keyOf(what);
      const list = load();
      const e = list.find((x) => x.key === k);
      if (!e) return null;
      e.usedAt = stampAfter(list);
      try { writeJsonAtomic(indexFile, list); } catch {}
      return { file: join(dir, `${k}.pdf`), engine: e.engine ?? null, pages: e.pages ?? null };
    },
    /** PDF를 복사해 기억한다. 한도를 넘으면 오래 안 쓴 것부터 지운다 */
    put(what, file, { engine = null, pages = null } = {}) {
      mkdirSync(dir, { recursive: true });
      const k = keyOf(what);
      copyFileSync(file, join(dir, `${k}.pdf`));
      const list = load().filter((x) => x.key !== k);
      list.push({ key: k, engine, pages, size: statSync(join(dir, `${k}.pdf`)).size, usedAt: stampAfter(list) });
      list.sort((a, b) => (a.usedAt ?? 0) - (b.usedAt ?? 0));
      let bytes = list.reduce((n, e) => n + (e.size ?? 0), 0);
      while (list.length > 1 && (list.length > keep || bytes > maxBytes)) {
        const old = list[0];
        try { rmSync(join(dir, `${old.key}.pdf`), { force: true }); } catch { break; }
        bytes -= old.size ?? 0;
        list.shift();
      }
      writeJsonAtomic(indexFile, list);
    },
    clear() { rmSync(dir, { recursive: true, force: true }); },
  };
}
