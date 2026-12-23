// 프로그램(COM) 엔진 경로를 가짜 comCall로: 여러 걸음 가운데 실패하면 원본 그대로, 제자리 저장은 늘 쓰기 암호 확인을 거친다
import { after, beforeEach, test } from 'node:test';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, linkSync, readFileSync, readdirSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { basename, resolve } from 'node:path';
import { tempDir } from './helpers/fixtures.mjs';
import { makeHwpx, memo } from './helpers/hwpx.mjs';

// index.mjs 등이 부르는 com.mjs를 바꿔 끼운다. 실제 Office·PowerShell은 부르지 않는다
registerHooks({
  load(url, ctx, next) {
    if (!url.endsWith('/src/core/com.mjs')) return next(url, ctx);
    return { format: 'module', shortCircuit: true, source: `export * from ${JSON.stringify(`${url}?real`)};
      export const comCall = (req) => globalThis.fakeCom(req);
      export const comAvailableFor = async () => globalThis.comOn;
      export const probe = async () => ({ word: true, excel: true, powerpoint: true, hancom: true, hancomSecurityModule: true });` };
  },
});
const { convertDocument, createDocument, fillFields, readDocument, replaceText, setCells } = await import('../src/core/index.mjs');

const tmp = tempDir('officekit-comstub-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const same = (a, b) => resolve(a).toLowerCase() === resolve(b).toLowerCase();
let calls; let guarded; let failOn; let dropToken;

// office.ps1처럼: 경로가 같을 때만 제자리 저장으로 보고 쓰기 암호를 확인한다. 바꾸기는 파일 엔진으로 흉내 낸다
globalThis.fakeCom = async (req) => {
  calls.push({ op: req.op, inPlace: same(req.path, req.save), path: req.path, save: req.save });
  if (guarded && same(req.path, req.save)) throw new Error(`write protected: ${basename(req.path)}`);
  if (req.op === failOn) throw new Error('이 개체는 잠겨 있습니다');
  if (req.op === 'replace') {
    globalThis.comOn = false;
    try {
      const counts = [];
      if (!same(req.path, req.save)) copyFileSync(req.path, req.save);
      for (const [k, pair] of req.pairs.entries()) {
        counts.push(dropToken && k === req.pairs.length - 1 ? 0 : (await replaceText(req.save, [pair], FILE)).count);
      }
      return { ok: true, engine: 'word', counts };
    } finally { globalThis.comOn = true; }
  }
  if (!same(req.path, req.save)) copyFileSync(req.path, req.save);
  if (req.op === 'setCells') return { ok: true, updated: Object.keys(req.cells).length };
  return { ok: true, engine: 'word', filled: Object.keys(req.values ?? {}).filter((n) => n === '컨트롤') };
};
beforeEach(() => { calls = []; guarded = false; failOn = null; dropToken = false; globalThis.comOn = true; });
const text = async (p) => (await readDocument(p, FILE)).text.trim();
const make = async (name, body) => { const p = tmp.path(name); await createDocument(p, body); return p; };
const SWAP = [['갑', '을'], ['을', '갑']];

test('채우기: 둘째 걸음(콘텐츠 컨트롤·누름틀)이 실패하면 원본은 그대로', async () => {
  const docx = await make('fill.docx', '{{성명}} 귀하');
  const hwpx = await make('fill.hwpx', '{{성명}} 귀하\n{{컨트롤}}');
  for (const [src, app] of [[docx, 'word'], [hwpx, 'hwp']]) {
    const before = readFileSync(src);
    failOn = 'fill';
    await assert.rejects(fillFields(src, { 성명: '홍', 컨트롤: '값' }), /잠겨/, app);
    assert.deepEqual(readFileSync(src), before, app);
    assert.equal(calls.at(-1).op, 'fill');
    const out = tmp.path(`fail-${basename(src)}`);
    await assert.rejects(fillFields(src, { 성명: '홍', 컨트롤: '값' }, { output: out }), /잠겨/);
    assert.ok(!existsSync(out), app);
    failOn = null;
    const r = await fillFields(src, { 성명: '홍', 컨트롤: '값', 없음: 'x' });
    assert.deepEqual([r.filled, r.missing], [['성명', '컨트롤'], ['없음']], app);
    assert.match(await text(src), /^홍 귀하/);
  }
  assert.deepEqual(readdirSync(tmp.path('.')).filter((f) => f.endsWith('.tmp')), []);
});

test('쓰기 암호: 원본에 바로 저장하는 모든 길에서 거절, 다른 이름은 된다', async () => {
  const link = tmp.path('guard-link.docx');
  const src = await make('guard.docx', '갑 을 {{성명}}');
  linkSync(src, link); // 같은 파일의 다른 이름
  const before = readFileSync(src);
  guarded = true;
  const NO = /write protected|쓰기 암호/;
  for (const output of [undefined, src, src.toUpperCase(), link]) {
    await assert.rejects(replaceText(src, SWAP, { output }), NO);
    await assert.rejects(replaceText(src, [['갑', '병']], { output }), NO);
    await assert.rejects(fillFields(src, { 성명: '홍', 컨트롤: '값' }, { output }), NO);
    await assert.rejects(fillFields(src, { 컨트롤: '값' }, { output }), NO);
    assert.deepEqual(readFileSync(src), before);
  }
  const x = await make('guard.xlsx', '| 갑 | 을 |'); const xl = tmp.path('guard-link.xlsx'); linkSync(x, xl);
  const xb = readFileSync(x);
  await assert.rejects(replaceText(x, SWAP), NO);
  for (const output of [undefined, xl]) await assert.rejects(setCells(x, { A1: 1 }, { output }), NO);
  assert.deepEqual(readFileSync(x), xb);

  const out = tmp.path('guard-o.docx');
  assert.deepEqual((await replaceText(src, SWAP, { output: out })).counts, [1, 1]);
  assert.equal(await text(out), '을 갑 {{성명}}');
  assert.deepEqual((await fillFields(src, { 성명: '홍', 컨트롤: '값' }, { output: out })).missing, []);
  assert.equal(await text(out), '갑 을 홍');
  assert.deepEqual(readFileSync(src), before);
});

test('바꾸기: 임시 표가 남으면 저장하지 않는다, 임시 폴더의 경로는 결과에 나오지 않는다', async () => {
  const src = await make('swap.docx', '갑 을');
  const before = readFileSync(src);
  dropToken = true;
  await assert.rejects(replaceText(src, SWAP), /저장하지 않았습니다/);
  assert.deepEqual(readFileSync(src), before);
  dropToken = false;
  const r = await replaceText(src, SWAP);
  assert.deepEqual([r.output, r.engine, r.counts], [src, 'word', [1, 1]]);
  assert.equal(await text(src), '을 갑');
});

test('변환: 메모가 든 .hwpx를 내장 엔진으로 .hwp로 바꾸면 빠진 메모를 알린다', async () => {
  globalThis.comOn = false;
  const src = await makeHwpx(tmp.path('memo.hwpx'), { extra: memo('확인 바람', '갑') });
  assert.match((await convertDocument(src, tmp.path('memo.hwp'))).note, /메모 1개/);
  assert.equal((await convertDocument(src, tmp.path('memo2.hwpx'))).note, undefined);
});
