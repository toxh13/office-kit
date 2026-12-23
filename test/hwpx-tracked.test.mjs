// 변경 추적이 든 HWPX: 엔진은 그 표시를 버리므로(지운 글이 되살아남) 저장을 거절한다. 바뀐 것이 없으면 파일을 다시 쓰지 않는다
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync, readFileSync, statSync, utimesSync } from 'node:fs';
import { join } from 'node:path';
import { createDocument, fillFields, Hwp, readDocument, replaceText } from '../src/core/index.mjs';
import { ROOT, tempDir } from './helpers/fixtures.mjs';
import { deleted, inserted, makeHwpx } from './helpers/hwpx.mjs';

const tmp = tempDir('officekit-tracked-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const REFUSE = /변경 추적.*한글에서.*적용하거나 취소/;
const make = (name, how) => makeHwpx(tmp.path(name), { body: `본문 {{이름}} ${how('추적글')}` });
const cli = (...args) => { const r = spawnSync(process.execPath, [join(ROOT, 'src', 'cli.mjs'), ...args], { encoding: 'utf8' }); return { code: r.status, text: r.stdout + r.stderr }; };

test('바꾸기·채우기·저장: 거절하고 파일은 그대로', async () => {
  for (const [name, how] of [['del.hwpx', deleted], ['ins.hwpx', inserted]]) {
    const src = await make(name, how);
    const before = readFileSync(src);
    const out = tmp.path(`out-${name}`);
    await assert.rejects(replaceText(src, [['본문', 'x']], FILE), REFUSE);
    await assert.rejects(replaceText(src, [['본문', 'x']], { ...FILE, output: out }), REFUSE);
    await assert.rejects(replaceText(src, [['본문', 'x']], { ...FILE, output: tmp.path('t.hwp') }), REFUSE);
    await assert.rejects(fillFields(src, { 이름: '홍' }, { ...FILE, output: out }), REFUSE);
    const h = Hwp.open(src);
    try { for (const e of ['hwp', 'hwpx', 'hwt']) assert.throws(() => h.save(tmp.path(`t.${e}`)), REFUSE); } finally { h.close(); }
    assert.ok(!existsSync(out) && !existsSync(tmp.path('t.hwp')));
    assert.deepEqual(readFileSync(src), before);
    assert.equal((await readDocument(src, FILE)).tracked, true);
  }
});

test('명령줄 edit도 거절', async () => {
  const src = await make('cli.hwpx', deleted);
  const before = readFileSync(src);
  const r = cli('edit', src, JSON.stringify([{ op: 'add_paragraph', text: 'x' }]));
  assert.notEqual(r.code, 0); assert.match(r.text, REFUSE);
  assert.deepEqual(readFileSync(src), before);
});

test('바뀐 것이 없으면 다시 쓰지 않는다 (다른 이름이면 그대로 복사)', async () => {
  for (const src of [await make('same.hwpx', deleted), await makeHwpx(tmp.path('plain.hwpx'))]) {
    const old = new Date('2020-01-02T03:04:05Z'); utimesSync(src, old, old);
    const before = readFileSync(src);
    const r = await replaceText(src, [['없는말', 'x']], FILE);
    assert.deepEqual([r.count, r.unchanged], [0, true]);
    assert.deepEqual((await fillFields(src, { 없는칸: 'x' }, FILE)).missing, ['없는칸']);
    const e = cli('edit', src, JSON.stringify([{ op: 'replace', find: '없는말', replace: 'x' }]));
    assert.equal(e.code, 0, e.text); assert.match(e.text, /바뀐 것이 없/);
    assert.equal(statSync(src).mtimeMs, old.getTime());
    await replaceText(src, [['없는말', 'x']], { ...FILE, output: `${src}.copy.hwpx` });
    assert.deepEqual(readFileSync(`${src}.copy.hwpx`), before);
  }
  for (const ext of ['docx', 'xlsx', 'pptx']) {
    const src = tmp.path(`same.${ext}`); const copy = tmp.path(`same2.${ext}`);
    await createDocument(src, '# 가\n나');
    const before = readFileSync(src);
    assert.equal((await replaceText(src, [['없는말', 'x']], FILE)).unchanged, true);
    await replaceText(src, [['없는말', 'x']], { ...FILE, output: copy });
    assert.deepEqual(readFileSync(copy), before); assert.deepEqual(readFileSync(src), before);
  }
});
