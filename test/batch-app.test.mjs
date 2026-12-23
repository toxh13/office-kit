// 한글 → HWPX 일괄 변환 (진짜 main.mjs + 가짜 electron): 저장 안 한 문서는 막고, 덮어쓰기 전의 파일은 버전으로 남긴다
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { createBlankDocument } from '../src/core/create.mjs';
import { bootApp, until } from './helpers/boot-app.mjs';

const SAMPLE = resolve(import.meta.dirname, '..', 'examples', '신청서.hwp');

test('일괄 변환: 편집 탭에 저장하지 않은 내용이 있는 문서는 막고, 덮어쓴 .hwpx는 버전으로 남긴다', async (t) => {
  let hwp; let out;
  const app = await bootApp(async ({ docs }) => {
    hwp = join(docs, '신청서.hwp');
    out = join(docs, '신청서.hwpx');
    copyFileSync(SAMPLE, hwp);
    await createBlankDocument(out);
    return { argv: [hwp] };
  });
  t.after(() => setTimeout(() => process.exit(process.exitCode ?? 0), 100).unref());
  const { fake, home } = app;
  const wc = await until(() => app.editors()[0]);
  const before = readFileSync(out);
  const start = () => fake.invokeFrom(home, 'batch:start', { inputs: [hwp], overwrite: true });
  fake.emit('editor:dirty', wc, true);
  let r = await start();
  assert.equal(r.ok, false);
  assert.equal(r.code, 'EDITOR_DIRTY');
  assert.match(r.error, /‘신청서\.hwp’에 저장하지 않은 내용이 있어요/);
  assert.deepEqual(readFileSync(out), before, '바꾸지 않았다');

  fake.emit('editor:dirty', wc, false);
  r = await start();
  assert.equal(r.ok, true, r.error);
  assert.equal(r.value.summary.fail, 0, JSON.stringify(r.value.results));
  assert.notDeepEqual(readFileSync(out), before);
  const versions = () => JSON.parse(readFileSync(join(app.ud, 'backups', 'index.json'), 'utf8')).filter((v) => v.source === out);
  assert.deepEqual(versions().map((v) => v.reason), ['batch']);
  assert.deepEqual(readFileSync(join(app.ud, 'backups', versions()[0].file)), before, '덮어쓰기 전 내용');

  // 버전을 남길 수 있는 수보다 많이 덮어쓰면 시작 전에 알린다 (화면이 고르는 칸에 보인다)
  const many = join(app.docs, '많이');
  mkdirSync(many);
  for (let i = 0; i < 503; i++) for (const ext of ['hwp', 'hwpx']) writeFileSync(join(many, `${i}.${ext}`), 'x');
  const scan = async (args) => (await fake.invokeFrom(home, 'batch:scan', { inputs: [many], ...args })).value;
  assert.equal((await scan({ overwrite: true })).lost, 3);
  assert.equal((await scan({ overwrite: false })).lost, 0);
  assert.equal((await scan({ overwrite: true, outDir: join(app.docs, '다른 곳') })).lost, 0, '덮어쓸 것이 없다');

  // 남기지 못하면 덮어쓰지 않는다
  writeFileSync(out, before);
  const index = join(app.ud, 'backups', 'index.json');
  rmSync(index); mkdirSync(index);
  r = await start();
  assert.equal(r.value.results[0].status, 'fail');
  assert.deepEqual(readFileSync(out), before);
});
