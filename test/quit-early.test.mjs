// 문서를 두 번 눌러 켜자마자 끝내기: 아직 못 연 시작 문서 때문에 앱이 되살아나지 않는다 (끝내기 시작 뒤에 온 문서만 다시 연다)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { createBlankDocument } from '../src/core/create.mjs';
import { bootApp, until } from './helpers/boot-app.mjs';

test('홈이 준비되기 전에 끝내면 시작 문서로 다시 켜지 않고, 끝내기 시작 뒤에 온 문서만 연다', async (t) => {
  const files = [];
  const app = await bootApp(async ({ docs }) => {
    for (const name of ['가.docx', '나.docx', '다.docx']) { files.push(join(docs, name)); await createBlankDocument(files.at(-1)); }
    return { argv: [files[0]] };
  }, { init: false });
  t.after(() => setTimeout(() => process.exit(process.exitCode ?? 0), 100).unref());
  const send = (p) => app.fake.app.emit('second-instance', {}, ['OfficeKit.exe', p], app.docs);
  send(files[1]); // 끝내기 전에 온 것
  assert.equal(app.editors().length, 0, '아직 열지 않았다');
  app.fake.app.quit();
  send(files[2]);
  assert.ok(await until(() => app.quitDone()));
  assert.deepEqual(app.relaunched, [{ args: [files[2]] }]);
});
