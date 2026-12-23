// 끝내는 동안 탐색기에서 연 문서: 끝난 뒤 그 문서들로 다시 시작한다 (버리지 않는다)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { createBlankDocument } from '../src/core/create.mjs';
import { bootApp, until } from './helpers/boot-app.mjs';

test('끝내기 확인 중에 탐색기에서 연 문서들은 다시 시작해서 연다', async (t) => {
  const files = [];
  const app = await bootApp(async ({ docs }) => {
    for (const name of ['가.docx', '나.docx', '다 라.docx', '마.docx']) {
      files.push(join(docs, name));
      await createBlankDocument(files.at(-1));
    }
    return { argv: files.slice(0, 2) };
  });
  t.after(() => setTimeout(() => process.exit(process.exitCode ?? 0), 100).unref());
  const { fake } = app;
  assert.ok(await until(() => app.editors().length === 2), '명령줄의 파일을 모두 연다');
  const wc = app.editors()[0];
  assert.equal((await fake.invoke(wc, 'editor:get-document')).ok, true);
  fake.replies.set(wc.id, true);
  fake.dialogAnswers.push(0);
  fake.commandAnswer = async () => {
    for (const f of files.slice(2)) fake.app.emit('second-instance', {}, ['OfficeKit.exe', f], app.docs);
    return true;
  };
  fake.app.quit();
  assert.ok(await until(() => app.quitDone()));
  assert.deepEqual(app.relaunched, [{ args: files.slice(2) }]);
});
