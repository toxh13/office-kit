// 옛 형식에서 바꿔 연 문서를 닫기 확인창에서 새 이름으로 저장하면, 지난 세션에는 새 파일이 남는다 (마지막 창 닫기).
// 안 그러면 다음 시작이 원본을 다시 바꿔 열어 저장한 편집이 사라진 것처럼 보인다
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import { join } from 'node:path';
import { bootApp, put, until } from './helpers/boot-app.mjs';

test('마지막 창을 닫으며 새 형식으로 저장한 바꿔 연 문서: 지난 세션은 새 파일을 가리킨다', async (t) => {
  let csv;
  const app = await bootApp(async ({ base, docs }) => {
    csv = join(docs, '표.csv');
    put(csv, 'a,b\n1,2\n');
    const s = {
      v: 1, at: 1, explorer: false, finalized: true,
      windows: [{ bounds: null, maximized: false, active: 1, tabs: [{ type: 'editor', path: join(base, 'gone', '표.xlsx'), convertedFrom: csv }] }],
    };
    return { settings: { tabSession: s, lastTabSession: s } };
  });
  t.after(() => setTimeout(() => process.exit(process.exitCode ?? 0), 100).unref());
  const { fake } = app;
  const wc = await until(() => app.editors()[0]);
  const g = await fake.invoke(wc, 'editor:get-document');
  assert.equal(g.value?.convertedFrom, '표.csv', g.error);
  const target = join(app.docs, '표.xlsx');
  fake.replies.set(wc.id, true);
  fake.dialogAnswers.push(0);
  fake.saveDialogAnswers.push({ canceled: false, filePath: target });
  fake.commandAnswer = async (w) => (await fake.invoke(w, 'editor:save', new Uint8Array(g.value.bytes), { reason: 'user' })).ok;
  fake.windows.find((w) => w.contentView).close();
  assert.ok(await until(() => wc.isDestroyed() && app.settings().tabSession.finalized));
  assert.equal(existsSync(target), true);
  const tabs = app.settings().lastTabSession.windows.map((w) => w.tabs);
  assert.deepEqual(tabs, [[{ type: 'editor', path: target }]]);
});
