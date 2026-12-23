// officefile-atomic.test.mjs — 파일 엔진(docx/pptx/xlsx) 저장이 실패해도 원본은 그대로다.
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { chmodSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import { tempDir } from './helpers/fixtures.mjs';
import { csvCellValue, replaceInFile } from '../src/core/officefile.mjs';
import { writeFileAtomic } from '../src/core/atomic.mjs';
import { atomicWrite } from '../src/app/editor-window.mjs';

const tmp = tempDir('officekit-atomic-');
after(() => tmp.cleanup());

test('파일 엔진 저장이 실패해도 원본 docx는 그대로다', async () => {
  const src = tmp.path('원본.docx');
  writeFileSync(src, await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph({ children: [new TextRun('홍길동 안녕')] })] }] })));
  const out = tmp.path('결과.docx');
  writeFileSync(out, 'ORIGINAL-BYTES');
  chmodSync(out, 0o444);
  try {
    await assert.rejects(
      () => replaceInFile(src, 'docx', [['홍길동', '김철수']], out),
      (e) => /다른 프로그램|권한/.test(e.message) && e.message.includes('결과.docx') && Boolean(e.cause),
    );
  } finally { chmodSync(out, 0o666); }
  assert.equal(readFileSync(out, 'utf8'), 'ORIGINAL-BYTES');
  assert.deepEqual(readdirSync(tmp.dir).filter((f) => f.endsWith('.tmp')), []);
});

test('CSV를 엑셀로 바꿀 때 앞자리 0과 소수 끝자리는 문자열로 지킨다', () => {
  assert.equal(csvCellValue('01012345678'), '01012345678');
  assert.equal(csvCellValue('007'), '007');
  assert.equal(csvCellValue('1.50'), '1.50');
  assert.equal(csvCellValue('0'), 0);
  assert.equal(csvCellValue('-12'), -12);
  assert.equal(csvCellValue('3.14'), 3.14);
  assert.equal(csvCellValue('1234567890123456'), '1234567890123456');
  assert.equal(csvCellValue(''), '');
  assert.equal(csvCellValue('-0'), '-0');
});

// 덮어 복사가 도중에 끊기고(반만 쓰임) 이름 바꾸기도 안 되면, 새 내용은 임시 파일에만 남는다
const err = (code) => Object.assign(new Error(code), { code });
const temps = () => readdirSync(tmp.dir).filter((f) => f.endsWith('.tmp'));
for (const [name, write] of [['writeFileAtomic', async (...a) => writeFileAtomic(...a)], ['atomicWrite', atomicWrite]]) {
  test(`${name}: 도중에 끊겨 파일이 깨지면 새 내용을 담은 임시 파일을 남기고 자리를 알린다`, async () => {
    const path = tmp.path(`끊김-${name}.docx`);
    writeFileSync(path, 'ORIGINAL-BYTES');
    let caught;
    await assert.rejects(() => write(path, Buffer.from('NEW-CONTENT'), {
      retries: 0,
      copy: (_from, to) => { writeFileSync(to, 'NEW'); throw err('EIO'); },
      rename: () => { throw err('EPERM'); },
    }), (e) => { caught = e; return e.code === 'DAMAGED'; });
    assert.equal(readFileSync(caught.keptAt, 'utf8'), 'NEW-CONTENT');
    assert.ok(caught.message.includes(caught.keptAt));
    assert.equal(caught.cause.code, 'EIO');
    rmSync(caught.keptAt);
  });

  test(`${name}: 잠겨서 시작도 못 했으면 원본은 그대로이고 임시 파일도 남지 않는다`, async () => {
    const path = tmp.path(`잠김-${name}.docx`);
    writeFileSync(path, 'ORIGINAL-BYTES');
    const busy = () => { throw err('EBUSY'); };
    await assert.rejects(() => write(path, Buffer.from('NEW-CONTENT'), { retries: 0, copy: busy, rename: busy }), { code: 'EBUSY' });
    assert.equal(readFileSync(path, 'utf8'), 'ORIGINAL-BYTES');
    assert.deepEqual(temps(), []);
  });
}
