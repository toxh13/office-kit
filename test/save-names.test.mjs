// 저장: 아주 긴 파일 이름, 다른 이름으로 저장할 때 '웹에서 받은 파일' 표시, 임시 파일이 남지 않는지
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { createDocument, fillFields, readDocument, replaceText, setCells } from '../src/core/index.mjs';
import { tempDir } from './helpers/fixtures.mjs';

const tmp = tempDir('officekit-names-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const win = process.platform === 'win32';
const zoneOf = (p) => { try { return readFileSync(`${p}:Zone.Identifier`, 'utf8'); } catch { return ''; } };

test('이름이 아주 긴 파일도 그대로 저장된다', async () => {
  for (const ext of ['hwp', 'hwpx', 'docx', 'xlsx']) {
    const p = tmp.path(`${'a'.repeat(236)}.${ext}`);
    await createDocument(p, '가나 {{이름}}');
    const r = await replaceText(p, [['가나', '다라']], FILE);
    assert.equal(r.count, 1);
    assert.match((await readDocument(p, FILE)).text, /다라/);
  }
  assert.deepEqual(readdirSync(tmp.path('.')).filter((f) => f.endsWith('.tmp')), []);
});

test("다른 이름으로 저장해도 '웹에서 받은 파일' 표시가 이어진다", { skip: !win }, async () => {
  const mark = '[ZoneTransfer]\r\nZoneId=3\r\n';
  for (const ext of ['hwpx', 'docx', 'xlsx']) {
    const src = tmp.path(`web.${ext}`);
    await createDocument(src, '가나 {{이름}}');
    writeFileSync(`${src}:Zone.Identifier`, mark);
    const outs = ['r', 'f', 'n'].map((n) => tmp.path(`${n}.${ext}`));
    await replaceText(src, [['가나', '다라']], { ...FILE, output: outs[0] });
    await fillFields(src, { 이름: '홍' }, { ...FILE, output: outs[1] });
    await fillFields(src, { 없는칸: '홍' }, { ...FILE, output: outs[2] });
    if (ext === 'xlsx') { outs.push(tmp.path('c.xlsx')); await setCells(src, { B2: 1 }, { ...FILE, output: outs[3] }); }
    if (ext === 'hwpx') { outs.push(tmp.path('c.hwp')); await replaceText(src, [['가나', '다라']], { ...FILE, output: outs[3] }); }
    for (const o of outs) assert.equal(zoneOf(o), mark, o);
    await replaceText(src, [['가나', '다라']], FILE);
    assert.equal(zoneOf(src), mark);
  }
});
