// 원고(마크다운)로 새 문서 만들기: 숫자처럼 보이는 글, 한 줄에 칸 여러 개, 빈 표·빈 원고, CP949 원고
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createBlankDocument, parseMarkdown } from '../src/core/create.mjs';
import { TEMPLATES } from '../src/core/templates.mjs';
import { createDocument, fillFields, listFields, readDocument } from '../src/core/index.mjs';
import { ROOT, tempDir } from './helpers/fixtures.mjs';
import { partOf, xmlProblems } from './helpers/ooxml.mjs';

const tmp = tempDir('officekit-manuscript-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const textOf = async (p) => (await readDocument(p, FILE)).text;
const cli = (...args) => execFileSync(process.execPath, [join(ROOT, 'src', 'cli.mjs'), ...args], { encoding: 'utf8' });

test('xlsx: 전화번호·우편번호·긴 번호는 글자로, 숫자는 숫자로', async () => {
  const p = tmp.path('num.xlsx');
  const cells = ['01012345678', '06234', '1234567890123456789', '1.50', '0x1F', 'Infinity', '1e5', '+82'];
  await createDocument(p, `| ${cells.join(' | ')} | 1200 | -3.5 |`);
  assert.deepEqual((await readDocument(p, FILE)).sheets[0].rows[0], [...cells, '1200', '-3.5']);
  const sheet = await partOf(p, 'xl/worksheets/sheet1.xml');
  assert.match(sheet, /<v>1200<\/v>/); assert.match(sheet, /<v>-3\.5<\/v>/);
});

test('한 줄에 {{칸}}이 여러 개면 이름이 섞이지 않고 모두 채워진다', async () => {
  for (const ext of ['hwpx', 'docx']) {
    const p = tmp.path(`two.${ext}`);
    await createDocument(p, '이름: {{이름}}  날짜: {{날짜}}\n{{부서}} {{직위}}\n연락처: {{전화}}');
    assert.deepEqual((await listFields(p, FILE)).map((f) => f.name).sort(), ['날짜', '부서', '이름', '전화', '직위'].sort());
    const r = await fillFields(p, { 이름: '홍', 날짜: '1일', 부서: '총무', 직위: '과장', 전화: '02' }, FILE);
    assert.deepEqual(r.missing, []);
    assert.equal(await textOf(p), '이름: 홍  날짜: 1일\n총무 과장\n연락처: 02');
  }
});

test('가운데 줄 안의 **굵게**: 별표가 문서에 남지 않는다 (기안문 서식)', async () => {
  assert.deepEqual(parseMarkdown('>> **기관명**'), [{ type: 'para', text: '기관명', center: true, bold: true }]);
  assert.deepEqual(parseMarkdown('>> 그냥 **일부** 굵게'), [{ type: 'para', text: '그냥 **일부** 굵게', center: true }]);
  for (const ext of ['hwpx', 'docx']) {
    const p = tmp.path(`draft.${ext}`);
    await createDocument(p, TEMPLATES.find((t) => t.id === 'draft').markdown);
    assert.ok(!(await textOf(p)).includes('**'));
  }
});

test('구분줄만 있는 표·빈 원고도 만들어진다', async () => {
  for (const ext of ['hwp', 'hwpx', 'docx', 'pptx', 'xlsx']) {
    const p = tmp.path(`empty.${ext}`);
    await createDocument(p, '글\n|---|---|\n끝');
    assert.match(await textOf(p), /글\s+끝/);
    await createDocument(p, '');
    await readDocument(p, FILE);
  }
});

test('원고·제목의 제어 문자', async () => {
  for (const ext of ['hwp', 'hwpx', 'docx', 'pptx', 'xlsx']) {
    const p = tmp.path(`ctl.${ext}`);
    await createDocument(p, '가\v나다라마바사아자차\r둘\x02\n| a\vb | c |');
    const t = await textOf(p);
    assert.match(t, /가\t?\n나다라마바사아자차\t?\n둘\t?\n/); assert.match(t, /a b/);
    if (!ext.startsWith('hwp')) assert.deepEqual(await xmlProblems(p), []);
    await createBlankDocument(p, { title: '제\v목\x01', overwrite: true });
    assert.ok((await textOf(p)).includes('제 목'));
  }
});

test('명령줄 new·fill: CP949로 저장한 원고와 값 파일', async () => {
  const md = tmp.path('cp949.md'); const out = tmp.path('cp949.docx'); const json = tmp.path('v.json');
  writeFileSync(md, Buffer.from('2320b0a1b3aa0a7b7bb0a17d7d0a', 'hex')); // '# 가나' / '{{가}}'
  cli('new', md, out);
  assert.equal((await textOf(out)).trim(), '가나\n{{가}}');
  writeFileSync(json, Buffer.from('7b22b0a1223a22b3aa227d', 'hex')); // {"가":"나"}
  cli('fill', out, json, '--engine', 'file');
  assert.equal((await textOf(out)).trim(), '가나\n나');
  assert.ok(readFileSync(out).length);
});
