// docx·pptx·xlsx 파일 엔진: 조각난 글·빈 요소·줄바꿈·제어 문자·글상자·부품 찾기
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createDocument, fillFields, listFields, readDocument, replaceText, setCells } from '../src/core/index.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { NS, editZip, makeDocx, para, partOf, run, xmlProblems } from './helpers/ooxml.mjs';

const tmp = tempDir('officekit-docxtext-');
after(() => tmp.cleanup());
const FILE = { engine: 'file' };
const textOf = async (p) => (await readDocument(p, FILE)).text;
const bodyOf = async (p) => (await partOf(p, 'word/document.xml')).replace(/^[\s\S]*<w:body>|<\/w:body>[\s\S]*$/g, '');

test('빈 글 요소(<w:t xml:space="preserve"/>, <w:t />)가 있어도 바꾼 docx가 깨지지 않는다', async () => {
  for (const [i, empty] of ['<w:t xml:space="preserve"/>', '<w:t />', '<w:t/>'].entries()) {
    const src = await makeDocx(tmp.path(`empty${i}.docx`), para(`<w:r>${empty}</w:r>`, run('갑 {{이름}}')) + para(run('갑')));
    assert.equal(await textOf(src), '갑 {{이름}}\n갑');
    const out = tmp.path(`empty${i}-out.docx`);
    assert.equal((await replaceText(src, [['갑', '을']], { output: out, ...FILE })).count, 2);
    assert.deepEqual(await xmlProblems(out), []);
    assert.equal(await textOf(out), '을 {{이름}}\n을');
    assert.equal((await replaceText(src, [['w:r', 'X']], { output: out, ...FILE })).count, 0, 'XML 이름을 글로 봄');
    assert.deepEqual((await listFields(src, FILE)).map((f) => f.name), ['이름']);
  }
});

test('빈 글 요소: pptx·xlsx', async () => {
  const p = tmp.path('e.pptx'); const x = tmp.path('e.xlsx');
  await createDocument(p, '# 갑 제목'); await createDocument(x, '| 갑 | b |');
  await editZip(p, p, { 'ppt/slides/slide1.xml': (s) => s.replace('<a:r>', '<a:r><a:rPr lang="ko-KR"/><a:t /></a:r><a:r>') });
  await editZip(x, x, { 'xl/sharedStrings.xml': (s) => s.replace('</sst>', '<si><r><t xml:space="preserve"/></r></si><si><t>끝</t></si></sst>') });
  for (const f of [p, x]) {
    assert.equal((await replaceText(f, [['갑', '을']], FILE)).count, 1);
    assert.deepEqual(await xmlProblems(f), []);
  }
});

test('넣는 글의 제어 문자는 빼고 줄바꿈은 줄바꿈으로 (docx·pptx·xlsx)', async () => {
  const value = '첫줄\v둘째\r\n셋째\x02\x00 & <끝>';
  const d = await makeDocx(tmp.path('nl.docx'), para('<w:r><w:rPr><w:b/></w:rPr><w:t>주소: {{주소}}</w:t></w:r>'));
  await fillFields(d, { 주소: value }, FILE);
  assert.deepEqual(await xmlProblems(d), []);
  assert.equal(await bodyOf(d), para('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">주소: 첫줄</w:t><w:br/><w:t xml:space="preserve">둘째</w:t><w:br/>'
    + '<w:t xml:space="preserve">셋째 &amp; &lt;끝&gt;</w:t></w:r>'));
  assert.equal(await textOf(d), '주소: 첫줄\n둘째\n셋째 & <끝>');

  const p = tmp.path('nl.pptx'); await createDocument(p, '# 제목\n{{주소}}');
  await fillFields(p, { 주소: value }, FILE);
  assert.deepEqual(await xmlProblems(p), []);
  assert.ok((await textOf(p)).includes('첫줄\n둘째\n셋째 & <끝>'));
  const slide = await partOf(p, 'ppt/slides/slide1.xml');
  assert.match(slide, /첫줄<\/a:t><\/a:r><a:br><a:rPr[\s\S]*?<\/a:br><a:r><a:rPr[\s\S]*?<a:t>둘째/);

  const x = tmp.path('nl.xlsx'); await createDocument(x, '| {{주소}} | b |');
  await fillFields(x, { 주소: value }, FILE);
  await setCells(x, { C1: value }, FILE);
  assert.deepEqual(await xmlProblems(x), []);
  assert.deepEqual((await readDocument(x, FILE)).sheets[0].rows[0], ['첫줄\n둘째\n셋째 & <끝>', 'b', '첫줄\n둘째\n셋째 & <끝>']);
});

test('탭·줄바꿈 너머로 이어 찾지 않는다', async () => {
  const src = await makeDocx(tmp.path('tab.docx'), para(run('수량 1'), '<w:r><w:tab/></w:r>', run('0원'), '<w:r><w:br/></w:r>', run('5개 1'), run('0원')));
  const r = await replaceText(src, [['10원', '20원']], FILE);
  assert.equal(r.count, 1);
  assert.equal(await textOf(src), '수량 1\t0원\n5개 20원');
});

test('글상자: 안의 표 앞뒤 글도 읽고, 옛 형식 사본(mc:Fallback)은 한 번만 센다', async () => {
  const tbl = `<w:tbl><w:tr><w:tc>${para(run('표칸'))}</w:tc></w:tr></w:tbl>`;
  const box = `<w:txbxContent>${para(run('상자1 갑'))}${tbl}${para(run('상자2'))}</w:txbxContent>`;
  const src = await makeDocx(tmp.path('box.docx'), para(run('앵커앞'), `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><wps:txbx>${box}</wps:txbx></mc:Choice>`
    + `<mc:Fallback><v:textbox>${box}</v:textbox></mc:Fallback></mc:AlternateContent></w:r>`, run('앵커뒤 갑')) + para(run('끝')));
  assert.equal(await textOf(src), '앵커앞\n상자1 갑\n표칸\n상자2\n앵커뒤 갑\n끝');
  assert.equal((await replaceText(src, [['갑', '을']], FILE)).count, 2);
  assert.ok(!(await bodyOf(src)).includes('갑'), '사본도 바꿔야 함');
});

test('본문·머리글 부품을 관계(_rels)로 찾는다', async () => {
  const src = await makeDocx(tmp.path('main2.docx'), para(run('본문 갑')), {
    main: 'word/document2.xml', rels: [['header', 'myhead.xml'], ['comments', '/word/comments.xml']],
    parts: { 'word/myhead.xml': `<w:hdr ${NS}>${para(run('머리 갑'))}</w:hdr>`, 'word/comments.xml': `<w:comments ${NS}><w:comment w:id="0">${para(run('메모 갑'))}</w:comment></w:comments>` },
  });
  const d = await readDocument(src, FILE);
  assert.equal(d.text, '본문 갑');
  assert.deepEqual(d.aside, [{ where: '머리글', text: '머리 갑' }, { where: '메모', text: '메모 갑' }]);
  assert.equal((await replaceText(src, [['갑', '을']], FILE)).count, 3);
  assert.equal(await textOf(src), '본문 을');
});
