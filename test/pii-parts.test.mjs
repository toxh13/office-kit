// 개인정보: 꾸러미(docx·pptx·xlsx)의 보이지 않는 부품까지 찾고 가린다 (src/core/ooxmlmask.mjs)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { maskDocument, scanDocument } from '../src/core/pii.mjs';
import { readDocument } from '../src/core/index.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { makeDocx, para, run, xmlProblems } from './helpers/ooxml.mjs';
import { fml, makeXlsx, num, row, str, table, zipPart } from './helpers/xlsx-raw.mjs';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relXml = (...list) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
  list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
const values = (r) => r.items.map((x) => x.value).sort();

/** 꾸러미 어디에든 남은 개인정보: 부품의 날 글(엔티티·%를 푼 것)과 태그를 뺀 글에서 찾는다. 안에 든 꾸러미도 */
async function leaks(buf, list, at = '') {
  const out = [];
  const z = await JSZip.loadAsync(buf);
  for (const f of Object.values(z.files)) {
    if (f.dir) continue;
    if (/\.(docx|xlsx|pptx)$/.test(f.name)) { out.push(...await leaks(await f.async('nodebuffer'), list, `${at}${f.name}/`)); continue; }
    const raw = (await f.async('string')).replace(/&#64;/g, '@').replace(/%40/g, '@');
    const bare = raw.replace(/<[^>]*>/g, '');
    for (const v of list) if (raw.includes(v) || bare.includes(v)) out.push(`${at}${f.name}: ${v}`);
  }
  return out;
}

test('xlsx: 링크·메모·머리글·수식·차트·속성·표 이름·피벗·안에 든 파일까지 찾고 가린다', async () => {
  const tmp = tempDir();
  try {
    const inner = await makeXlsx(tmp.path('inner.xlsx'), [{ name: '안', data: row(1, str('A1', '010-1111-0009')) }]);
    const src = await makeXlsx(tmp.path('a.xlsx'), [{ name: '명단',
      data: row(1, str('A1', '이름'), str('B1', '010-1111-0001'))
        + row(2, '<c r="A2" s="5"><v>1011110002</v></c>', '<c r="B2" t="str"><f>IF(1,"b2@example.com","")</f><v>b2@example.com</v></c>', '<c r="C2" t="str"><f>HYPERLINK("mailto:c2@example.com","메일")</f><v>메일</v></c>')
        + row(3, str('A3', '계좌번호'), num('B3', '11012345678901')) + row(4, fml('D4', 'A2+1', '1011110003', '')),
      after: '<dataValidations count="1"><dataValidation type="list" allowBlank="1" prompt="문의 010-1111-0004" sqref="D1"><formula1>"010-1111-0005,없음"</formula1></dataValidation></dataValidations>'
        + '<hyperlinks><hyperlink ref="A1" r:id="rId1" tooltip="tip@example.com"/><hyperlink ref="A3" r:id="rId2"/></hyperlinks><headerFooter><oddHeader>&amp;L담당 010-1111-0006</oddHeader></headerFooter>',
      rels: [['hyperlink', 'mailto:link%40example.com?subject=%ED%99%8D', true], ['hyperlink', 'tel:01011110007', true], ['comments', '../comments1.xml'], ['threadedComment', '../threadedComments/threadedComment1.xml']],
      tables: [table(1, '표1', 'A1:B2', ['이름', '010-1111-0001'])] }],
    { names: '<definedName name="담당">"dn@example.com"</definedName>', parts: {
      'xl/comments1.xml': '<comments xmlns="x"><authors><author>author@example.com</author></authors><commentList><comment ref="A1" authorId="0"><text><r><t>전화 010-11</t></r><r><rPr><b/></rPr><t>11-0008</t></r></text></comment></commentList></comments>',
      'xl/threadedComments/threadedComment1.xml': '<ThreadedComments xmlns="x"><threadedComment ref="A1" id="{1}"><text>thread@example.com</text></threadedComment></ThreadedComments>',
      'xl/persons/person.xml': '<personList xmlns="x"><person displayName="홍" id="{1}" userId="person@example.com" providerId="AD"/></personList>',
      'xl/charts/chart1.xml': '<c:chartSpace xmlns:c="c" xmlns:a="a"><c:tx><c:rich><a:p><a:r><a:t>chart@exa</a:t></a:r><a:r><a:t>mple.com</a:t></a:r></a:p></c:rich></c:tx><c:strCache><c:pt idx="0"><c:v>cache@example.com</c:v></c:pt></c:strCache></c:chartSpace>',
      'xl/pivotCache/pivotCacheDefinition1.xml': '<pivotCacheDefinition xmlns="x"><cacheFields><cacheField name="메일"><sharedItems><s v="pivot@example.com"/></sharedItems></cacheField></cacheFields></pivotCacheDefinition>',
      'xl/embeddings/Microsoft_Excel_Sheet1.xlsx': readFileSync(inner),
      'docProps/core.xml': '<cp:coreProperties xmlns:cp="c" xmlns:dc="d"><dc:creator>core@example.com</dc:creator></cp:coreProperties>',
    } });
    const want = ['01011110002', '010-1111-0001', '010-1111-0004', '010-1111-0005', '010-1111-0006', '01011110007', '010-1111-0008', '010-1111-0009', '11012345678901',
      ...['author', 'b2', 'c2', 'cache', 'chart', 'core', 'dn', 'link', 'person', 'pivot', 'thread', 'tip'].map((x) => `${x}@example.com`)].sort();
    assert.deepEqual(values(await scanDocument(src)), want);
    const r = await maskDocument(src, { output: tmp.path('b.xlsx') });
    assert.deepEqual(r.remaining, []);
    assert.deepEqual(await leaks(readFileSync(r.output), [...want, '1011110002', '1011110003']), []);
    assert.deepEqual(await xmlProblems(r.output), []);
    assert.deepEqual((await scanDocument(r.output)).items, []);
    const sheet = await zipPart(r.output, 'xl/worksheets/sheet1.xml');
    assert.match(sheet, /<c r="A2" s="5" t="inlineStr"><is><t[^>]*>010\*\*\*\*0002<\/t><\/is><\/c>/, '숫자로 든 번호는 가린 글로');
    assert.match(sheet, /<f>A2\+1<\/f><\/c>/, '옛 계산 결과는 비운다');
    assert.match(sheet, /<formula1>"010-\*\*\*\*-0005,없음"<\/formula1>/);
    assert.match(await zipPart(r.output, 'xl/tables/table1.xml'), /name="010-\*\*\*\*-0001"/);
    assert.match(await zipPart(r.output, 'xl/workbook.xml'), /fullCalcOnLoad="1"/);
    assert.match(await zipPart(r.output, 'xl/worksheets/_rels/sheet1.xml.rels'), /Target="mailto:li\*\*\*%40example\.com\?subject=%ED%99%8D"/);
    assert.ok(r.items.every((x) => x.count >= 1), JSON.stringify(r.items.filter((x) => !x.count)));
  } finally { tmp.cleanup(); }
});

test('docx: 링크·지운 글·필드·메모 쓴 사람·용어집·속성·미리 보기 그림까지 가린다', async () => {
  const tmp = tempDir();
  try {
    const del = (...t) => `<w:del w:id="1" w:author="del@example.com">${t.map((x) => `<w:r><w:delText>${x}</w:delText></w:r>`).join('')}</w:del>`;
    const src = await makeDocx(tmp.path('a.docx'), para(run('담당 '), del('010-22', '22-0001'), '<w:r><w:instrText> HYPERLINK "mailto:field@example.com" </w:instrText></w:r>', run('메일'))
      + '<w:sdt><w:sdtPr><w:alias w:val="alias@example.com"/></w:sdtPr></w:sdt>', { parts: {
      'word/glossary/document.xml': '<w:glossaryDocument xmlns:w="w"><w:p><w:r><w:t>gloss@example.com</w:t></w:r></w:p></w:glossaryDocument>',
      'customXml/item1.xml': '<root><phone>010-2222-0002</phone></root>',
      'docProps/thumbnail.jpeg': 'x',
    }, rels: [['glossaryDocument', 'glossary/document.xml']] });
    const z = await JSZip.loadAsync(readFileSync(src));
    z.file('word/_rels/document.xml.rels', relXml(['rId1', 'glossaryDocument', 'glossary/document.xml'], ['rId2', 'hyperlink', 'mailto:Rel@Example.com', true]));
    z.file('_rels/.rels', relXml(['rId1', 'officeDocument', 'word/document.xml'], ['rId2', 'metadata/thumbnail', 'docProps/thumbnail.jpeg']));
    const { writeFileSync } = await import('node:fs');
    writeFileSync(src, await z.generateAsync({ type: 'nodebuffer' }));
    const want = ['010-2222-0001', '010-2222-0002', 'Rel@Example.com', 'alias@example.com', 'del@example.com', 'field@example.com', 'gloss@example.com'];
    assert.deepEqual(values(await scanDocument(src)), want.sort());
    const r = await maskDocument(src, { output: tmp.path('b.docx') });
    assert.deepEqual(r.remaining, []);
    assert.deepEqual(await leaks(readFileSync(r.output), want), []);
    assert.deepEqual(await xmlProblems(r.output), []);
    const names = await zipPart(r.output);
    assert.ok(!names.includes('docProps/thumbnail.jpeg'));
    assert.doesNotMatch(await zipPart(r.output, '_rels/.rels'), /thumbnail/);
    assert.match((await readDocument(r.output)).text, /담당/);
  } finally { tmp.cleanup(); }
});

test('pptx: 노트·메모·링크·바탕·차트 자료까지, 고른 값만 가릴 때는 같은 번호의 다른 표기도', async () => {
  const tmp = tempDir();
  try {
    const P = 'xmlns:p="p" xmlns:a="a" xmlns:r="r"';
    const sp = (...t) => `<p:sp><p:nvSpPr><p:cNvPr id="2" name="x" descr="alt@example.com"/></p:nvSpPr><p:txBody><a:p>${t.map((x) => `<a:r><a:t>${x}</a:t></a:r>`).join('')}</a:p></p:txBody></p:sp>`;
    const slide = (x) => `<p:sld ${P}><p:cSld><p:spTree>${x}</p:spTree></p:cSld></p:sld>`;
    const z = new JSZip();
    z.file('_rels/.rels', relXml(['rId1', 'officeDocument', 'ppt/presentation.xml']));
    z.file('ppt/presentation.xml', `<p:presentation ${P}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>`);
    z.file('ppt/_rels/presentation.xml.rels', relXml(['rId1', 'slide', 'slides/slide1.xml']));
    z.file('ppt/slides/slide1.xml', slide(sp('문의 010-33', '33-0001')));
    z.file('ppt/slides/_rels/slide1.xml.rels', relXml(['rId1', 'notesSlide', '../notesSlides/notesSlide1.xml'], ['rId2', 'comments', '../comments/comment1.xml'], ['rId3', 'hyperlink', 'tel:+82-10-3333-0001', true]));
    z.file('ppt/notesSlides/notesSlide1.xml', slide(sp('노트 note@example.com')).replaceAll('p:sld', 'p:notes'));
    z.file('ppt/comments/comment1.xml', `<p:cmLst ${P}><p:cm authorId="0"><p:text>메모 010-3333-0002</p:text></p:cm></p:cmLst>`);
    z.file('ppt/slideMasters/slideMaster1.xml', slide(sp('master@example.com')));
    const { writeFileSync } = await import('node:fs');
    const src = tmp.path('a.pptx');
    writeFileSync(src, await z.generateAsync({ type: 'nodebuffer' }));
    const want = ['+82-10-3333-0001', '010-3333-0001', '010-3333-0002', 'alt@example.com', 'master@example.com', 'note@example.com'];
    assert.deepEqual(values(await scanDocument(src)), want);
    const r = await maskDocument(src, { output: tmp.path('b.pptx') });
    assert.deepEqual(r.remaining, []);
    assert.deepEqual(await leaks(readFileSync(r.output), want), []);
    const one = await maskDocument(src, { output: tmp.path('c.pptx'), values: ['010-3333-0001'] });
    assert.deepEqual(one.items.map((x) => x.value).sort(), ['+82-10-3333-0001', '010-3333-0001']);
    assert.deepEqual((await leaks(readFileSync(one.output), want)).sort(), want.slice(2).flatMap((v) => ({
      '010-3333-0002': ['ppt/comments/comment1.xml'], 'alt@example.com': ['ppt/slides/slide1.xml', 'ppt/notesSlides/notesSlide1.xml', 'ppt/slideMasters/slideMaster1.xml'],
      'master@example.com': ['ppt/slideMasters/slideMaster1.xml'], 'note@example.com': ['ppt/notesSlides/notesSlide1.xml'] }[v].map((f) => `${f}: ${v}`))).sort());
  } finally { tmp.cleanup(); }
});

test('가리지 못한 것은 어느 부품에 있는지 알린다: 시트 이름, OLE 개체', async () => {
  const tmp = tempDir();
  try {
    const src = await makeXlsx(tmp.path('a.xlsx'), [{ name: '010-4444-0001', data: row(1, str('A1', '메일 ole@example.com')) }],
      { parts: { 'xl/embeddings/oleObject1.bin': Buffer.concat([Buffer.from([1, 2, 3]), Buffer.from('ole@example.com', 'utf16le')]) } });
    const r = await maskDocument(src, { output: tmp.path('b.xlsx') });
    const left = Object.fromEntries(r.remaining.map((x) => [x.value, x.where]));
    assert.match(left['010-4444-0001'], /xl\/workbook\.xml/);
    assert.equal(left['ole@example.com'], 'xl/embeddings/oleObject1.bin');
    assert.match(await zipPart(r.output, 'xl/workbook.xml'), /name="010-4444-0001"/, '시트 이름에는 *를 쓸 수 없어 그대로 둔다');
  } finally { tmp.cleanup(); }
});

test('보이지 않는 부품의 번호·좌표를 개인정보로 잘못 찾지 않는다', async () => {
  const tmp = tempDir();
  try {
    const src = await makeXlsx(tmp.path('a.xlsx'), [{ name: '표', data: row(1, num('A1', '9001011234567'), num('B1', '45000.0101234567')) }], { parts: {
      'xl/drawings/drawing1.xml': '<xdr:wsDr xmlns:xdr="x"><xdr:from><xdr:colOff>9001011234567</xdr:colOff></xdr:from><xdr:ext cx="01012345678" cy="1"/><a:creationId id="{01012345-1234-4111-1111-111111111111}"/></xdr:wsDr>',
    } });
    assert.deepEqual(values(await scanDocument(src)), ['9001011234567'], '셀에 보이는 것만');
  } finally { tmp.cleanup(); }
});

test('큰 명단도 빠르게 가린다: 5천 줄, 번호·메일 만 개', async () => {
  const tmp = tempDir();
  try {
    const n = 5000;
    const src = await makeXlsx(tmp.path('a.xlsx'), [{ name: '명단', data: Array.from({ length: n }, (_, i) => row(i + 1, str(`A${i + 1}`, `010-1000-${String(i).padStart(4, '0')}`), str(`B${i + 1}`, `user${i}@example.com`))).join('') }]);
    const t = performance.now();
    const r = await maskDocument(src, { output: tmp.path('b.xlsx') });
    assert.equal(r.replaced, n * 2);
    assert.deepEqual(r.remaining, []);
    assert.ok(performance.now() - t < 10000, `${Math.round(performance.now() - t)}ms`);
  } finally { tmp.cleanup(); }
});
