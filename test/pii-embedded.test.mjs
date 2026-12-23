// 개인정보 가리기: 문서 안에 든 문서·개체, 숫자로 저장된 사본(피벗·차트·외부 연결), 링크 표기, 숫자 경계
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { deflateRawSync, deflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { maskDocument, scanDocument } from '../src/core/pii.mjs';
import { readCfb, writeCfb } from '../src/core/cfb.mjs';
import { Hwp } from '../src/core/hwp.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { makeCfb, unpackAll } from './helpers/leaks.mjs';
import { makeDocx, para, run } from './helpers/ooxml.mjs';
import { bookProblems, makeXlsx, num, row, str } from './helpers/xlsx-raw.mjs';

const tmp = tempDir();
const PHONE = '010-1234-5678'; const RRN = '900101-1234567';
const NEEDLES = ['010-1234-5678', '1012345678', '900101-1234567', '9001011234567'];
const buf = readFileSync;
const xlsx = async (name = 'emb.xlsx') => { const f = tmp.path(name); await makeXlsx(f, [{ name: 'S', data: row(1, str('A1', PHONE), num('B1', 1012345678, 5), num('C1', 9001011234567, 2)) }]); return buf(f); };
const zipOf = async (parts) => { const z = new JSZip(); for (const [k, v] of Object.entries(parts)) z.file(k, v); return z.generateAsync({ type: 'nodebuffer' }); };
async function addTo(file, parts, out = file) {
  const z = await JSZip.loadAsync(buf(file));
  for (const [k, v] of Object.entries(parts)) z.file(k, v);
  writeFileSync(out, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  return out;
}
const docx = async (name) => makeDocx(tmp.path(name), para(run(`전화 ${PHONE} 번호 ${RRN}`))).then(() => tmp.path(name));
const mask = async (src, opts) => { const out = src.replace(/(\.\w+)$/, '-m$1'); return { out, r: await maskDocument(src, { output: out, ...opts }) }; };
const hwp = (name, text = `전화 ${PHONE} 번호 ${RRN}`) => { const f = tmp.path(name); const h = Hwp.create(); h.addParagraph(text); h.save(f); h.close(); return f; };

test('docx 안의 문서(xlsx·hwpx·OLE로 싼 xlsx·hwp·html·rtf·다른 인코딩의 XML)까지 가린다', async () => {
  const inner = await xlsx(); const ole = makeCfb({ '\u0001CompObj': Buffer.from('Package'), Package: inner });
  hwp('i.hwp'); hwp('i.hwpx');
  const native = (() => { const s = (t) => Buffer.from(`${t}\0`, 'latin1'); const body = Buffer.concat([Buffer.from([2, 0]), s('a.txt'), s('C:\\a.txt'), Buffer.from([0, 0, 3, 0, 6, 0, 0, 0]), s('a.txt'), Buffer.from([PHONE.length, 0, 0, 0]), Buffer.from(PHONE), Buffer.alloc(2)]); const n = Buffer.alloc(4); n.writeUInt32LE(body.length); return Buffer.concat([n, body]); })();
  const src = await addTo(await docx('a.docx'), {
    'word/embeddings/oleObject1.bin': ole, 'word/embeddings/oleObject2.bin': makeCfb({ '\u0001Ole10Native': native }),
    'word/embeddings/Sheet.xlsx': inner, 'word/embeddings/i.hwpx': buf(tmp.path('i.hwpx')), 'word/embeddings/i.hwp': buf(tmp.path('i.hwp')),
    'word/afchunk.html': `<html><meta charset="utf-8"><p title="${PHONE}">가 010-12<b>34</b>-5678 &#48;10-1234-5678 <a href="mailto:kim%40corp.co.kr">kim@corp.co.kr</a></p></html>`,
    'word/afchunk.rtf': `{\\rtf1\\ansi 010-1234{\\b -56}78\\par ${RRN}}`, 'word/a.txt': Buffer.from(`\ufeff번호 ${PHONE}`, 'utf16le'),
    'customXml/item1.xml': Buffer.from(`\ufeff<?xml version="1.0" encoding="UTF-16"?><a b="${PHONE}">${RRN}</a>`, 'utf16le'),
    'customXml/item2.xml': Buffer.concat([Buffer.from('<?xml version="1.0" encoding="euc-kr"?><a>'), Buffer.from([0xc0, 0xfc, 0xc8, 0xad]), Buffer.from(` ${PHONE}<!-- ${RRN} --></a>`)]),
  });
  const { out, r } = await mask(src);
  assert.deepEqual(r.remaining, []); assert.equal(r.unchecked ?? 0, 0, JSON.stringify(r.notes));
  const all = await unpackAll(buf(out));
  assert.deepEqual(all.filter((x) => [...NEEDLES, 'kim@corp', 'kim%40'].some((n) => x.text.includes(n))).map((x) => x.name), []);
  assert.ok(all.some((x) => /oleObject1\.bin\/Package\/xl\/worksheets/.test(x.name)), '개체 안의 표가 그대로 있다');
  assert.match(all.find((x) => x.name === 'word/afchunk.html').text, /가 010-\*\*<b>\*\*<\/b>-5678 010-\*{4}-5678|가 010-\*\*<b>\*\*<\/b>-5678 &#48;10-\*{4}-5678/);
  assert.match(all.find((x) => x.name === 'customXml/item2.xml').text, /<a>전화 010-\*{4}-5678<!-- 900101-1\*{6} --><\/a>/);
});

test('hwp·hwpx의 BinData 개체도 연다 (압축, 앞에 붙은 길이)', async () => {
  const inner = await xlsx();
  const src = hwp('b.hwp'); const cfb = readCfb(buf(src));
  const e = cfb.entries.find((x) => x.name === 'JScriptVersion'); // 폴더 구조를 새로 짜지 않고 있는 스트림을 빌린다
  const wrapped = makeCfb({ Package: inner }); const n = Buffer.alloc(4); n.writeUInt32LE(wrapped.length);
  e.data = deflateRawSync(Buffer.concat([n, wrapped])); writeFileSync(src, writeCfb(cfb));
  const a = await mask(src);
  assert.deepEqual([a.r.remaining, a.r.unchecked ?? 0], [[], 0]);
  assert.deepEqual((await unpackAll(buf(a.out))).filter((x) => NEEDLES.some((k) => x.text.includes(k))).map((x) => x.name), []);
  assert.ok((await unpackAll(buf(a.out))).some((x) => /JScriptVersion\/Package\/xl\/workbook/.test(x.name)));

  const x = await addTo((hwp('b.hwpx'), tmp.path('b.hwpx')), { 'BinData/ole1.OLE': wrapped, 'BinData/ole2.ole': Buffer.concat([Buffer.alloc(4), inner]) });
  const b = await mask(x);
  assert.deepEqual([b.r.remaining, b.r.unchecked ?? 0], [[], 0]);
  assert.deepEqual((await unpackAll(buf(b.out))).filter((y) => NEEDLES.some((k) => y.text.includes(k))).map((y) => y.name), []);
});

test('열지 못한 개체는 이름과 수를 알리고, 그림·글꼴·프린터 설정은 말하지 않는다', async () => {
  const png = Buffer.from('89504e470d0a1a0a0000', 'hex');
  const src = await addTo(await docx('c.docx'), {
    'word/embeddings/a.xlsb': await zipOf({ 'xl/workbook.bin': Buffer.from([1, 2, 3]), 'xl/worksheets/sheet1.bin': Buffer.from([4, 5, 0, 1]) }),
    'word/embeddings/oleObject3.bin': makeCfb({ EncryptedPackage: Buffer.from([9, 8, 7, 0, 1, 2, 3, 4, 5, 6]) }),
    'word/vbaProject.bin': makeCfb({ 'VBA/dir': Buffer.from([1, 2, 0, 3]) }), 'word/x.pdf': Buffer.from('%PDF-1.4\n\x01\x02\x00', 'latin1'),
    'word/media/image1.png': png, 'word/fonts/font1.odttf': Buffer.from([1, 0, 2]), 'word/printerSettings/printerSettings1.bin': Buffer.from([1, 0, 2, 0]), 'word/media/i.emf': Buffer.from([1, 0, 0, 0, 9]),
  });
  const { r } = await mask(src);
  assert.deepEqual(r.remaining, []);
  assert.deepEqual([...r.uncheckedParts].sort(), ['word/embeddings/a.xlsb', 'word/embeddings/oleObject3.bin', 'word/vbaProject.bin', 'word/x.pdf']);
  assert.equal(r.unchecked, 4);
  assert.ok(r.notes.some((n) => /4개/.test(n) && /a\.xlsb/.test(n) && /확인하지 못/.test(n)), r.notes.join());
  assert.deepEqual([...(await scanDocument(src)).uncheckedParts].sort(), [...r.uncheckedParts].sort());
  // 열지 못한 개체에 글자 그대로 보이면 남은 곳으로도 알린다
  const bin = await addTo(await docx('c2.docx'), { 'word/embeddings/z.bin': Buffer.concat([Buffer.from([0, 1, 2]), Buffer.from(PHONE, 'utf16le')]) });
  const z = await mask(bin);
  assert.deepEqual(z.r.remaining.map((i) => [i.value, i.where]), [[PHONE, 'word/embeddings/z.bin']]);
  // 모르는 머리글 뒤에 붙은 꾸러미는 고치지 않고 알린다
  const t = await mask(await addTo(await docx('c3.docx'), { 'word/embeddings/t.bin': Buffer.concat([Buffer.alloc(8), await zipOf({ 'a.txt': PHONE })]) }));
  assert.deepEqual([t.r.remaining.map((i) => [i.value, i.where]), t.r.uncheckedParts], [[[PHONE, 'word/embeddings/t.bin, word/embeddings/t.bin/a.txt']], ['word/embeddings/t.bin']]);
});

test('xlsx: 피벗·차트·외부 연결에 숫자로 저장된 사본과 수식 속 숫자도 가린다', async () => {
  const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const src = tmp.path('p.xlsx');
  await makeXlsx(src, [{ name: 'S', data: row(1, str('A1', '전화'), str('B1', '주민')) + row(2, num('A2', 1012345678, 5), num('B2', 9001011234567, 2), '<c r="C2"><f>IF(A3=1012345678,1,0)</f><v>0</v></c>') + row(3, num('A3', 5), num('B3', 6)),
    after: '<autoFilter ref="A1:B3"><filterColumn colId="0"><filters><filter val="01012345678"/></filters></filterColumn></autoFilter>' }], { parts: {
    'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition xmlns="${M}" recordCount="2"><cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="S"/></cacheSource><cacheFields count="2"><cacheField name="전화" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="0" maxValue="1012345678" count="2"><n v="1012345678"/><n v="0"/></sharedItems></cacheField><cacheField name="주민" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="6" maxValue="9001011234567"/></cacheField></cacheFields></pivotCacheDefinition>`,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>',
    'xl/pivotCache/pivotCacheRecords1.xml': `<pivotCacheRecords xmlns="${M}" count="2"><r><x v="0"/><n v="9001011234567"/></r><r><x v="1"/><n v="6"/></r></pivotCacheRecords>`,
    'xl/charts/chart1.xml': '<c:chartSpace xmlns:c="c"><c:numCache><c:pt idx="0"><c:v>1012345678</c:v></c:pt><c:pt idx="1"><c:v>9.001011234567E12</c:v></c:pt></c:numCache><c:strCache><c:pt idx="0"><c:v>01012345678</c:v></c:pt></c:strCache></c:chartSpace>',
    'xl/externalLinks/externalLink1.xml': `<externalLink xmlns="${M}"><externalBook><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>1012345678</v></cell><cell r="B1" t="str"><v>01012345678</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`,
  } });
  const { out, r } = await mask(src);
  assert.deepEqual(r.remaining, []); assert.deepEqual(await bookProblems(out), []);
  const all = await unpackAll(buf(out)); const part = (n) => all.find((x) => x.name === n).text;
  assert.deepEqual(all.filter((x) => [...NEEDLES, '9.0010112'].some((n) => x.text.includes(n))).map((x) => x.name), []);
  const def = part('xl/pivotCache/pivotCacheDefinition1.xml');
  assert.match(def, /<n v="1"\/><n v="0"\/>/, '공유 항목은 서로 달라야 한다'); assert.match(def, /minValue="0" maxValue="1"/); assert.match(def, /minValue="0" maxValue="6"/); assert.match(def, /refreshOnLoad="1"/);
  assert.match(part('xl/pivotCache/pivotCacheRecords1.xml'), /<x v="0"\/><n v="0"\/>/);
  assert.match(part('xl/charts/chart1.xml'), /<c:v>0<\/c:v>.*<c:v>0<\/c:v>.*<c:strCache>.*<c:v>010\*{4}5678<\/c:v>/);
  assert.match(part('xl/externalLinks/externalLink1.xml'), /<cell r="A1"><v>0<\/v><\/cell><cell r="B1" t="str"><v>010\*{4}5678</);
  assert.match(part('xl/worksheets/sheet1.xml'), /IF\(A3=0,1,0\)/); assert.match(part('xl/worksheets/sheet1.xml'), /<filter val="010\*{4}5678"/);
});

test('Word 필드의 %40 메일 주소, 줄바꿈 없는 하이픈으로 나뉜 번호', async () => {
  const src = tmp.path('f.docx');
  await makeDocx(src, para(run('메일 kim@corp.co.kr'), '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "mailto:kim%40corp.co.kr" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
    + para('<w:r><w:t>010</w:t><w:noBreakHyphen/><w:t>1234</w:t><w:noBreakHyphen/><w:t>5678</w:t></w:r>') + para(run(PHONE)));
  const { out, r } = await mask(src);
  assert.deepEqual(r.remaining, []);
  const xml = (await unpackAll(buf(out))).find((x) => x.name === 'word/document.xml').text;
  assert.doesNotMatch(xml, /kim|1234/); assert.match(xml, /mailto:ki\*+%40corp\.co\.kr/);
});

test('hwp·hwpx: 더 긴 번호의 일부는 바꾸지 않고, 나머지 내용은 원래 파일 그대로다', async () => {
  for (const ext of ['hwp', 'hwpx']) {
    const src = hwp(`n.${ext}`, `가 ${PHONE} 나 9010-1234-56789 다 9010-1234-5678 ${'가'.repeat(60)}`);
    const { out, r } = await mask(src);
    assert.deepEqual(r.remaining, []);
    const h = Hwp.open(out); const text = h.text?.() ?? ''; h.close();
    const { readDocument } = await import('../src/core/index.mjs');
    const t = text || (await readDocument(out)).text;
    assert.match(t, /가 010-\*{4}-5678 나 9010-1234-56789 다 9010-1234-5678 가/);
  }
});

test('옛 .ppt: 압축돼 든 개체 안까지 확인하고, 가리지 못한 개체는 이름을 알린다', async () => {
  const PHONE = '010-1234-5678'; const { checkFile } = await import('../src/core/ooxmlmask.mjs');
  const rec = (type, body, inst = 0) => { const h = Buffer.alloc(8); h.writeUInt16LE(inst << 4, 0); h.writeUInt16LE(type, 2); h.writeUInt32LE(body.length, 4); return Buffer.concat([h, body]); };
  const inner = (text) => makeCfb({ CONTENTS: Buffer.from(text.repeat(40), 'utf16le') });
  const packed = (b) => { const n = Buffer.alloc(4); n.writeUInt32LE(b.length); return Buffer.concat([n, deflateSync(b)]); };
  const src = tmp.path('old.ppt');
  writeFileSync(src, makeCfb({ 'PowerPoint Document': Buffer.concat([rec(0x03e8, Buffer.alloc(30)), rec(0x1011, packed(inner(`전화 ${PHONE} `)), 1), rec(0x1011, inner('번호 없음 ')), rec(0x1011, Buffer.from('깨진 압축'), 1)]) }));
  const r = await checkFile(src, [[PHONE, 'x']]);
  assert.deepEqual(r.left.get(PHONE), ['PowerPoint Document/object1/CONTENTS']);
  for (const n of [1, 2, 3]) assert.ok(r.unread.includes(`PowerPoint Document/object${n}`), `object${n}: ${r.unread}`);
  writeFileSync(src, makeCfb({ 'PowerPoint Document': rec(0x03e8, Buffer.alloc(5000)) }));
  assert.deepEqual((await checkFile(src, [])).unread, [], '든 개체가 없으면 알리지 않는다');
});
