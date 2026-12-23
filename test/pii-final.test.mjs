// 개인정보 가리기: 가렸다고 한 것이 파일 어디에도 남지 않는지 (한글의 미리 보기·속성·링크, csv 원문, 다시 계산되는 수식)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { deflateRawSync, inflateRawSync } from 'node:zlib';
import JSZip from 'jszip';
import { findPii, maskDocument, scanDocument } from '../src/core/pii.mjs';
import { readDocument } from '../src/core/index.mjs';
import { utf16Text } from '../src/core/csvtext.mjs';
import { readCfb, writeCfb } from '../src/core/cfb.mjs';
import { Hwp } from '../src/core/hwp.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { bookProblems, makeXlsx, num, row, str, zipPart } from './helpers/xlsx-raw.mjs';

const tmp = tempDir();
const PHONE = '010-1234-5678'; const MAIL = 'kim@corp.co.kr'; const AUTHOR = 'hong@corp.co.kr';

// ── 한글 ──

// 링크가 든 문서. 미리 보기 글과 만든 사람은 본문과 따로 저장돼 있다
async function hwpxDoc(name) {
  const f = tmp.path(name);
  const h = Hwp.create(); h.addParagraph(`메일 ${MAIL} 전화 ${PHONE}`); h.addParagraph('끝'); h.save(f); h.close();
  const z = await JSZip.loadAsync(readFileSync(f));
  let s = await z.file('Contents/section0.xml').async('string');
  s = s.replace(/<hp:t>메일/, `<hp:ctrl><hp:fieldBegin id="5" type="HYPERLINK" name="" editable="0" dirty="0" zorder="-1" fieldid="5"><hp:parameters cnt="2" name=""><hp:integerParam name="Prop">0</hp:integerParam><hp:stringParam name="Command">mailto:${MAIL};1;0;0;</hp:stringParam></hp:parameters></hp:fieldBegin></hp:ctrl><hp:t>메일`)
    .replace('5678</hp:t>', '5678</hp:t><hp:ctrl><hp:fieldEnd beginIDRef="5" fieldid="5"/></hp:ctrl>');
  z.file('Contents/section0.xml', s);
  const hpf = await z.file('Contents/content.hpf').async('string');
  z.file('Contents/content.hpf', hpf.replace(/(name="creator"[^>]*>)[^<]*/, `$1${AUTHOR}`).replace('<opf:manifest>', '<opf:manifest><opf:item id="image9" href="Preview/PrvImage.png" media-type="image/png"/>'));
  z.file('Preview/PrvText.txt', `메일 ${MAIL} 전화 ${PHONE}\r\n끝\r\n`);
  z.file('Preview/PrvImage.png', Buffer.from('89504e470d0a1a0a', 'hex'));
  z.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
  writeFileSync(f, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  return f;
}
// 압축을 풀어 모든 자리에서 찾는다 (제품 코드와 따로)
async function hwpxLeaks(f, list) {
  const z = await JSZip.loadAsync(readFileSync(f)); const out = [];
  for (const x of Object.values(z.files)) { const t = await x.async('string'); for (const v of list) if (t.includes(v)) out.push(`${x.name}: ${v}`); }
  return out;
}
function hwpLeaks(f, list) {
  const out = [];
  for (const e of readCfb(readFileSync(f)).entries.filter((x) => x.type === 2)) {
    const views = [e.data]; try { views.push(inflateRawSync(e.data)); } catch { /* 압축하지 않은 것 */ }
    for (const b of views) for (const t of [b.toString('latin1'), utf16Text(b), utf16Text(b, 1)]) for (const v of list) if (t.includes(v)) out.push(`${e.path}: ${v}`);
  }
  return [...new Set(out)];
}

test('hwpx: 본문 밖(미리 보기·만든 사람·링크 주소)까지 찾고 가린다', async () => {
  const src = await hwpxDoc('a.hwpx'); const out = tmp.path('a-m.hwpx');
  const scan = await scanDocument(src);
  assert.deepEqual(scan.items.map((x) => x.value).sort(), [PHONE, AUTHOR, MAIL].sort());
  assert.match(scan.items.find((x) => x.value === AUTHOR).where, /content\.hpf/);
  const r = await maskDocument(src, { output: out });
  assert.deepEqual(r.remaining, []);
  assert.deepEqual(await hwpxLeaks(out, [PHONE, MAIL, AUTHOR, '1234']), []);
  const z = await JSZip.loadAsync(readFileSync(out));
  assert.equal(Object.keys(z.files)[0], 'mimetype');
  assert.equal(z.file('Preview/PrvImage.png'), null, '첫 쪽 그림');
  assert.doesNotMatch(await z.file('Contents/content.hpf').async('string'), /PrvImage/);
  assert.match(await z.file('Preview/PrvText.txt').async('string'), /메일 ki\*+@corp\.co\.kr 전화 010-\*{4}-5678/);
  assert.match(await z.file('Contents/section0.xml').async('string'), /mailto:ki\*+@corp\.co\.kr;1;0;0;/);
  assert.equal(readFileSync(out).readUInt16LE(8), 0, 'mimetype은 압축하지 않는다');
  const h = Hwp.open(out); h.close();
});

test('hwpx: 고른 값만 가리면 나머지는 그대로, 고르지 않은 값은 남았다고 하지 않는다', async () => {
  const src = await hwpxDoc('b.hwpx'); const out = tmp.path('b-m.hwpx');
  const r = await maskDocument(src, { output: out, values: [MAIL] });
  assert.deepEqual(r.remaining, []);
  assert.deepEqual(await hwpxLeaks(out, [MAIL]), []);
  assert.ok((await hwpxLeaks(out, [PHONE])).length >= 1);
});

test('hwp: 미리 보기·만든 사람·링크 주소까지 찾고 가리고, 다시 열린다', async () => {
  const mid = Hwp.open(await hwpxDoc('c.hwpx')); const src = tmp.path('c.hwp'); mid.save(src); mid.close();
  // 문서 요약 정보에 만든 사람을 넣는다
  const cfb = readCfb(readFileSync(src));
  const info = cfb.entries.find((e) => /HwpSummaryInformation/.test(e.name));
  info.data = Buffer.concat([info.data, Buffer.from([0x1f, 0, 0, 0, AUTHOR.length + 1, 0, 0, 0]), Buffer.from(`${AUTHOR}\0`, 'utf16le')]);
  writeFileSync(src, writeCfb(cfb));
  assert.ok(hwpLeaks(src, [PHONE, MAIL, AUTHOR]).length >= 4, hwpLeaks(src, [PHONE, MAIL, AUTHOR]).join());
  const scan = await scanDocument(src);
  assert.deepEqual(scan.items.map((x) => x.value).sort(), [PHONE, AUTHOR, MAIL].sort());
  const out = tmp.path('c-m.hwp');
  const r = await maskDocument(src, { output: out });
  assert.deepEqual(r.remaining, []);
  assert.deepEqual(hwpLeaks(out, [PHONE, MAIL, AUTHOR]), []);
  const prv = readCfb(readFileSync(out)).entries.find((e) => e.name === 'PrvText').data.toString('utf16le');
  assert.match(prv, /메일 ki\*+@corp\.co\.kr 전화 010-\*{4}-5678/);
  const image = (f) => readCfb(readFileSync(f)).entries.find((e) => e.name === 'PrvImage').data;
  assert.ok(!image(out).equals(image(src)), '첫 쪽 그림'); assert.ok(image(out).length < 200);
  assert.match((await readDocument(out)).text, /메일 ki\*+@corp\.co\.kr 전화 010-\*{4}-5678\n끝/);
});

test('hwp·hwpx: 정체를 모르는 개체는 확인하지 못한 것으로, 글자가 보이면 남은 곳으로 알린다', async () => {
  const src = tmp.path('d.hwp'); const mid = Hwp.open(await hwpxDoc('d.hwpx')); mid.save(src); mid.close();
  const cfb = readCfb(readFileSync(src));
  const body = cfb.entries.find((e) => e.name === 'JScriptVersion'); cfb.dir.write('X', body.i * 128 + 26, 'utf16le'); // 모르는 이름
  const raw = Buffer.concat([Buffer.from([1, 2, 3, 0, 0, 7]), Buffer.from(PHONE, 'utf16le')]);
  body.data = deflateRawSync(raw); writeFileSync(src, writeCfb(cfb));
  const h = await maskDocument(src, { output: tmp.path('d-m.hwp') });
  assert.deepEqual([h.remaining, h.uncheckedParts, h.unchecked], [[], ['Scripts/JScriptVersioX'], 1]); // 길이가 그대로라 글자는 가렸다
  assert.ok(!inflateRawSync(readCfb(readFileSync(h.output)).entries.find((e) => e.path === 'Scripts/JScriptVersioX').data).includes(Buffer.from('1234', 'utf16le')));
  // hwpx
  const x = await hwpxDoc('e.hwpx'); const z = await JSZip.loadAsync(readFileSync(x));
  z.file('BinData/ole1.ole', raw); writeFileSync(x, await z.generateAsync({ type: 'nodebuffer' }));
  const r = await maskDocument(x, { output: tmp.path('e-m.hwpx') });
  assert.deepEqual([r.remaining.map((i) => [i.value, i.where]), r.uncheckedParts], [[[PHONE, 'BinData/ole1.ole']], ['BinData/ole1.ole']]);
});

test('cfb: 읽어서 그대로 다시 쓰면 내용이 같다 (큰 것·작은 것·빈 것)', async () => {
  const f = tmp.path('x.hwp'); const h = Hwp.create(); for (let i = 0; i < 300; i++) h.addParagraph(`${i}번 문단 ${Math.sin(i)}`); h.save(f); h.close();
  const cfb = readCfb(readFileSync(f));
  const big = cfb.entries.find((e) => e.name === 'PrvImage'); big.data = Buffer.alloc(9_000_000, 7);
  cfb.entries.find((e) => e.name === 'PrvText').data = Buffer.alloc(0);
  const again = readCfb(writeCfb(cfb));
  assert.deepEqual(again.entries.map((e) => [e.path, e.type, e.data?.length]), cfb.entries.map((e) => [e.path, e.type, e.data?.length]));
  assert.ok(again.entries.every((e, i) => !e.data || e.data.equals(cfb.entries[i].data)));
  writeFileSync(f, writeCfb(cfb));
  assert.match((await readDocument(f)).text, /299번 문단/);
});

test('utf16Text: 홀수 자리·홀수 길이도 죽지 않고 읽는다', () => {
  for (let k = 0; k < 20000; k++) {
    const b = Buffer.alloc(200 + (k % 3000), 65);
    assert.equal(utf16Text(b, 1).length, (b.length - 1) >> 1);
  }
  assert.equal(utf16Text(Buffer.alloc(1), 1), ''); assert.equal(utf16Text(Buffer.alloc(0), 1), '');
});

// ── csv ──

const enc = { utf8: (s) => Buffer.from(s), bom: (s) => Buffer.from(`\ufeff${s}`), u16: (s) => Buffer.from(`\ufeff${s}`, 'utf16le') };
// '홍,길동' 등 CP949 바이트
const CP949 = Buffer.concat([Buffer.from([0xc0, 0xcc, 0xb8, 0xa7]), Buffer.from(','), Buffer.from([0xc0, 0xfc, 0xc8, 0xad]), Buffer.from('\r\n'), Buffer.from([0xc8, 0xab, 0xb1, 0xe6, 0xb5, 0xbf]), Buffer.from(',01012345678\r\n00012,1.50\r\n')]);

test('csv: 가린 자리 말고는 한 바이트도 바뀌지 않는다 (인코딩·따옴표·줄 끝·앞자리 0)', async () => {
  const body = `이름;"전화";코드;금액\r\n"홍 ""길"" 동";"${PHONE}";00012;1.50\n김;01022223333;  7 ;"1;5"\r\n\r\n메일;a@b.co.kr;=1+1;`;
  const masked = body.replace(PHONE, '010-****-5678').replace('01022223333', '010****3333').replace('a@b.co.kr', 'a***@b.co.kr');
  for (const [name, f] of Object.entries(enc)) {
    const src = tmp.path(`${name}.csv`); const out = tmp.path(`${name}-m.csv`); writeFileSync(src, f(body));
    const r = await maskDocument(src, { output: out });
    assert.equal(r.engine, 'file'); assert.deepEqual(r.remaining, []); assert.equal(r.replaced, 3);
    assert.ok(readFileSync(out).equals(f(masked)), name);
  }
  const src = tmp.path('cp.csv'); const out = tmp.path('cp-m.csv'); writeFileSync(src, CP949);
  const r = await maskDocument(src, { output: out });
  assert.deepEqual(r.remaining, []);
  const want = Buffer.from(CP949); want.write('****', want.indexOf('01012345678') + 3, 'latin1');
  assert.ok(readFileSync(out).equals(want), 'cp949');
});

test('csv: 글자 방식을 모르는 파일은 가렸다고 하지 않고 거절한다', async () => {
  const src = tmp.path('w.csv'); writeFileSync(src, Buffer.concat([Buffer.from('caf\xe9 \xff\x20\x81', 'latin1'), Buffer.from(`,${PHONE}\n`)]));
  await assert.rejects(maskDocument(src, { output: tmp.path('w-m.csv') }), /인코딩|글자/);
});

// ── 다시 계산되는 수식 ──

test('xlsx: 결과가 개인정보인 수식은 가린 글로 바꾼다 (Excel이 다시 계산해도 나오지 않게)', async () => {
  const f = (r, body, v, attrs = '') => `<c r="${r}" t="str"${attrs}><f>${body}</f><v>${v}</v></c>`;
  const src = tmp.path('f.xlsx');
  await makeXlsx(src, [{ name: 'S', data: [
    row(1, num('A1', 1012345678), f('B1', 'TEXT(A1,"000-0000-0000")', PHONE), num('C1', 5)),
    row(2, str('A2', '1234'), str('B2', '5678'), f('C2', '"010-"&amp;A2&amp;"-"&amp;B2', PHONE)),
    row(3, '<c r="A3" t="str"><f t="shared" ref="A3:A5" si="0">B3&amp;""</f><v>010-1111-2222</v></c>', str('B3', '010-1111-2222')),
    row(4, '<c r="A4" t="str"><f t="shared" si="0"/><v>가</v></c>', str('B4', '가')),
    row(5, '<c r="A5" t="str"><f t="shared" si="0"/><v>나</v></c>', str('B5', '나')),
    row(6, '<c r="A6" t="str"><f t="array" ref="A6:A7">B6:B7&amp;""</f><v>다</v></c>', str('B6', '다')),
    row(7, '<c r="A7" t="str"><v>010-3333-4444</v></c>', str('B7', '010-3333-4444')),
    row(8, '<c r="A8"><f>C1*2</f><v>10</v></c>', '<c r="B8"><f>A1+0</f><v>1012345678</v></c>'),
  ].join('') }], {
    types: '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>',
    wbRels: '<Relationship Id="rIdc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>',
    parts: { 'xl/calcChain.xml': '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/><c r="C2"/><c r="A8"/></calcChain>' },
  });
  assert.deepEqual(await bookProblems(src), []);
  const out = tmp.path('f-m.xlsx');
  const r = await maskDocument(src, { output: out });
  assert.deepEqual(r.remaining, []);
  assert.deepEqual(await bookProblems(out), []);
  const xml = await zipPart(out, 'xl/worksheets/sheet1.xml');
  assert.doesNotMatch(xml, /TEXT\(A1|"010-"|1012345678/, '원래 번호가 든 수식·숫자');
  assert.match(xml, /<c r="B1"[^>]*t="inlineStr"[^>]*><is><t[^>]*>010-\*{4}-5678</);
  assert.match(xml, /<c r="A4"[^>]*><f>B4&amp;""<\/f>/, '함께 쓰던 수식은 칸마다 따로');
  assert.match(xml, /<c r="A5"[^>]*><f>B5&amp;""<\/f>/);
  assert.doesNotMatch(xml, /t="array"/); assert.match(xml, /<c r="A6"[^>]*><v>다<\/v>/);
  assert.match(xml, /<c r="A8"><f>C1\*2<\/f>/, '관계없는 수식은 그대로');
  assert.equal(r.formulas, 6);
  assert.ok(r.notes.some((n) => /수식 6칸/.test(n)), r.notes.join());
});

test('xlsx: 저장된 결과가 없는 수식은 확인하지 못했다고 알린다', async () => {
  const src = tmp.path('g.xlsx');
  await makeXlsx(src, [{ name: 'S', data: row(1, str('A1', PHONE), '<c r="B1"><f>A1&amp;""</f></c>') }]);
  const r = await maskDocument(src, { output: tmp.path('g-m.xlsx') });
  assert.equal(r.formulas ?? 0, 0);
  assert.ok(r.notes.some((n) => /수식 1칸/.test(n) && /확인/.test(n)), r.notes?.join());
});

// ── 13자리 번호 ──

test('날짜로 시작하는 13자리 주문번호는 주민등록번호로 보지 않는다', () => {
  const v = (t) => findPii(t).map((x) => x.value);
  assert.deepEqual(v('주문번호 2612233123456 접수'), []);
  assert.deepEqual(v('이름\t주문번호\n가\t2612233123456\n나\t2612243123457'), []);
  assert.deepEqual(v('송장번호: 2512231123457'), []);
  assert.deepEqual(v('자녀 2101013123456'), ['2101013123456'], '낱말이 없으면 그대로 찾는다');
  assert.deepEqual(v('주민등록번호 2101013123456'), ['2101013123456']);
  assert.deepEqual(v('주문번호\t주민번호\n2612233123456\t2101013123456'), ['2101013123456']);
  assert.deepEqual(v('주문번호 210101-3123456'), ['210101-3123456']);
});
