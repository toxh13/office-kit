// 압축을 풀면 터무니없이 커지는 파일, 너무 깊이 든 파일: 열지 않고 이름을 알린다. 큰 보통 문서는 그대로 된다
import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { deflateRawSync, deflateSync, gzipSync } from 'node:zlib';
import JSZip from 'jszip';
import { maskDocument, scanDocument } from '../src/core/pii.mjs';
import { excelEdit } from '../src/core/excel.mjs';
import { readDocument, replaceText, setCells } from '../src/core/index.mjs';
import { readCfb } from '../src/core/cfb.mjs';
import { Budget } from '../src/core/unpack.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { makeCfb } from './helpers/leaks.mjs';
import { makeDocx, para, run } from './helpers/ooxml.mjs';
import { makeXlsx, num, row, str } from './helpers/xlsx-raw.mjs';

const tmp = tempDir(); after(() => tmp.cleanup());
const PHONE = '010-1234-5678'; const MB = 1048576; let seq = 0;
const zipOf = async (parts) => { const z = new JSZip(); for (const [n, b] of Object.entries(parts)) z.file(n, b); return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }); };
const docx = async (parts, body = para(run(`전화 ${PHONE}`))) => { const p = tmp.path(`d${++seq}.docx`); await makeDocx(p, body); const z = await JSZip.loadAsync(readFileSync(p)); for (const [n, b] of Object.entries(parts)) z.file(n, b, { compression: n.endsWith('.mp4') ? 'STORE' : 'DEFLATE' }); writeFileSync(p, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })); return p; };
const part = async (file, name) => (await JSZip.loadAsync(readFileSync(file))).file(name).async('nodebuffer');
/** 찾기·가리기·다시 확인이 모두 names를 알리고, 본문은 가려진다 */
async function named(src, names, within = 20000) {
  const t = Date.now(); const out = src.replace(/(\.\w+)$/, '-m$1');
  const s = await scanDocument(src); const r = await maskDocument(src, { output: out });
  // 한도를 다 쓴 뒤의 것은 그 안을 보지 않고 바깥 이름으로 알린다
  for (const list of [s.uncheckedParts, r.uncheckedParts]) { assert.equal(list?.length, names.length, String(list)); for (const n of names) assert.ok(list.some((x) => n === x || n.startsWith(`${x}/`)), n); }
  assert.ok(s.items.some((x) => x.value === PHONE)); assert.ok(r.unchecked >= names.length && r.notes.some((n) => n.includes('확인하지 못했습니다'))); assert.deepEqual(r.remaining, []);
  assert.ok(Date.now() - t < within, `${Date.now() - t}ms`);
  return out;
}

test('두 겹으로 압축한 큰 파일 여럿, 3천 겹으로 겹친 zip', async () => {
  const two = await zipOf({ 'b.zip': await zipOf({ 'a.bin': Buffer.alloc(210 * MB) }) });
  const bombs = Object.fromEntries(Array.from({ length: 30 }, (_, i) => [`${i}.zip`, two]));
  await named(await docx({ 'word/embeddings/x.zip': await zipOf(bombs) }), Object.keys(bombs).map((n) => `word/embeddings/x.zip/${n}/b.zip/a.bin`).toSorted());
  let deep = Buffer.from(PHONE); for (let i = 0; i < 300; i++) deep = await zipOf({ 'n.zip': deep });
  await named(await docx({ 'word/embeddings/n.zip': deep }), [`word/embeddings/n.zip${'/n.zip'.repeat(8)}`]);
  // 여덟 겹까지는 연다
  let ok = Buffer.from(`전화 ${PHONE}`); for (let i = 0; i < 7; i++) ok = await zipOf({ 'n.txt': ok });
  const r = await maskDocument(await docx({ 'word/embeddings/n.zip': ok }), { output: tmp.path('ok-m.docx') });
  assert.deepEqual([r.items[0].count, r.unchecked, r.remaining], [2, undefined, []]);
});

test('머리글에 작게 적은 크기는 믿지 않는다', async () => {
  const src = await docx({ 'customXml/item1.xml': Buffer.alloc(210 * MB, 0x20) }); const b = readFileSync(src);
  for (let i = 0; (i = b.indexOf('customXml/item1.xml', i)) > 0; i++) for (const [sig, at] of [['504b0304', 30], ['504b0102', 46]]) if (b.subarray(i - at, i - at + 4).toString('hex') === sig) b.writeUInt32LE(100, i - at + (at === 30 ? 22 : 24));
  writeFileSync(src, b);
  const s = await scanDocument(src); assert.deepEqual(s.uncheckedParts, ['customXml/item1.xml']);
});

test('바깥 문서의 XML이 한도를 넘으면: 본문도 열지 않은 것으로 알리고, 읽기는 알아듣는 오류를 낸다', async () => {
  const src = await docx({}, para(run('12'.repeat(60))).repeat(1_300_000));
  const s = await scanDocument(src); assert.deepEqual([s.items, s.uncheckedParts, s.bodyUnchecked], [[], ['word/document.xml'], true]);
  const cli = await import('node:child_process').then((m) => m.spawnSync(process.execPath, ['src/cli.mjs', 'pii', src], { encoding: 'utf8', cwd: new URL('..', import.meta.url), env: { ...process.env, OFFICEKIT_USER_DATA: tmp.path('user') } }));
  assert.equal(cli.status, 1); assert.match(cli.stdout, /^본문을 확인하지 못했습니다/); assert.doesNotMatch(cli.stdout, /찾지 못했습니다/);
  await assert.rejects(maskDocument(src, { output: tmp.path('big-m.docx') }), { message: /^본문을 확인하지 못했습니다.*: word\/document\.xml/ });
  await assert.rejects(readDocument(src, { engine: 'file' }), (e) => e.code === 'TOO_BIG' && /너무 커서.*document\.xml/.test(e.message));
  // xlsx: 시트 하나만 넘친다 → 나머지는 가리고, 넘친 시트는 바이트 그대로 남기고 알린다
  const x = await makeXlsx(tmp.path('two.xlsx'), [{ name: 'A', data: row(1, str('A1', PHONE), num('B1', 1012345678)) }, { name: 'B', data: row(1, num('A1', '1'.repeat(90))).repeat(1_700_000) }]);
  const out = await named(x, ['xl/worksheets/sheet2.xml']);
  const again = await maskDocument(x, { output: out }); assert.equal(again.bodyUnchecked, true); assert.match(again.notes[0], /^본문을 확인하지 못했습니다/);
  assert.doesNotMatch((await part(out, 'xl/worksheets/sheet1.xml')).toString(), /1234-?5678/);
  await assert.rejects(setCells(x, { A1: 'x' }, { output: tmp.path('two-s.xlsx'), engine: 'file' }), { code: 'TOO_BIG' });
});

test('hwp: 풀면 너무 큰 스트림은 엔진에도 넘기지 않는다', async () => {
  const head = Buffer.alloc(256); head.write('HWP Document File'); head.writeUInt32LE(0x05010000, 32); head.writeUInt32LE(1, 36);
  const text = Buffer.from(`전화 ${PHONE}\r`, 'utf16le'); const rec = Buffer.alloc(4); rec.writeUInt32LE((67 | (text.length << 20)) >>> 0);
  const base = { FileHeader: head, DocInfo: deflateRawSync(Buffer.alloc(64)), 'BodyText/Section0': deflateRawSync(Buffer.concat([rec, text])) };
  for (const name of ['BodyText/Section1', 'BinData/BIN0001.png']) { const src = tmp.path(`h${++seq}.hwp`); writeFileSync(src, makeCfb({ ...base, [name]: deflateRawSync(Buffer.alloc(210 * MB)) })); await named(src, [name]); }
});

test('옛 .ppt의 개체, 같은 구역을 되풀이해 가리키는 복합 파일도 끝없이 풀지 않는다', async () => {
  const b = new Budget(0); assert.throws(() => b.inflate(deflateSync(Buffer.alloc(210 * MB)), false), { code: 'TOO_BIG' });
  const cfb = makeCfb(Object.fromEntries(Array.from({ length: 40 }, (_, i) => [`S${i}`, Buffer.alloc(100_000, 65)])));
  const at = []; for (let i = 0; (i = cfb.indexOf(Buffer.from('S\0', 'latin1'), i)) >= 0; i++) if (cfb[i + 66] === 2 && cfb.readUInt32LE(i + 120) === 100_000) at.push(i);
  assert.equal(readCfb(cfb).entries.filter((e) => e.type === 2).length, 40);
  for (const i of at) cfb.writeUInt32LE(cfb.readUInt32LE(at[0] + 116), i + 116);
  const fat = cfb.readUInt32LE(76); // 첫 스트림의 사슬 끝을 길게 이어 둔다
  const first = cfb.readUInt32LE(at[0] + 116); const total = cfb.length / 512 - 1; let n = 0;
  for (let s = first; s < total && n < 120; s++, n++) if ((s >> 7) === 0) cfb.writeUInt32LE(s + 1, (fat + 1) * 512 + (s & 127) * 4);
  assert.ok(at.length === 40); const t = Date.now(); try { readCfb(cfb); } catch (e) { assert.match(e.message, /깨져/); } assert.ok(Date.now() - t < 2000);
});

test('큰 보통 문서: 이미 압축된 동영상과 긴 본문은 그대로 된다', async () => {
  let s = 1; const video = Buffer.alloc(90 * MB); for (let i = 0; i < video.length; i += 4) video.writeUInt32LE(s = (s * 48271) % 2147483647, i); Buffer.from('00000018667479706d703432', 'hex').copy(video);
  const src = await docx({ 'word/media/a.mp4': video, 'word/media/b.mp4': video.subarray(5) }, para(run(`전화 ${PHONE}`)) + Array.from({ length: 150_000 }, (_, i) => para(run(`${i}번째 줄 금액 ${(i * 7919) % 100000}원`))).join(''));
  const r = await maskDocument(src, { output: tmp.path('v-m.docx') });
  assert.deepEqual([r.items.length, r.unchecked, r.remaining], [1, undefined, []]);
});

test('작은 파일에 든 긴 표(70MB)와 압축하지 않은 큰 그림 여럿도 보통 문서다', async () => {
  const long = await docx({}, para(run(`전화 ${PHONE}`)) + ' '.repeat(70 * MB)); assert.ok(readFileSync(long).length < MB);
  const s = await scanDocument(long); assert.deepEqual([s.items.length, s.uncheckedParts, s.bodyUnchecked], [1, undefined, undefined]);
  // 스캔한 쪽 12장. 이름만 그림인 zip·글은 여전히 연다
  const bmp = Buffer.alloc(18 * MB); bmp.write('BM'); bmp.writeUInt32LE(bmp.length, 2); bmp.write(PHONE, 200);
  const scans = Object.fromEntries(Array.from({ length: 12 }, (_, i) => [`word/media/image${i + 1}.bmp`, bmp]));
  const src = await docx({ ...scans, 'word/media/z.bmp': await zipOf({ 'a.txt': '전화 010-2222-3333' }), 'word/media/t.png': `전화 010-4444-5555${'가 '.repeat(100_000)}` });
  const f = await scanDocument(src); assert.deepEqual([f.items.map((x) => x.value).sort(), f.uncheckedParts], [[PHONE, '010-2222-3333', '010-4444-5555'], undefined]);
  const r = await maskDocument(src, { output: tmp.path('bmp-m.docx') });
  assert.equal(r.unchecked, undefined); assert.deepEqual(r.remaining.map((x) => x.value), [PHONE], '그림에 적힌 정보는 남은 것으로 알린다');
  assert.ok((await part(r.output, 'word/media/image12.bmp')).equals(bmp));
});

test('.gz: 그림(emz·wmz·svgz)이 아니면 열지 못한 것으로 알린다', async () => {
  const gz = gzipSync(Buffer.from(`전화 ${PHONE}`));
  await named(await docx({ 'word/embeddings/a.gz': gz, 'word/embeddings/oleObject1.bin': gz, 'word/media/image1.emz': gz, 'word/media/image2.svgz': gz }), ['word/embeddings/a.gz', 'word/embeddings/oleObject1.bin']);
});

test('다른 인코딩으로 적은 부품: 고치지 않으면 바이트 그대로, 고치면 UTF-8로 바르게', async () => {
  const xml = (label, text) => `<?xml version='1.0' encoding='${label}'?>\n<r a='1'><n>${text}</n></r>`;
  const eucGa = Buffer.from([0xb0, 0xa1]); const sjisA = Buffer.from([0x82, 0xa0]);
  const make = (tail) => ({
    'customXml/item1.xml': Buffer.concat([Buffer.from(xml('EUC-KR', '\0')), Buffer.alloc(0)]).toString('latin1').split('\0').flatMap((p, i) => (i ? [eucGa, Buffer.from(tail + p)] : [Buffer.from(p)])),
    'customXml/item2.xml': xml('Shift_JIS', '\0').split('\0').flatMap((p, i) => (i ? [sjisA, Buffer.from(tail + p)] : [Buffer.from(p)])),
    'customXml/item3.xml': [Buffer.from(`\ufeff${xml('UTF-16', `가${tail}`)}`, 'utf16le')],
    'customXml/item4.xml': [Buffer.from(xml('windows-1252', `\u00e9${tail}`), 'latin1')],
    'customXml/item5.xml': [Buffer.from(xml('UTF-8', `가${tail}`))],
  });
  const parts = (tail) => Object.fromEntries(Object.entries(make(tail)).map(([n, l]) => [n, Buffer.concat(l)]));
  const body = para(run('이름 홍길동')); const plain = parts(''); const src = await docx(plain, body); const out = tmp.path('enc.docx');
  await replaceText(src, [['홍길동', '김철수']], { output: out, engine: 'file' });
  for (const [n, b] of Object.entries(plain)) assert.ok((await part(out, n)).equals(b), n);
  // xlsx: 셀 쓰기와 편집
  const x = await makeXlsx(tmp.path('enc.xlsx'), [{ name: 'S', data: row(1, str('A1', '가')) }], { parts: plain });
  for (const [i, go] of [(o) => setCells(x, { A1: '나' }, { output: o, engine: 'file' }), (o) => excelEdit(x, [{ op: 'set_cells', cells: { A1: '나' } }], { output: o, engine: 'file' })].entries()) {
    const o = tmp.path(`enc${i}.xlsx`); await go(o); const z = await JSZip.loadAsync(readFileSync(o));
    for (const [n, b] of Object.entries(plain)) if (z.file(n)) assert.ok((await z.file(n).async('nodebuffer')).equals(b), `${i} ${n}`);
  }
  // 가리기: 걸린 부품만 다시 쓰고, 나머지 글자는 산다
  const m = tmp.path('enc-m.docx'); const hit = parts(` ${PHONE}`);
  const r = await maskDocument(await docx({ ...plain, 'customXml/item1.xml': hit['customXml/item1.xml'], 'customXml/item2.xml': hit['customXml/item2.xml'] }, body), { output: m });
  assert.deepEqual(r.remaining, []);
  for (const n of ['customXml/item3.xml', 'customXml/item4.xml', 'customXml/item5.xml']) assert.ok((await part(m, n)).equals(plain[n]), n);
  for (const [n, ch] of [['customXml/item1.xml', '가'], ['customXml/item2.xml', 'あ']]) { const t = (await part(m, n)).toString('utf8'); assert.match(t, /encoding=["']UTF-8["']/i); assert.ok(t.includes(`<n>${ch} 010-****-5678</n>`), t); }
});
