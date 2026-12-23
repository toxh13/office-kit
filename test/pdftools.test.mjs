// PDF 도구 (src/core/pdftools.mjs)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PDFDocument, PDFHexString, PDFName, PDFRawStream, PDFString, decodePDFRawStream } from 'pdf-lib';
import { parsePages, mergePdfs, extractPages, deletePages, rotatePages, pdfPageCount } from '../src/core/pdftools.mjs';
import { readPdf } from '../src/core/pdffile.mjs';
import { ROOT } from './helpers/fixtures.mjs';

const SAMPLE = join(ROOT, 'test', 'fixtures', 'pdf', '신청서.pdf'); // 2쪽

async function blankPdf(path, n) {
  const d = await PDFDocument.create();
  for (let i = 0; i < n; i++) d.addPage([300 + i, 400]); // 쪽마다 너비가 달라 순서를 알 수 있다
  writeFileSync(path, await d.save());
}
const widths = async (p) => (await PDFDocument.load(readFileSync(p))).getPages().map((x) => Math.round(x.getWidth()));

test('parsePages: 범위·낱쪽·끝까지·전체, 틀리면 한국어 오류', () => {
  assert.deepEqual(parsePages('1-3,5', 6), [0, 1, 2, 4]);
  assert.deepEqual(parsePages('5-', 6), [4, 5]);
  assert.deepEqual(parsePages('-2', 6), [0, 1]);
  assert.deepEqual(parsePages('', 3), [0, 1, 2]);
  assert.deepEqual(parsePages('전체', 2), [0, 1]);
  assert.deepEqual(parsePages('3-1', 3), [2, 1, 0], '거꾸로 적으면 거꾸로');
  assert.deepEqual(parsePages(' 2 쪽 ', 3), [1]);
  assert.throws(() => parsePages('7', 6), /범위를 벗어났습니다/);
  assert.throws(() => parsePages('a-b', 6), /알아볼 수 없습니다/);
});

/** 3쪽: 쪽마다 입력 칸·글, 책갈피 3개, 제목. 1쪽에는 3쪽으로 가는 링크 */
async function richPdf(path) {
  const d = await PDFDocument.create();
  d.setTitle('계약서'); d.setAuthor('김담당');
  const ctx = d.context;
  const pages = [0, 1, 2].map((i) => d.addPage([300 + i, 400]));
  pages.forEach((p, i) => {
    p.drawText(`PAGE-${i + 1}-SECRET`, { x: 20, y: 300 });
    const f = d.getForm().createTextField(`칸${i + 1}`);
    f.setText(String(i + 1)); f.addToPage(p, { x: 20, y: 100, width: 100, height: 20 });
  });
  pages[0].node.addAnnot(ctx.register(ctx.obj({ Type: 'Annot', Subtype: 'Link', Rect: [0, 0, 9, 9], Dest: [pages[2].ref, 'Fit'] })));
  const root = ctx.nextRef(); const items = pages.map(() => ctx.nextRef());
  items.forEach((ref, i) => ctx.assign(ref, ctx.obj({ Title: PDFHexString.fromText(`장 ${i + 1}`), Parent: root, Dest: [pages[i].ref, 'Fit'],
    ...(i ? { Prev: items[i - 1] } : {}), ...(items[i + 1] ? { Next: items[i + 1] } : {}) })));
  ctx.assign(root, ctx.obj({ Type: 'Outlines', First: items[0], Last: items[2], Count: 3 }));
  d.catalog.set(PDFName.of('Outlines'), root);
  writeFileSync(path, await d.save({ useObjectStreams: false }));
}
function outlineOf(d) {
  const out = [];
  const root = d.catalog.lookup(PDFName.of('Outlines'));
  for (let x = root?.lookup(PDFName.of('First')); x; x = x.lookup(PDFName.of('Next'))) out.push([x.lookup(PDFName.of('Title')).decodeText(), d.getPages().findIndex((p) => p.ref === x.lookup(PDFName.of('Dest'))?.get(0)) + 1]);
  return out;
}

test('쪽을 지워도 입력 칸·책갈피·제목은 남고, 지운 쪽의 글은 파일에 남지 않는다', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'officekit-pdft-'));
  try {
    const a = join(dir, 'a.pdf'); await richPdf(a);
    const r = await deletePages(a, '2-3', join(dir, '지운.pdf'));
    assert.deepEqual([r.pages, r.notes], [1, []]);
    const one = await PDFDocument.load(readFileSync(r.output), { updateMetadata: false });
    assert.deepEqual([one.getTitle(), one.getAuthor()], ['계약서', '김담당']);
    assert.deepEqual(one.getForm().getFields().map((f) => [f.getName(), f.getText()]), [['칸1', '1']]);
    assert.deepEqual(outlineOf(one), [['장 1', 1]]);
    const pageObjects = one.context.enumerateIndirectObjects().filter(([, o]) => String(o.get?.(PDFName.of('Type'))) === '/Page');
    assert.equal(pageObjects.length, 1, '지운 쪽은 파일 안에도 없다');
    assert.doesNotMatch((await readPdf(r.output)).text, /PAGE-[23]/);

    const mid = await deletePages(a, '2', join(dir, '가운데.pdf'));
    const two = await PDFDocument.load(readFileSync(mid.output), { updateMetadata: false });
    assert.deepEqual(outlineOf(two), [['장 1', 1], ['장 3', 2]]);
    assert.equal(two.catalog.lookup(PDFName.of('Outlines')).lookup(PDFName.of('Count')).asNumber(), 2);
    assert.deepEqual(two.getForm().getFields().map((f) => f.getName()), ['칸1', '칸3']);
  } finally { rmSync(dir, { recursive: true, force: true, maxRetries: 5 }); }
});

test('합치기·뽑기: 첫 파일의 제목을 잇고, 빠진 입력 칸·책갈피는 알린다', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'officekit-pdft-'));
  try {
    const a = join(dir, 'a.pdf'); const b = join(dir, 'b.pdf');
    await richPdf(a); await blankPdf(b, 1);
    for (const r of [await mergePdfs([a, b], join(dir, '합친.pdf')), await extractPages(a, '1-2', join(dir, '뽑은.pdf'))]) {
      assert.equal((await PDFDocument.load(readFileSync(r.output))).getTitle(), '계약서');
      assert.match(r.notes.at(-1), /책갈피/);
      assert.equal(r.notes.some((n) => /입력 칸/.test(n)), /합친/.test(r.output), '뽑기는 입력 칸이 남는다');
    }
    assert.deepEqual((await extractPages(b, '1', join(dir, 'c.pdf'))).notes, []);
    for (const spec of ['', '  ', undefined, ',']) {
      await assert.rejects(extractPages(a, spec, join(dir, 'd.pdf')), /쪽을 하나 이상 골라 주세요/);
      await assert.rejects(deletePages(a, spec, join(dir, 'd.pdf')), /쪽을 하나 이상 골라 주세요/);
    }
  } finally { rmSync(dir, { recursive: true, force: true, maxRetries: 5 }); }
});

// 파일 안에 든 모든 글 (쪽 내용·입력값·책갈피·속성)
async function insides(file) {
  const d = await PDFDocument.load(readFileSync(file), { updateMetadata: false }); const out = [];
  const hex = (s) => s.replace(/<([0-9A-Fa-f\s]+)>/g, (_m, h) => Buffer.from(h.replace(/\s/g, ''), 'hex').toString('latin1'));
  const see = (o) => {
    if (o instanceof PDFHexString || o instanceof PDFString) out.push(o.decodeText());
    else if (o instanceof PDFRawStream) { try { out.push(hex(Buffer.from(decodePDFRawStream(o).decode()).toString('latin1'))); } catch { /* 그림 */ } see(o.dict); } else if (o?.entries) for (const [, v] of o.entries()) see(v);
    else if (o?.asArray) o.asArray().forEach(see);
  };
  for (const [, o] of d.context.enumerateIndirectObjects()) see(o);
  return { d, text: out.join('\n'), pages: d.context.enumerateIndirectObjects().filter(([, o]) => String(o.get?.(PDFName.of('Type'))) === '/Page').length };
}

test('쪽 뽑기: 고르지 않은 쪽의 글·입력값·책갈피·링크는 파일에 남지 않는다', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'officekit-pdft-'));
  try {
    const a = join(dir, 'a.pdf'); await richPdf(a);
    // 1쪽과 3쪽이 함께 쓰는 입력 칸, 3쪽에만 있는 값
    const src = await PDFDocument.load(readFileSync(a), { updateMetadata: false }); const [p1, , p3] = src.getPages();
    const both = src.getForm().createTextField('같이'); both.setText('SHARED'); both.addToPage(p1, { x: 10, y: 10, width: 60, height: 20 }); both.addToPage(p3, { x: 10, y: 10, width: 60, height: 20 });
    src.getForm().getTextField('칸3').setText('ONLY-THIRD');
    writeFileSync(a, await src.save({ useObjectStreams: false }));
    assert.match((await insides(a)).text, /PAGE-3-SECRET[\s\S]*ONLY-THIRD|ONLY-THIRD[\s\S]*PAGE-3-SECRET/);

    const one = await insides((await extractPages(a, '1', join(dir, '하나.pdf'))).output);
    assert.equal(one.pages, 1);
    assert.match(one.text, /PAGE-1-SECRET/);
    assert.doesNotMatch(one.text, /PAGE-[23]|ONLY-THIRD|장 \d|김담당|칸[23]/);
    assert.deepEqual(one.d.getForm().getFields().map((f) => [f.getName(), f.getText()]), [['칸1', '1'], ['같이', 'SHARED']]);
    assert.equal(one.d.getForm().getTextField('같이').acroField.getWidgets().length, 1);
    assert.equal(one.d.getTitle(), '계약서');

    // 적은 순서대로, 같은 쪽을 두 번
    const r = await extractPages(a, '3,1,3', join(dir, '순서.pdf'));
    assert.equal(r.pages, 3);
    assert.deepEqual(await widths(r.output), [302, 300, 302]);
    const many = await insides(r.output);
    assert.equal(many.pages, 3); assert.doesNotMatch(many.text, /PAGE-2|칸2/);
    const refs = many.d.getPages().map((p) => p.ref);
    assert.equal(new Set(refs.map(String)).size, 3, '쪽마다 따로');
    const link = many.d.getPages()[1].node.Annots().lookup(0).lookup(PDFName.of('Dest'));
    const annots = many.d.getPages()[1].node.Annots().asArray().map((x) => many.d.context.lookup(x));
    const dest = annots.find((x) => x.has(PDFName.of('Dest')))?.lookup(PDFName.of('Dest')) ?? link;
    assert.equal(dest.get(0), refs[0], '뽑은 쪽 사이의 링크는 이어진다');
    assert.match((await readPdf(r.output)).text, /PAGE-3-SECRET[\s\S]*PAGE-1-SECRET[\s\S]*PAGE-3-SECRET/);

    // 상위 묶음에서 물려받은 크기도 그대로
    const s = await PDFDocument.load(readFileSync(a), { updateMetadata: false });
    const tree = s.catalog.Pages(); const page = s.getPages()[1].node;
    tree.set(PDFName.of('MediaBox'), page.MediaBox()); page.delete(PDFName.of('MediaBox'));
    const b = join(dir, 'b.pdf'); writeFileSync(b, await s.save());
    assert.deepEqual(await widths((await extractPages(b, '3-2', join(dir, '거꾸로.pdf'))).output), [302, 301]);
  } finally { rmSync(dir, { recursive: true, force: true, maxRetries: 5 }); }
});

test('합치기·쪽 뽑기·쪽 지우기·돌리기, 원본은 그대로', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'officekit-pdft-'));
  try {
    const a = join(dir, 'a.pdf'); const b = join(dir, 'b.pdf');
    await blankPdf(a, 3); await blankPdf(b, 2);
    const aBefore = readFileSync(a);
    const m = await mergePdfs([a, b, SAMPLE], join(dir, '합친.pdf'));
    assert.equal(m.pages, 7);
    assert.deepEqual((await widths(m.output)).slice(0, 5), [300, 301, 302, 300, 301]);
    assert.match((await readPdf(m.output)).text, /장비 대여 신청서/, '글자도 그대로');
    const e = await extractPages(m.output, '2,4-5', join(dir, '뽑은.pdf'));
    assert.equal(e.pages, 3);
    assert.deepEqual(await widths(e.output), [301, 300, 301]);
    const d = await deletePages(a, '1', join(dir, '지운.pdf'));
    assert.deepEqual(await widths(d.output), [301, 302]);
    const r = await rotatePages(a, 90, '2', join(dir, '돌린.pdf'));
    const rot = (await PDFDocument.load(readFileSync(r.output))).getPages().map((p) => p.getRotation().angle);
    assert.deepEqual(rot, [0, 90, 0]);
    assert.equal(await pdfPageCount(a), 3);
    assert.deepEqual(readFileSync(a), aBefore, '원본은 그대로');
    await assert.rejects(mergePdfs([a], join(dir, 'x.pdf')), /둘 이상/);
    await assert.rejects(extractPages(a, '1', a), /원본과 다른 이름/);
    await assert.rejects(deletePages(a, '1-3', join(dir, 'y.pdf')), /모든 쪽을 지울 수는 없습니다/);
    await assert.rejects(rotatePages(a, 45, '', join(dir, 'z.pdf')), /90, 180, 270/);
    writeFileSync(join(dir, 'bad.pdf'), 'nope');
    await assert.rejects(extractPages(join(dir, 'bad.pdf'), '1', join(dir, 'w.pdf')), /PDF 파일이 아니거나 손상됐습니다|PDF를 읽지 못했습니다/);
  } finally { rmSync(dir, { recursive: true, force: true, maxRetries: 5 }); }
});
