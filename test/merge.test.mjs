// 명단으로 여러 장 만들기 (core/merge.mjs). 프로그램(COM)은 띄우지 않는다: 파일 엔진 + 가짜 PDF 변환
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { createHash } from 'node:crypto';
import childProcess, { execFileSync } from 'node:child_process';
import { syncBuiltinESMExports } from 'node:module';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { hidden, makeHwpx } from './helpers/hwpx.mjs';
import { fml, makeXlsx, num, row, str } from './helpers/xlsx-raw.mjs';
import { createDocument, readDocument, convertDocument, probe } from '../src/core/index.mjs';
import '../src/app/i18n/translate.js';
import { readRoster, matchFields, planMerge, runMerge, mergeReportCsv, writeMergeReport, MERGE_MAX_ROWS } from '../src/core/merge.mjs';

const root = mkdtempSync(join(tmpdir(), 'ok-merge-'));
after(() => rmSync(root, { recursive: true, force: true, maxRetries: 3 }));
let seq = 0;
const dir = () => { const d = join(root, `d${++seq}`); mkdirSync(d); return d; };
const hash = (p) => createHash('sha256').update(readFileSync(p)).digest('hex');
const csv = (text, name = '명단.csv') => { const p = join(dir(), name); writeFileSync(p, text, 'utf8'); return p; };
const text = async (p) => (await readDocument(p, { engine: 'file' })).text;
const code = (c) => (e) => e.code === c && /[가-힣]/.test(e.message);

let form; // hwpx: {{성명}}, {{학번}}
before(async () => {
  form = join(dir(), '신청서.hwpx');
  await createDocument(form, '# 신청서\n\n성명: {{성명}}\n\n학번: {{학번}}');
});
const plan = async (list, opts = {}) => planMerge({ template: form, roster: await readRoster(csv(list)), outDir: dir(), ...opts });
const names = (p) => p.items.map((i) => basename(i.out));

describe('명단 읽기', () => {
  test('열 이름: 겹치면 (2), 비면 열 글자 · 빈 줄은 건너뛴다', async () => {
    const r = await readRoster(csv('\n이름,이름,\n\n가,나,\n,,\n다,라,\n'));
    assert.deepEqual(r.columns, ['이름', '이름 (2)', 'C열']);
    assert.deepEqual(r.rows, [{ line: 4, values: ['가', '나', ''] }, { line: 6, values: ['다', '라', ''] }]);
    assert.equal(r.sheet, null);
    assert.deepEqual(r.sheets, []);
  });

  test('CP949와 UTF-8 BOM은 같게, 전화번호 앞의 0은 그대로', async () => {
    const d = dir();
    const cp949 = join(d, 'a.csv'); const bom = join(d, 'b.csv');
    // "성명,전화\r\n홍길동,01012345678\r\n" (CP949)
    writeFileSync(cp949, Buffer.concat([Buffer.from('bcbab8ed2cc0fcc8ad0d0ac8abb1e6b5bf2c', 'hex'), Buffer.from('01012345678\r\n')]));
    writeFileSync(bom, '﻿성명,전화\r\n홍길동,01012345678\r\n', 'utf8');
    const a = await readRoster(cp949); const b = await readRoster(bom);
    assert.deepEqual(a.columns, ['성명', '전화']);
    assert.deepEqual([a.columns, a.rows], [b.columns, b.rows]);
    assert.equal(a.rows[0].values[1], '01012345678');
  });

  test('xlsx: 셀 값은 화면에 보이는 글', async () => {
    const p = join(dir(), '명단.xlsx');
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('일반');
    const cells = [
      ['날짜', new Date(Date.UTC(2026, 0, 5)), 'yyyy-mm-dd', '2026-01-05'],
      ['기본 날짜', new Date(Date.UTC(2026, 0, 5)), 'mm-dd-yy', '2026-01-05'],
      ['시각', 0.5625, 'h:mm', '13:30'],
      ['금액', 1234567, '#,##0', '1,234,567'],
      ['비율', 0.125, '0.0%', '12.5%'],
      ['전화', 1012345678, '000-0000-0000', '010-1234-5678'],
      ['글', '0012', null, '0012'],
      ['참', true, null, 'TRUE'],
      ['수식', { formula: '1+2', result: 3 }, null, '3'],
      ['수식0', { formula: '1-1', result: 0 }, '#,##0', '0'],
      ['수식거짓', { formula: '1>2', result: false }, null, 'FALSE'],
      ['수식날짜', { formula: 'A1', result: new Date(Date.UTC(2026, 0, 5)) }, 'yyyy.mm.dd', '2026.01.05'],
      ['수식글', { formula: 'A1', result: '미정' }, 'yyyy-mm-dd', '미정'],
      ['값 없는 수식', { formula: 'A1' }, null, ''],
      ['서식 글', { richText: [{ text: '굵은 ' }, { font: { bold: true }, text: '글' }] }, null, '굵은 글'],
      ['링크', { text: '누리집', hyperlink: 'https://example.com' }, null, '누리집'],
      ['오류', { error: '#N/A' }, null, '#N/A'],
      ['빈칸', null, '#,##0', ''],
    ];
    cells.forEach(([head, value, numFmt], i) => {
      ws.getCell(1, i + 1).value = head;
      ws.getCell(2, i + 1).value = value;
      if (numFmt) ws.getCell(2, i + 1).numFmt = numFmt;
    });
    wb.addWorksheet('둘째').addRows([['이름'], ['나']]);
    await wb.xlsx.writeFile(p);
    const r = await readRoster(p);
    assert.equal(r.sheet, '일반');
    assert.deepEqual(r.sheets, ['일반', '둘째']);
    assert.deepEqual(r.columns, cells.map((c) => c[0]));
    assert.deepEqual(Object.fromEntries(r.columns.map((c, i) => [c, r.rows[0].values[i]])), Object.fromEntries(cells.map((c) => [c[0], c[3]])));
    assert.deepEqual((await readRoster(p, { sheet: '둘째' })).rows, [{ line: 2, values: ['나'] }]);
    await assert.rejects(readRoster(p, { sheet: '없음' }), code('NO_SHEET'));
  });

  test('xlsx: 1904 날짜 체계', async () => {
    const p = join(dir(), 'mac.xlsx');
    const wb = new ExcelJS.Workbook();
    wb.properties.date1904 = true;
    const ws = wb.addWorksheet('s');
    ws.getCell('A1').value = '날짜';
    ws.getCell('A2').value = 44565; // 1904 체계의 2026-01-05
    ws.getCell('A2').numFmt = 'yyyy-mm-dd';
    await wb.xlsx.writeFile(p);
    assert.equal((await readRoster(p)).rows[0].values[0], '2026-01-05');
  });

  test('없는 명단·지원하지 않는 형식·깨진 파일', async () => {
    await assert.rejects(readRoster(join(root, '없음.csv')), code('NO_ROSTER'));
    await assert.rejects(readRoster(csv('a', 'a.txt')), code('BAD_ROSTER'));
    await assert.rejects(readRoster(csv('zip이 아님', 'a.xlsx')), /손상/);
  });
});

describe('칸 짝짓기와 계획', () => {
  test('띄어쓰기·대소문자 무시', () => {
    assert.deepEqual(matchFields(['성 명'], ['성명']), { '성 명': '성명' });
    assert.deepEqual(matchFields(['Name', '주소'], ['name', '연락처']), { Name: 'name', 주소: null });
  });

  test('짝 없는 칸은 unmatched, 만들기는 거절', async () => {
    const p = await plan('성명\n가\n');
    assert.deepEqual(p.fields, ['성명', '학번']);
    assert.deepEqual(p.unmatched, ['학번']);
    await assert.rejects(runMerge(p), code('UNMATCHED'));
    assert.deepEqual(readdirSync(p.outDir), []);
  });

  test("map: 열 이름 지정, '' 는 비워 두기, 없는 열은 거절", async () => {
    const p = await plan('이름,번\n가,1\n', { map: { 성명: '이름', 학번: '' } });
    assert.deepEqual(p.unmatched, []);
    assert.deepEqual(p.items[0].values, { 성명: '가', 학번: '' });
    assert.deepEqual(p.items[0].empty, []);
    await assert.rejects(plan('이름\n가\n', { map: { 성명: '없는열' } }), code('BAD_MAP'));
    await assert.rejects(plan('이름\n가\n', { map: { 없는칸: '이름' } }), code('BAD_MAP'));
  });

  test('값이 빈 칸은 빈 글로 채우고 알린다', async () => {
    const p = await plan('성명,학번\n가,\n');
    assert.deepEqual(p.items[0].empty, ['학번']);
    const { results } = await runMerge(p);
    assert.equal(results[0].status, 'ok');
    assert.match(results[0].notes.join(), /학번/);
    assert.doesNotMatch(await text(results[0].out), /\{\{/);
  });

  test('같은 이름 두 사람', async () => {
    const p = await plan('성명,학번\n홍길동,1\n홍길동,2\n', { name: '{{성명}}_신청서' });
    assert.deepEqual(names(p), ['홍길동_신청서.hwpx', '홍길동_신청서 (2).hwpx']);
  });

  test('번호는 전체 줄 수의 자릿수, 이름 틀이 없거나 비면 "양식 이름_번호"', async () => {
    const list = `성명,학번\n${Array.from({ length: 32 }, (_, i) => `가${i},${i}`).join('\n')}\n`;
    const p = await plan(list);
    assert.equal(names(p)[0], '신청서_01.hwpx');
    assert.equal(names(p)[31], '신청서_32.hwpx');
    assert.equal(names(await plan(list, { name: '{{번호}}' }))[1], '02.hwpx');
    assert.deepEqual(names(await plan('성명,학번\n,1\n', { name: '{{성명}}' })), ['신청서_1.hwpx']);
    await assert.rejects(plan(list, { name: '{{없음}}' }), code('BAD_NAME'));
  });

  test('쓸 수 없는 문자·예약 이름·긴 이름', async () => {
    const long = '가'.repeat(250);
    const p = await plan(`성명,학번\na/b:c,1\n무엇?,2\nCON,3\n${long},4\n${long},5\n"두\n줄",6\n...,7\n`, { name: '{{성명}}' });
    const got = names(p);
    assert.deepEqual(got.slice(0, 3), ['a_b_c.hwpx', '무엇_.hwpx', 'CON_.hwpx']);
    assert.equal(got[5], '두_줄.hwpx');
    assert.equal(got[6], '신청서_7.hwpx');
    assert.equal(new Set(got).size, 7);
    for (const i of p.items) assert.ok(i.out.length <= 259, String(i.out.length));
    assert.match(got[4], / \(2\)\.hwpx$/);
    const { summary } = await runMerge(p);
    assert.equal(summary.ok, 7);
  });

  test('이미 있는 파일은 덮어쓰지 않고 번호를 붙인다 (계획 때·그 뒤에 생긴 것 모두)', async () => {
    const out = dir();
    writeFileSync(join(out, '가.hwpx'), 'old');
    const p = await plan('성명,학번\n가,1\n나,2\n', { name: '{{성명}}', outDir: out });
    assert.deepEqual(names(p), ['가 (2).hwpx', '나.hwpx']);
    writeFileSync(join(out, '나.hwpx'), 'later');
    const { results } = await runMerge(p);
    assert.equal(basename(results[1].out), '나 (2).hwpx');
    assert.match(results[1].notes.join(), /이미 있/);
    assert.equal(readFileSync(join(out, '가.hwpx'), 'utf8'), 'old');
    assert.equal(readFileSync(join(out, '나.hwpx'), 'utf8'), 'later');
    assert.deepEqual(readdirSync(out).sort(), ['가 (2).hwpx', '가.hwpx', '나 (2).hwpx', '나.hwpx']);
  });

  test('채울 칸 없음·1,001줄·줄 없음·못 쓰는 양식·없는 양식', async () => {
    const plain = join(dir(), '빈.hwpx');
    await createDocument(plain, '# 그냥 글');
    const roster = await readRoster(csv('성명\n가\n'));
    const out = dir();
    await assert.rejects(planMerge({ template: plain, roster, outDir: out }), (e) => e.code === 'NO_FIELDS' && e.message.includes('{{'));
    const many = `성명,학번\n${'가,1\n'.repeat(MERGE_MAX_ROWS + 1)}`;
    assert.equal(MERGE_MAX_ROWS, 1000);
    await assert.rejects(plan(many), code('TOO_MANY'));
    await assert.rejects(plan('성명,학번\n'), code('NO_ROWS'));
    await assert.rejects(planMerge({ template: csv('{{성명}}'), roster, outDir: out }), code('BAD_TEMPLATE'));
    await assert.rejects(planMerge({ template: join(root, '없음.hwpx'), roster, outDir: out }), code('NO_TEMPLATE'));
    await assert.rejects(planMerge({ template: form, roster }), code('NO_FOLDER'));
  });
});

describe('만들기', () => {
  test('값 속 {{…}}·$&·줄바꿈·&<는 적힌 그대로, 원본은 그대로', async () => {
    const list = csv('성명,학번\n"{{학번}} $& &< >\n둘째 줄",{{성명}}\n');
    const before_ = [hash(form), hash(list)];
    const p = await planMerge({ template: form, roster: await readRoster(list), outDir: dir(), name: '{{성명}}' });
    const { results } = await runMerge(p);
    assert.equal(results[0].status, 'ok', results[0].notes.join());
    const t = await text(results[0].out);
    assert.ok(t.includes('성명: {{학번}} $& &< >'), t);
    assert.ok(t.includes('둘째 줄'), t);
    assert.ok(t.includes('학번: {{성명}}'), t);
    assert.deepEqual([hash(form), hash(list)], before_);
  });

  const FORMS = ['hwpx', 'hwp', 'docx', 'pptx', 'xlsx'];
  for (const ext of FORMS) {
    test(`${ext} 양식`, async () => {
      const d = dir();
      const f = join(d, `양식.${ext}`);
      const md = '# 제목\n\n| 항목 | 값 |\n|---|---|\n| 성명 | {{성명}} |\n| 학번 | {{ 학번 }} |';
      if (ext === 'hwp') {
        await createDocument(join(d, 's.hwpx'), md);
        await convertDocument(join(d, 's.hwpx'), f);
      } else await createDocument(f, md);
      const p = await planMerge({ template: f, roster: await readRoster(csv('성명,학번\n홍길동,0012\n')), outDir: join(d, 'out') });
      assert.deepEqual(p.unreachable, []);
      const { results, summary } = await runMerge(p);
      assert.deepEqual(summary, { total: 1, ok: 1, fail: 0, cancelled: 0 }, results[0].notes.join());
      assert.ok(results[0].out.endsWith(`.${ext}`));
      const t = await text(results[0].out);
      assert.ok(t.includes('홍길동') && t.includes('0012') && !t.includes('{{'), t);
    });
  }

  test('한 줄이 실패해도 나머지는 계속한다', async () => {
    const p = await plan('성명,학번\n가,1\n나,2\n다,3\n', { name: '{{성명}}' });
    p.items[1].out = join(p.outDir, '없는 폴더', 'x'.repeat(300), '나.hwpx');
    const seen = [];
    const { results, summary } = await runMerge(p, { onProgress: (x) => seen.push(x.result.status) });
    assert.deepEqual(results.map((r) => r.status), ['ok', 'fail', 'ok']);
    assert.deepEqual(seen, ['ok', 'fail', 'ok']);
    assert.match(results[1].notes.join(), /[가-힣]/);
    assert.deepEqual(summary, { total: 3, ok: 2, fail: 1, cancelled: 0 });
    assert.deepEqual(readdirSync(p.outDir).sort(), ['가.hwpx', '다.hwpx']);
  });

  test('5줄 중 2줄 뒤에 멈추면 파일 2개, 취소 3개', async () => {
    const p = await plan('성명,학번\n가,1\n나,2\n다,3\n라,4\n마,5\n');
    let done = 0;
    const { results, summary } = await runMerge(p, { onProgress: () => done++, isCancelled: () => done >= 2 });
    assert.deepEqual(results.map((r) => r.status), ['ok', 'ok', 'cancelled', 'cancelled', 'cancelled']);
    assert.deepEqual(summary, { total: 5, ok: 2, fail: 0, cancelled: 3 });
    assert.equal(readdirSync(p.outDir).length, 2);
  });

  test('계획 뒤에 양식이 없어지거나 바뀌면 만들지 않는다', async () => {
    const d = dir();
    const f = join(d, '양식.hwpx');
    copyFileSync(form, f);
    const roster = await readRoster(csv('성명,학번\n가,1\n나,2\n'));
    const make = () => planMerge({ template: f, roster, outDir: join(d, `out${++seq}`) });

    const gone = await make();
    const { results } = await runMerge(gone, { onProgress: () => rmSync(f, { force: true }) });
    assert.deepEqual(results.map((r) => r.status), ['ok', 'fail']);
    assert.match(results[1].notes.join(), /양식 파일이 없/);
    await assert.rejects(runMerge(gone), code('NO_TEMPLATE'));

    copyFileSync(form, f);
    const changed = await make();
    await createDocument(join(d, 'new.hwpx'), '{{성명}} {{학번}} {{주소}}');
    copyFileSync(join(d, 'new.hwpx'), f);
    await assert.rejects(runMerge(changed), code('TEMPLATE_CHANGED'));
  });

  test('계획 뒤에 명단이 없어지면 만들지 않는다', async () => {
    const list = csv('성명,학번\n가,1\n');
    const p = await planMerge({ template: form, roster: await readRoster(list), outDir: dir() });
    rmSync(list);
    await assert.rejects(runMerge(p), code('NO_ROSTER'));
    assert.deepEqual(readdirSync(p.outDir), []);
  });

  test('계획은 칸과 열의 짝을 돌려준다', async () => {
    const p = await plan('성 명,학번,반\n가,1,2\n', { map: { 학번: '' } });
    assert.deepEqual(p.pairs, [['성명', '성 명'], ['학번', '']]);
    assert.deepEqual((await plan('성명\n가\n')).pairs, [['성명', '성명'], ['학번', null]]);
  });

  test('한글 양식의 PDF는 내장 엔진으로만 만든다 (한컴·PowerShell을 띄우지 않는다)', async () => {
    const real = childProcess.execFile;
    const started = [];
    let hancom = true;
    // 한컴오피스와 자동화 연결이 있는 PC인 척한다. PowerShell(COM)은 띄우지 않고 요청만 적는다
    childProcess.execFile = (file, args, opts, cb) => {
      if (/rhwp/i.test(file)) { started.push('rhwp'); return real(file, args, opts, cb); }
      const [reqPath, resPath] = args.slice(-2);
      const { app, op } = JSON.parse(readFileSync(reqPath, 'utf8'));
      started.push(`COM ${app} ${op ?? ''}`);
      writeFileSync(resPath, JSON.stringify({ ok: true, hancom, hancomSecurityModule: hancom }));
      setImmediate(cb, null, '', '');
      return { kill() {} };
    };
    syncBuiltinESMExports();
    try {
      assert.equal((await probe({ refresh: true })).hancom, true);
      started.length = 0;
      for (const ext of ['hwpx', 'hwp']) {
        const template = join(dir(), `양식.${ext}`);
        await createDocument(template, '성명: {{성명}}');
        const p = await planMerge({ template, roster: await readRoster(csv('성명\n가\n')), outDir: dir() });
        const { results } = await runMerge(p, { pdf: true });
        assert.ok(started.every((x) => x === 'rhwp'), started.join());
        assert.equal(readFileSync(results[0].pdf).subarray(0, 4).toString(), '%PDF');
        assert.match(results[0].notes.join(), /내장 엔진/);
      }
      assert.equal(started.length, 2);
    } finally {
      hancom = false;
      await probe({ refresh: true }); // 다음 시험이 한컴이 있다고 믿지 않게
      childProcess.execFile = real;
      syncBuiltinESMExports();
    }
  });

  test('쓸 수 없는 폴더: 까닭이 분명하고 임시 파일 이름은 보이지 않는다', { skip: process.platform !== 'win32' && 'icacls' }, async () => {
    for (const ext of ['hwpx', 'xlsx', 'docx']) {
      const d = dir();
      const template = join(d, `양식.${ext}`);
      await createDocument(template, '성명: {{성명}}');
      const outDir = dir();
      const p = await planMerge({ template, roster: await readRoster(csv('성명\n가\n')), outDir });
      execFileSync('icacls', [outDir, '/deny', '*S-1-1-0:(WD)'], { stdio: 'ignore' });
      try {
        const { results } = await runMerge(p);
        assert.equal(results[0].status, 'fail');
        assert.match(results[0].notes.join(), /^저장하지 못했어요 — .*쓰기 권한이 없어요$/, ext);
      } finally { execFileSync('icacls', [outDir, '/remove:d', '*S-1-1-0'], { stdio: 'ignore' }); }
    }
  });

  test('보고서: 숨은 스트림(이름 속 :)에는 쓰지 않는다', { skip: process.platform !== 'win32' && 'NTFS' }, () => {
    const f = join(dir(), '양식.docx');
    writeFileSync(f, 'x');
    assert.throws(() => writeMergeReport(`${f}:x.csv`, []), code('BAD_REPORT'));
    assert.ok(!existsSync(`${f}:x.csv`));
  });

  test('까닭에 임시 파일 이름이 들어 있으면 만들 파일 이름으로 바꾼다', async () => {
    const p = await plan('성명,학번\n가,1\n', { name: '{{성명}}' });
    const { results } = await runMerge(p, { pdf: true, convert: async (src, out) => { throw new Error(`‘${basename(out)}’ 파일을 만들지 못했습니다`); } });
    assert.match(results[0].notes.join(), /‘가\.pdf’ 파일을/);
  });

  test('PDF: Office 차례를 기다리는 중에 멈추면 바로 끝나고, 만든 문서는 남는다', { timeout: 10_000 }, async () => {
    const p = await plan('성명,학번\n가,1\n나,2\n', { name: '{{성명}}' });
    const stop = new AbortController();
    const convert = (_src, _out, { signal }) => new Promise((_ok, no) => {
      signal.addEventListener('abort', () => no(Object.assign(new Error('멈췄어요'), { code: 'STOPPED' })));
      setTimeout(() => stop.abort(), 20);
    });
    const { results, summary } = await runMerge(p, { pdf: true, convert, signal: stop.signal });
    assert.deepEqual([summary.ok, summary.cancelled, summary.fail], [1, 1, 0]);
    assert.deepEqual(results[0].notes, ['멈춰서 PDF는 만들지 않았어요']);
    assert.deepEqual(readdirSync(p.outDir), ['가.hwpx']);
  });

  test('PDF: 문서 옆에 만들고, 있는 PDF는 덮지 않으며, 실패해도 문서는 남긴다', async () => {
    const p = await plan('성명,학번\n가,1\n나,2\n', { name: '{{성명}}' });
    writeFileSync(join(p.outDir, '가.pdf'), 'old');
    let n = 0;
    const convert = async (src, out) => {
      if (++n === 2) throw new Error('Word가 설치되어 있지 않습니다');
      writeFileSync(out, `pdf of ${basename(src)}`);
      return { output: out };
    };
    const { results, summary } = await runMerge(p, { pdf: true, convert });
    assert.equal(basename(results[0].pdf), '가 (2).pdf');
    assert.equal(readFileSync(results[0].pdf, 'utf8'), 'pdf of 가.hwpx');
    assert.equal(results[1].pdf, null);
    assert.ok(existsSync(results[1].out));
    assert.match(results[1].notes.join(), /PDF.*Word가 설치/);
    assert.equal(summary.ok, 2);
    assert.deepEqual(readdirSync(p.outDir).sort(), ['가 (2).pdf', '가.hwpx', '가.pdf', '나.hwpx']);
  });

  test('보고서 CSV: BOM, 있는 파일은 덮어쓰지 않는다', () => {
    const results = [{ line: 2, out: 'C:\\a "b".hwpx', status: 'ok', notes: ['x', 'y'], pdf: null }, { line: 3, out: 'c', status: 'fail', notes: [], pdf: null }];
    const s = mergeReportCsv(results);
    assert.ok(s.startsWith('﻿"결과","줄","파일","PDF","메모"\r\n'));
    assert.ok(s.includes('"만듦","2","C:\\a ""b"".hwpx","","x / y"'), s);
    assert.ok(s.includes('"실패"'));
    const list = csv('keep');
    const got = writeMergeReport(list, results);
    assert.equal(readFileSync(list, 'utf8'), 'keep');
    assert.match(got, /명단 \(2\)\.csv$/);
    assert.equal(readFileSync(got, 'utf8'), s);
  });
});

// ZIP 안의 부품을 고쳐 엔진이 만들지 않는 구조(머리글·레이아웃 등)를 넣는다
async function patch(path, part, edit) {
  const zip = await JSZip.loadAsync(readFileSync(path));
  zip.file(part, edit(zip.file(part) ? await zip.file(part).async('string') : ''));
  writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }));
}

describe('채우지 못하는 자리', () => {
  const roster = async () => readRoster(csv('성명,학번,부서\n가,1,총무\n'));

  test('xlsx: 머리글과 수식 안의 {{…}}는 알리고, 닿는 칸은 채운다', async () => {
    const d = dir();
    const f = join(d, '양식.xlsx');
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('s');
    ws.getCell('A1').value = '{{성명}} {{학번}}';
    ws.getCell('A2').value = { formula: 'IF(1,"{{학번}}")', result: '{{학번}}' };
    ws.headerFooter.oddHeader = '&C{{부서}} 신청서';
    await wb.xlsx.writeFile(f);
    const p = await planMerge({ template: f, roster: await roster(), outDir: join(d, 'out') });
    assert.deepEqual(p.fields, ['성명', '학번']);
    assert.deepEqual(p.unreachable.sort(), ['부서 (시트 머리글·바닥글)', '학번 (시트 수식)']);
    const { results, summary } = await runMerge(p);
    assert.equal(summary.ok, 1, results[0].notes.join());
    assert.match(results[0].notes.join(), /부서 \(시트 머리글·바닥글\)/);
    assert.match(await text(results[0].out), /가 1/);
  });

  test('pptx: 레이아웃·마스터의 {{…}}', async () => {
    const d = dir();
    const f = join(d, '양식.pptx');
    await createDocument(f, '# 제목\n\n{{성명}}');
    const add = (xml) => xml.replace('</p:spTree>', '<p:sp><p:nvSpPr><p:cNvPr id="99" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{{부</a:t></a:r><a:r><a:t>서}}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>');
    await patch(f, 'ppt/slideLayouts/slideLayout1.xml', add);
    await patch(f, 'ppt/slideMasters/slideMaster1.xml', add);
    const p = await planMerge({ template: f, roster: await roster(), outDir: join(d, 'out') });
    assert.deepEqual(p.fields, ['성명']);
    assert.deepEqual(p.unreachable.sort(), ['부서 (슬라이드 레이아웃)', '부서 (슬라이드 마스터)']);
    const { results } = await runMerge(p);
    assert.equal(results[0].status, 'ok');
    assert.match(results[0].notes.join(), /슬라이드 마스터/);
  });

  test('xlsx: 메모와 그림 글상자', async () => {
    const d = dir();
    const f = join(d, '양식.xlsx');
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('s');
    ws.getCell('A1').value = '{{성명}}';
    ws.getCell('A1').note = '{{학번}} 확인';
    await wb.xlsx.writeFile(f);
    await patch(f, 'xl/drawings/drawing9.xml', () => '<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><a:p><a:r><a:t>{{부서}}</a:t></a:r></a:p></xdr:wsDr>');
    const p = await planMerge({ template: f, roster: await roster(), outDir: join(d, 'out') });
    assert.deepEqual(p.unreachable.sort(), ['부서 (그림·글상자)', '학번 (메모)']);
  });

  test('채울 수 있는 칸이 하나도 없으면 그 자리를 알려 준다', async () => {
    const d = dir();
    const f = join(d, '양식.xlsx');
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('s').headerFooter.oddHeader = '&C{{부서}}';
    await wb.xlsx.writeFile(f);
    await assert.rejects(planMerge({ template: f, roster: await roster(), outDir: d }), (e) => e.code === 'NO_FIELDS' && e.message.includes('부서 (시트 머리글·바닥글)'));
  });

  test('hwpx: 엔진이 닿지 않는 자리(숨은 설명)는 알리고 나머지는 채운다', async () => {
    const d = dir();
    const f = join(d, '양식.hwpx');
    await makeHwpx(f, { body: '{{성명}}', extra: hidden('{{학번}}') });
    const p = await planMerge({ template: f, roster: await roster(), outDir: join(d, 'out') });
    assert.deepEqual([p.fields, p.unreachable], [['성명'], ['학번 (숨은 설명)']]);
    const { results } = await runMerge(p);
    assert.equal(results[0].status, 'ok', results[0].notes.join());
    assert.match(results[0].notes.join(), /학번 \(숨은 설명\)/);
  });

  test('다 채울 수 있으면 unreachable은 비어 있다', async () => {
    assert.deepEqual((await plan('성명,학번\n가,1\n')).unreachable, []);
  });
});

describe('채우지 못하는 자리: 남김없이 알린다', () => {
  const roster = async () => readRoster(csv('성명,학번,부서\n가,1,총무\n'));
  const xlsxForm = async (d, edit) => {
    const f = join(d, '양식.xlsx');
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('s');
    ws.getCell('A1').value = '{{성명}}';
    edit(ws, wb);
    await wb.xlsx.writeFile(f);
    return f;
  };
  const found = async (f, d) => (await planMerge({ template: f, roster: await roster(), outDir: join(d, 'out') })).unreachable.sort();

  test('hwpx: 머리말에만 있는 누름틀', async () => {
    const d = dir();
    const f = join(d, '양식.hwpx');
    const field = '<hp:ctrl><hp:fieldBegin id="1900000001" type="CLICK_HERE" name="부서" editable="1" dirty="0" fieldid="627272811"><hp:parameters cnt="0" name=""/></hp:fieldBegin></hp:ctrl>'
      + '<hp:t>안내</hp:t><hp:ctrl><hp:fieldEnd beginIDRef="1900000001" fieldid="627272811"/></hp:ctrl>';
    await makeHwpx(f, { body: '{{성명}}', header: '머리', headerExtra: field });
    const p = await planMerge({ template: f, roster: await roster(), outDir: join(d, 'out') });
    assert.deepEqual([p.fields, p.unreachable], [['성명'], ['부서 (머리말)']]);
    const { results } = await runMerge(p);
    assert.equal(results[0].status, 'ok', results[0].notes.join());
    assert.match(results[0].notes.join(), /부서 \(머리말\)/);
  });

  test('xlsx: 시트 이름 · 입력 안내 · 표 열 이름', async () => {
    const d = dir();
    const f = await xlsxForm(d, (ws) => {
      ws.name = '{{학번}} 명부';
      ws.getCell('B1').dataValidation = { type: 'list', formulae: ['"a,b"'], showInputMessage: true, promptTitle: '안내', prompt: '{{부서}} 고르기' };
    });
    await patch(f, 'xl/tables/table9.xml', () => '<table><tableColumns count="1"><tableColumn id="1" name="{{성명}} 열"/></tableColumns></table>');
    assert.deepEqual(await found(f, d), ['부서 (입력 안내)', '성명 (표 열 이름)', '학번 (시트 이름)']);
  });

  test('그림·표의 대체 텍스트, 링크 설명', async () => {
    const d = dir();
    const x = await xlsxForm(d, () => {});
    await patch(x, 'xl/drawings/drawing9.xml', () => '<xdr:wsDr xmlns:xdr="x"><xdr:cNvPr id="1" name="{{안 보임}}" descr="{{부서}} 사진"/></xdr:wsDr>');
    assert.deepEqual(await found(x, d), ['부서 (대체 텍스트)']);

    const w = join(d, '양식.docx');
    await createDocument(w, '{{성명}}');
    await patch(w, 'word/document.xml', (xml) => xml.replace('<w:body>', '<w:body><w:tbl><w:tblPr><w:tblCaption w:val="{{학번}}"/></w:tblPr></w:tbl><w:p><w:hyperlink w:anchor="a" w:tooltip="{{부서}}"/><w:r><w:drawing><wp:docPr id="7" name="n" title="{{성명}}"/></w:drawing></w:r></w:p>'));
    assert.deepEqual(await found(w, d), ['부서 (링크 설명)', '성명 (대체 텍스트)', '학번 (대체 텍스트)']);

    const s = join(d, '양식.pptx');
    await createDocument(s, '# 제목\n\n{{성명}}');
    await patch(s, 'ppt/slides/slide1.xml', (xml) => xml.replace(/<p:cNvPr ([^>]*?)\/?>/, (m) => m.replace('<p:cNvPr ', '<p:cNvPr descr="a > {{부서}}" ')));
    assert.deepEqual(await found(s, d), ['부서 (대체 텍스트)']);
  });

  test('자리 이름은 영어·일본어로도 옮겨진다', async () => {
    const d = dir();
    const f = join(d, '양식.xlsx');
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('{{z}}').getCell('A1').value = '{{성명}}';
    wb.worksheets[0].headerFooter.oddHeader = '&C{{y}}';
    await wb.xlsx.writeFile(f);
    const p = await planMerge({ template: f, roster: await roster(), outDir: join(d, 'out') });
    const { results } = await runMerge(p);
    const places = ['본문', '시트', '슬라이드', '슬라이드 레이아웃', '슬라이드 마스터', '노트 마스터', '메모', '차트', '그림·글상자', '머리글·바닥글', '다른 곳',
      '머리말', '꼬리말', '각주', '미주', '숨은 설명', '시트 머리글·바닥글', '시트 수식', '시트 이름', '대체 텍스트', '입력 안내', '표 열 이름', '링크 설명', '내용 컨트롤 제목', '구역 이름'];
    for (const lang of ['en', 'ja']) {
      const dict = JSON.parse(readFileSync(new URL(`../src/app/i18n/${lang}.json`, import.meta.url), 'utf8'));
      const { t } = globalThis.OfficeKitI18n.compile(dict, lang);
      for (const line of [...p.unreachable, ...results[0].notes, ...places.map((x) => `ab (${x})`)]) {
        assert.doesNotMatch(t(line), /[가-힣]/, `${lang}: ${line} → ${t(line)}`);
      }
      await assert.rejects(planMerge({ template: await (async () => {
        const only = join(dir(), 'only.xlsx');
        const b = new ExcelJS.Workbook();
        b.addWorksheet('{{q}}').headerFooter.oddHeader = '&C{{r}}';
        await b.xlsx.writeFile(only);
        return only;
      })(), roster: await roster(), outDir: d }), (e) => {
        assert.equal(e.unreachable.length, 2);
        assert.doesNotMatch(t(e.message), /[가-힣]/, `${lang}: ${t(e.message)}`);
        return e.code === 'NO_FIELDS';
      });
    }
  });
});

describe('숨긴 줄과 큰 명단', () => {
  async function xlsx(rows, edit) {
    const p = join(dir(), '명단.xlsx');
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('s');
    ws.addRows(rows);
    edit?.(ws);
    await wb.xlsx.writeFile(p);
    return p;
  }

  test('숨긴 줄·거른 줄은 빼고 몇 줄인지 돌려준다', async () => {
    const p = await xlsx([['성명', '학번'], ['가', 1], ['숨김', 2], ['나', 3], [], ['거름', 4]], (ws) => {
      ws.getRow(3).hidden = true; ws.getRow(5).hidden = true; ws.getRow(6).hidden = true;
      ws.autoFilter = 'A1:B6';
    });
    const r = await readRoster(p);
    assert.deepEqual(r.rows.map((x) => [x.line, x.values[0]]), [[2, '가'], [4, '나']]);
    assert.equal(r.hidden, 2); // 숨긴 빈 줄은 세지 않는다
    assert.equal((await planMerge({ template: form, roster: r, outDir: dir() })).hidden, 2);
    assert.equal((await readRoster(csv('성명\n가\n'))).hidden, 0);
  });

  test('열 이름 줄이 숨겨져 있으면 그것도 센다', async () => {
    const p = await xlsx([['성명', '학번'], ['가', 1], ['나', 2]], (ws) => { ws.getRow(1).hidden = true; });
    const r = await readRoster(p);
    assert.deepEqual([r.columns, r.rows.map((x) => x.line), r.hidden], [['가', '1'], [3], 1]);
  });

  test('서식만 있는 빈 줄과 열 전체 유효성 검사가 많아도 빨리 읽는다', async () => {
    const p = await xlsx([['성명', '학번'], ['가', 1]]);
    await patch(p, 'xl/worksheets/sheet1.xml', (xml) => {
      const empty = Array.from({ length: 200_000 }, (_, i) => {
        const r = i + 3;
        return `<row r="${r}">${'ABCDEFGHIJ'.split('').map((c) => `<c r="${c}${r}" s="0"/>`).join('')}</row>`;
      }).join('');
      const checks = Array.from({ length: 10 }, (_, i) => `<dataValidation type="list" sqref="${'CDEFGHIJKL'[i]}1:${'CDEFGHIJKL'[i]}1048576"><formula1>"a,b"</formula1></dataValidation>`).join('');
      return xml.replace('</sheetData>', `${empty}<row r="300000"><c r="A300000" t="inlineStr"><is><t>끝</t></is></c></row></sheetData><dataValidations count="10">${checks}</dataValidations>`);
    });
    const start = Date.now();
    const r = await readRoster(p);
    assert.ok(Date.now() - start < 20_000, `${Date.now() - start} ms`);
    assert.deepEqual(r.rows.map((x) => [x.line, x.values[0]]), [[2, '가'], [300000, '끝']]);
  });
});

describe('작은 것들', () => {
  test('같은 이름 1,000줄 + 이미 있는 파일: 번호를 기억해 확인 횟수가 줄 수에 비례', async () => {
    let calls = 0;
    const out = dir();
    const taken = new Set([join(out, '가.hwpx'), ...Array.from({ length: 999 }, (_, i) => join(out, `가 (${i + 2}).hwpx`))]);
    const p = await plan(`성명,학번\n${'가,1\n'.repeat(1000)}`, { name: '{{성명}}', outDir: out, exists: (x) => { calls++; return taken.has(x); } });
    assert.equal(basename(p.items[999].out), '가 (2000).hwpx');
    assert.ok(calls < 3000, String(calls));
  });

  test('멈춘 뒤에는 PDF 변환을 시작하지 않는다', async () => {
    const p = await plan('성명,학번\n가,1\n나,2\n');
    let asked = 0; let converted = 0;
    const { results } = await runMerge(p, { pdf: true, convert: async () => { converted++; }, isCancelled: () => ++asked > 1 });
    assert.equal(converted, 0);
    assert.deepEqual(results.map((r) => r.status), ['ok', 'cancelled']);
    assert.match(results[0].notes.join(), /PDF/);
  });

  test('계획 뒤에 같은 이름의 폴더가 생기면 다음 번호', async () => {
    const p = await plan('성명,학번\n가,1\n', { name: '{{성명}}' });
    mkdirSync(join(p.outDir, '가.hwpx'));
    const { results } = await runMerge(p);
    assert.equal(results[0].status, 'ok', results[0].notes.join());
    assert.equal(basename(results[0].out), '가 (2).hwpx');
  });

  test('보고서: 만들지 못한 줄은 파일 칸이 비고, 폴더·확장자 문제는 한국어로', () => {
    const rows = ['fail', 'cancelled'].map((status) => ({ line: 2, out: 'C:\\x.hwpx', status, notes: [], pdf: null }));
    assert.doesNotMatch(mergeReportCsv(rows), /x\.hwpx/);
    assert.throws(() => writeMergeReport(join(dir(), '없는 폴더', 'r.csv'), rows), code('NO_FOLDER'));
    assert.throws(() => writeMergeReport(join(dir(), '보고서'), rows), code('BAD_REPORT'));
    const existing = join(dir(), '보고서');
    writeFileSync(existing, 'keep');
    assert.throws(() => writeMergeReport(existing, rows), code('BAD_REPORT'));
    assert.equal(readFileSync(existing, 'utf8'), 'keep');
  });
});

describe('다른 프로그램이 만든 명단', () => {
  const CALC = '<calcPr calcId="124519" fullCalcOnLoad="1"/>';
  const list = async (name, wbAfter, zero = 0) => { const p = join(dir(), name); await makeXlsx(p, [{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '금액')) + row(2, str('A2', '가'), fml('B2', '100*2', 200)) + row(3, str('A3', '나'), fml('B3', '100*3', zero)) }], { wbAfter }); return p; };

  test('작은따옴표로 적은 속성도 제자리에 읽는다', async () => {
    const p = join(dir(), 'q.xlsx');
    await makeXlsx(p, [{ name: 'S', data: row(1, str('A1', '이름'), str('D1', '전화')) + row(2, str('A2', '가'), num('D2', 1012345678, 5)) }]);
    const z = await JSZip.loadAsync(readFileSync(p));
    for (const n of ['xl/worksheets/sheet1.xml', 'xl/styles.xml', 'xl/workbook.xml']) z.file(n, (await z.file(n).async('string')).replace(/="([^"]*)"/g, "='$1'"));
    writeFileSync(p, await z.generateAsync({ type: 'nodebuffer' }));
    const r = await readRoster(p);
    assert.deepEqual([r.columns, r.rows[0].values], [['이름', 'B열', 'C열', '전화'], ['가', '', '', '01012345678']]);
  });

  test('계산하지 않고 0을 적어 둔 수식(XlsxWriter)이나 결과가 없는 수식은 채우지 않고 알린다', async () => {
    const t = join(dir(), 'f.docx'); await createDocument(t, '{{이름}} {{금액}}'); const to = (roster, more) => planMerge({ template: t, roster, outDir: dir(), ...more });
    for (const zero of [0, '0.0', '']) {
      const r = await readRoster(await list('w.xlsx', CALC, zero));
      assert.deepEqual(r.rows.map((x) => x.values), [['가', '200'], ['나', '']]);
      await assert.rejects(to(r), (e) => e.code === 'NOT_CALCULATED' && /수식 1칸.*B3.*Excel에서 열어 저장/.test(e.message));
      await assert.rejects(to(r, { map: { 금액: '' }, name: '{{금액}}' }), { code: 'NOT_CALCULATED' });
      assert.equal((await to(r, { map: { 금액: '' } })).items.length, 2, '쓰지 않는 열이면 된다');
    }
    // 진짜 0: Excel이 저장한 파일
    for (const wbAfter of ['', '<calcPr calcId="191029"/>', '<calcPr calcId="191029" fullCalcOnLoad="1"/>']) assert.deepEqual((await to(await readRoster(await list('x.xlsx', wbAfter)))).items.map((x) => x.values.금액), ['200', '0']);
    // 모든 칸이 그런 줄도 빠뜨리지 않는다
    const p = join(dir(), 'all.xlsx'); await makeXlsx(p, [{ name: 'S', data: row(1, str('A1', '이름'), str('B1', '금액')) + row(2, fml('A2', 'C1&amp;"a"', 0), fml('B2', '1+1', 0)) }], { wbAfter: CALC });
    assert.equal((await readRoster(p)).rows.length, 1);
  });
});
