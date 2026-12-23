// mcp.test.mjs — MCP 서버를 실제로 띄워(stdio) SDK 클라이언트로 도구를 호출한다.
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { MANUSCRIPT, COM_TESTS, ROOT, tempDir, isPng, pngSize } from './helpers/fixtures.mjs';

const SERVER = join(ROOT, 'src', 'mcp', 'server.mjs');
const CLI = join(ROOT, 'src', 'cli.mjs');
// 서버가 등록하는 도구: 공통 office_* + 형식마다(src/mcp/tools/*.mjs) 살펴보기·편집 한 쌍.
// 도구를 더하거나 빼면 여기도 고쳐야 한다 (빠지거나 늘어난 도구를 잡는다).
const COMMON_TOOLS = ['office_status', 'office_info', 'office_read', 'office_fields', 'office_fill', 'office_replace',
  'office_set_cells', 'office_convert', 'office_create', 'office_page_image', 'office_find_pii', 'office_mask_pii', 'office_hwpx_batch', 'office_merge', 'office_pdf_tools'];
const FORMATS = ['hwp', 'word', 'ppt', 'excel'];
const TOOLS = [...COMMON_TOOLS, ...FORMATS.flatMap((f) => [`${f}_inspect`, `${f}_edit`])];
const HANGUL = /[가-힣]/;

const tmp = tempDir('officekit-mcp-');

async function connect(args, env) {
  const client = new Client({ name: 'office-kit-test', version: '1.0.0' });
  const transport = new StdioClientTransport({ command: process.execPath, args, cwd: tmp.dir, stderr: 'pipe', ...(env ? { env: { ...process.env, ...env } } : {}) });
  const errors = [];
  transport.stderr?.on('data', (d) => errors.push(String(d)));
  await client.connect(transport);
  return { client, errors };
}

let client;
let serverLog;
before(async () => { ({ client, errors: serverLog } = await connect([SERVER])); });
after(async () => { await client?.close(); tmp.cleanup(); });

const call = (name, args = {}) => client.callTool({ name, arguments: args }, undefined, { timeout: 180_000 });
const textOf = (r) => r.content.filter((c) => c.type === 'text').map((c) => c.text).join('\n');
async function ok(name, args) {
  const r = await call(name, args);
  assert.ok(!r.isError, `${name} 실패: ${textOf(r)}`);
  return textOf(r);
}
async function fails(name, args, re) {
  const r = await call(name, args);
  assert.equal(r.isError, true, `${name}가 실패해야 함: ${textOf(r)}`);
  assert.match(textOf(r), re);
  return textOf(r);
}

describe('도구 목록', () => {
  test(`${TOOLS.length}개 도구 (공통 ${COMMON_TOOLS.length} + 형식별 ${FORMATS.length * 2}), 한국어 설명`, async () => {
    const { tools } = await client.listTools();
    assert.deepEqual(tools.map((t) => t.name).sort(), [...TOOLS].sort());
    for (const t of tools) {
      assert.match(t.title ?? '', HANGUL, `${t.name} 제목`);
      assert.match(t.description ?? '', HANGUL, `${t.name} 설명`);
      assert.equal(t.inputSchema.type, 'object', t.name);
      for (const [k, v] of Object.entries(t.inputSchema.properties ?? {})) assert.match(v.description ?? '', HANGUL, `${t.name}.${k} 설명`);
    }
    // 형식별 도구: 모듈(src/mcp/tools/*.mjs)마다 한 쌍. 살펴보기는 읽기 전용, 편집은 path + operations 필수
    const modules = readdirSync(join(ROOT, 'src', 'mcp', 'tools')).filter((f) => f.endsWith('.mjs')).map((f) => f.slice(0, -4));
    assert.deepEqual(modules.sort(), [...FORMATS].sort(), '도구 모듈과 FORMATS가 다름');
    const byName = Object.fromEntries(tools.map((t) => [t.name, t]));
    for (const f of FORMATS) {
      const inspect = byName[`${f}_inspect`];
      const edit = byName[`${f}_edit`];
      assert.equal(inspect.annotations?.readOnlyHint, true, `${f}_inspect readOnlyHint`);
      assert.ok(inspect.inputSchema.required?.includes('path'), `${f}_inspect path`);
      assert.equal(edit.annotations?.destructiveHint, true, `${f}_edit destructiveHint`);
      for (const k of ['path', 'operations']) assert.ok(edit.inputSchema.required?.includes(k), `${f}_edit ${k}`);
    }
    const create = tools.find((t) => t.name === 'office_create');
    assert.match(create.description, /---page---/);
    assert.match(create.description, /\{\{필드\}\}/);
    const edit = tools.find((t) => t.name === 'hwp_edit');
    assert.ok(JSON.stringify(edit.inputSchema).includes('add_table'));
  });

  test('office_status', async () => {
    const t = await ok('office_status');
    assert.match(t, /설치된 프로그램/);
    assert.match(t, /한글 자동화 보안 모듈/);
  });
});

describe('한글 문서 흐름', () => {
  test('office_create (작업 폴더 기준 상대 경로) + 덮어쓰기 거부', async () => {
    const t = await ok('office_create', { output: 'report.hwp', markdown: MANUSCRIPT });
    assert.match(t, /report\.hwp/);
    assert.ok(existsSync(tmp.path('report.hwp')));
    await fails('office_create', { output: 'report.hwp', markdown: '# x' }, /이미 있는 파일/);
    await ok('office_create', { output: 'sub/dir/new.hwpx', markdown: '# 새 문서', overwrite: true });
    assert.ok(existsSync(tmp.path('sub/dir/new.hwpx')));
  });

  test('office_info / office_fields', async () => {
    const info = await ok('office_info', { path: 'report.hwp' });
    assert.match(info, /한글/);
    assert.match(info, /"pages": 2/);
    const fields = await ok('office_fields', { path: tmp.path('report.hwp') });
    assert.match(fields, /담당자 \[누름틀\]/);
  });

  test('office_read: 구조 + 본문', async () => {
    const t = await ok('office_read', { path: 'report.hwp' });
    assert.match(t, /끝까지 읽음/);
    assert.match(t, /\[구조\]/);
    assert.match(t, /표 1 \(3행×2열\)/);
    assert.match(t, /분기 보고/);
  });

  test('office_replace → office_fill (다른 파일로 저장)', async () => {
    let t = await ok('office_replace', { path: 'report.hwp', replacements: [{ find: '매출', replace: '수익' }], output: 'filled.hwpx' });
    assert.match(t, /2곳 바꿈/);
    t = await ok('office_fill', { path: 'filled.hwpx', values: { 담당자: '홍길동', 없는칸: '?' } });
    assert.match(t, /채움 1개: 담당자/);
    assert.match(t, /못 찾음 1개: 없는칸/);
    const read = await ok('office_read', { path: 'filled.hwpx' });
    assert.ok(read.includes('홍길동') && read.includes('수익 증가') && !read.includes('매출'), read);
    assert.ok((await ok('office_read', { path: 'report.hwp' })).includes('매출'), '원본이 바뀜');
  });

  test('office_convert hwpx → hwp', async () => {
    const t = await ok('office_convert', { path: 'filled.hwpx', output: 'filled.hwp' });
    assert.match(t, /변환 완료/);
    assert.ok(existsSync(tmp.path('filled.hwp')));
    await fails('office_convert', { path: 'filled.hwp', output: 'filled.hwp' }, /다른 경로/);
  });

  test('office_page_image: 그림 + 설명', async () => {
    const r = await call('office_page_image', { path: 'filled.hwp', page: 2, dpi: 72 });
    assert.ok(!r.isError, textOf(r));
    const img = r.content.find((c) => c.type === 'image');
    assert.equal(img.mimeType, 'image/png');
    const png = Buffer.from(img.data, 'base64');
    assert.ok(isPng(png));
    assert.ok(Math.abs(pngSize(png).width - 595) <= 2, JSON.stringify(pngSize(png)));
    assert.match(textOf(r), /2\/2쪽/);
    await fails('office_page_image', { path: 'filled.hwp', page: 5 }, /범위를 벗어났습니다/);
  });

  test('hwp_edit: 여러 작업을 한 번에 저장', async () => {
    const t = await ok('hwp_edit', {
      path: 'report.hwp',
      output: 'edited.hwpx',
      operations: [
        { op: 'add_page_break' },
        { op: 'add_heading', text: '추가 장', level: 2 },
        { op: 'add_paragraph', text: '굵은 파란 문단', style: { bold: true, color: '#0000ff', align: 'center' } },
        { op: 'add_table', rows: [['구분', '수량'], ['사과', 3]] },
        { op: 'add_field', name: '서명', label: '서명' },
        { op: 'replace', find: '비용', replace: '지출' },
        { op: 'fill', values: { 담당자: '이영희', 서명: '김철수', 없는칸: 'x' } },
      ],
    });
    assert.match(t, /2곳/);
    assert.match(t, /채우기: 담당자, 서명 \/ 못 찾음: 없는칸/);
    assert.match(t, /저장: .*edited\.hwpx \(3쪽\)/);
    const read = await ok('office_read', { path: 'edited.hwpx' });
    for (const w of ['추가 장', '굵은 파란 문단', '사과', '이영희', '김철수', '지출 절감']) assert.ok(read.includes(w), `${w} 없음\n${read}`);
    assert.match(read, /표 2개/);
    const fields = await ok('office_fields', { path: 'edited.hwpx' });
    assert.match(fields, /서명 \[누름틀\] 현재값: 김철수/);
    const img = await call('office_page_image', { path: 'edited.hwpx', page: 3 });
    assert.ok(!img.isError, textOf(img));
  });

  test('hwp_edit: 잘못된 입력은 저장하지 않음', async () => {
    await fails('hwp_edit', { path: 'report.hwp', operations: [{ op: 'add_heading', text: 'x', level: 9 }] }, /입력값이 올바르지 않습니다/);
    await fails('hwp_edit', { path: 'report.hwp', operations: [{ op: 'explode' }] }, /입력값이 올바르지 않습니다/);
    await fails('hwp_edit', { path: 'report.hwp', operations: [{ op: 'add_page_break' }], output: 'x.docx' }, /\.hwp 또는 \.hwpx/);
    assert.ok(!existsSync(tmp.path('x.docx')));
  });
});

describe('다른 형식 (파일 엔진)', () => {
  test('docx 만들기·읽기·바꾸기·채우기', async () => {
    await ok('office_create', { output: 'memo.docx', markdown: MANUSCRIPT });
    let t = await ok('office_replace', { path: 'memo.docx', replacements: [{ find: '비용', replace: '지출' }], engine: 'file' });
    assert.match(t, /2곳 바꿈 \(엔진: file\)/);
    t = await ok('office_fields', { path: 'memo.docx', engine: 'file' });
    assert.match(t, /담당자 \[placeholder\]/);
    t = await ok('office_fill', { path: 'memo.docx', values: { 담당자: '최수진' }, engine: 'file' });
    assert.match(t, /채움 1개/);
    const read = await ok('office_read', { path: 'memo.docx' });
    assert.ok(read.includes('최수진') && read.includes('지출 절감'), read);
    assert.match(read, /표 1개/);
  });

  test('xlsx 셀 쓰기 + 잘못된 주소', async () => {
    await ok('office_create', { output: 'book.xlsx', markdown: MANUSCRIPT });
    const t = await ok('office_set_cells', { path: 'book.xlsx', cells: { D1: 10, D2: '=D1*3' }, sheet: 'Sheet1', engine: 'file' });
    assert.match(t, /셀 2개/);
    const read = await ok('office_read', { path: 'book.xlsx' });
    assert.match(read, /시트 1개: Sheet1/);
    assert.ok(read.includes('=D1*3'));
    await fails('office_set_cells', { path: 'book.xlsx', cells: { '가1': 1 }, engine: 'file' }, /셀 주소가 올바르지 않습니다/);
  });

  test('office_read: 긴 문서는 offset으로 나눠 읽고 잘림 없음', async () => {
    const lines = Array.from({ length: 2000 }, (_, i) => `${i + 1}번째 문단입니다. 긴 문서 나눠 읽기 확인용 글자.`);
    await ok('office_create', { output: 'long.docx', markdown: lines.join('\n') });
    const first = await ok('office_read', { path: 'long.docx', max_chars: 20000 });
    const total = Number(first.match(/전체 (\d+)자/)[1]);
    assert.ok(total > 60000, `total=${total}`);
    let offset = 0;
    let body = '';
    for (let guard = 0; guard < 10; guard++) {
      const t = guard === 0 ? first : await ok('office_read', { path: 'long.docx', offset, max_chars: 20000 });
      body += t.split('[본문]\n')[1].split('\n\n[계속]')[0];
      const next = t.match(/다음: offset=(\d+)/);
      if (!next) { assert.match(t, /끝까지 읽음/); break; }
      offset = Number(next[1]);
    }
    assert.equal(body.length, total);
    assert.ok(body.includes('2000번째 문단입니다'));
    await fails('office_read', { path: 'long.docx', offset: total + 10 }, /offset/);
  });
});

describe('저장 경로 제한 (AI가 아무 데나 쓰지 못하게)', () => {
  test('문서가 아닌 확장자는 거부하고 폴더도 만들지 않음', async () => {
    await ok('office_create', { output: 'guard.docx', markdown: MANUSCRIPT });
    await fails('office_fill', { path: 'guard.docx', values: { 없는칸: 'x' }, output: '../evil.cmd', engine: 'file' }, /\.cmd 파일로는 저장할 수 없습니다/);
    assert.ok(!existsSync(join(tmp.dir, '..', 'evil.cmd')));
    await fails('office_replace', { path: 'guard.docx', replacements: [{ find: '매출', replace: 'x' }], output: 'deep/new/x.ps1', engine: 'file' }, /\.ps1 파일로는/);
    assert.ok(!existsSync(tmp.path('deep')), '폴더가 만들어짐');
    await fails('office_convert', { path: 'guard.docx', output: 'run.bat' }, /\.bat 파일로는/);
    await fails('office_create', { output: 'x.html', markdown: '# x' }, /\.html 파일로는/);
    await fails('hwp_edit', { path: 'report.hwp', operations: [{ op: 'add_page_break' }], output: 'x.cmd' }, /\.hwp 또는 \.hwpx/);
  });

  test('이미 있는 다른 파일은 overwrite=true일 때만 덮어씀', async () => {
    writeFileSync(tmp.path('victim.docx'), '사용자의 다른 파일');
    await fails('office_fill', { path: 'guard.docx', values: { 담당자: 'x' }, output: 'victim.docx', engine: 'file' }, /이미 있는 파일.*overwrite=true/);
    assert.equal(readFileSync(tmp.path('victim.docx'), 'utf8'), '사용자의 다른 파일');
    await ok('office_fill', { path: 'guard.docx', values: { 담당자: 'x' }, output: 'victim.docx', overwrite: true, engine: 'file' });
    await fails('office_convert', { path: 'report.hwp', output: 'filled.hwpx' }, /이미 있는 파일/);
    await ok('office_convert', { path: 'report.hwp', output: 'filled.hwpx', overwrite: true });
    // 원본 자리에 그대로 쓰는 것은 허용
    await ok('office_replace', { path: 'guard.docx', replacements: [{ find: '매출', replace: '수익' }], engine: 'file' });
  });

  test('변환할 수 없는 형식은 프로그램을 띄우기 전에 한국어로 알림', async () => {
    await fails('office_convert', { path: 'guard.docx', output: 'guard.hwpx' }, /Word 문서는 \.hwpx 형식으로 바꿀 수 없습니다/);
    const { tools } = await client.listTools();
    assert.match(tools.find((t) => t.name === 'office_convert').description, /한글\(hwp\/hwpx\)로 바꿀 수 없다/);
  });

  test('OFFICEKIT_WRITE_ROOTS: 허락한 폴더 안에만 저장', async () => {
    const root = tmp.path('allowed');
    const { client: c } = await connect([SERVER], { OFFICEKIT_WRITE_ROOTS: root });
    const run = (name, args) => c.callTool({ name, arguments: args }, undefined, { timeout: 60_000 });
    try {
      let r = await run('office_create', { output: 'allowed/a.docx', markdown: MANUSCRIPT });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_replace', { path: 'allowed/a.docx', replacements: [{ find: '매출', replace: '수익' }], engine: 'file' });
      assert.ok(!r.isError, textOf(r));
      for (const [name, args] of [
        ['office_replace', { path: 'allowed/a.docx', replacements: [{ find: '수익', replace: 'x' }], output: 'outside.docx', engine: 'file' }],
        ['office_replace', { path: 'allowed/a.docx', replacements: [{ find: '수익', replace: 'x' }], output: 'allowed/../outside.docx', engine: 'file' }],
        ['office_replace', { path: 'guard.docx', replacements: [{ find: '수익', replace: 'x' }], engine: 'file' }],
        ['office_create', { output: 'outside.hwp', markdown: '# x' }],
        ['office_convert', { path: 'allowed/a.docx', output: 'outside.pdf' }],
        ['hwp_edit', { path: 'report.hwp', operations: [{ op: 'add_page_break' }] }],
      ]) {
        r = await run(name, args);
        assert.equal(r.isError, true, `${name} ${JSON.stringify(args)} 가 실패해야 함`);
        assert.match(textOf(r), /폴더 안에만 저장할 수 있습니다/);
      }
      assert.ok(!existsSync(tmp.path('outside.docx')) && !existsSync(tmp.path('outside.hwp')));
      r = await run('office_read', { path: 'guard.docx' });
      assert.ok(!r.isError, '읽기는 막지 않음');
    } finally { await c.close(); }
  });
});

describe('개인정보 · HWPX 일괄 변환', () => {
  test('office_find_pii → office_mask_pii: 가린 사본, 원본 그대로', async () => {
    await ok('office_create', { output: 'pii.docx', markdown: '# 명단\n\n홍길동 010-1234-5678, 900101-1234567\n\n메일 hong@example.com' });
    const found = await ok('office_find_pii', { path: 'pii.docx' });
    assert.match(found, /3가지/);
    assert.match(found, /900101-1\*{6}/);
    const masked = await ok('office_mask_pii', { path: 'pii.docx', types: ['rrn', 'mobile'] });
    assert.match(masked, /pii_가림\.docx/);
    assert.match(masked, /남지 않은 것을 확인/);
    const read = await ok('office_read', { path: 'pii_가림.docx' });
    assert.ok(read.includes('010-****-5678') && read.includes('hong@example.com') && !read.includes('900101-1234567'), read);
    assert.match(await ok('office_read', { path: 'pii.docx' }), /900101-1234567/);
    await fails('office_mask_pii', { path: 'pii.docx', output: 'pii.docx' }, /덮어쓰|이미 있는 파일/);
  });

  test('열지 못한 개체가 있으면 찾기도 가리기도 이름을 알리고, 남지 않았다고 말하지 않는다', async () => {
    await ok('office_create', { output: 'obj.docx', markdown: '홍길동 010-1234-5678' });
    const z = await JSZip.loadAsync(readFileSync(tmp.path('obj.docx'))); z.file('word/embeddings/x.bin', Buffer.from([1, 0, 2, 0, 9]));
    writeFileSync(tmp.path('obj.docx'), await z.generateAsync({ type: 'nodebuffer' }));
    assert.match(await ok('office_find_pii', { path: 'obj.docx' }), /개체 1개는 확인하지 못했습니다: word\/embeddings\/x\.bin/);
    assert.match(await ok('office_find_pii', { path: 'obj.docx', types: ['card'] }), /찾지 못했어요[^]*x\.bin/);
    const masked = await ok('office_mask_pii', { path: 'obj.docx' });
    assert.match(masked, /개체 1개는 확인하지 못했습니다: word\/embeddings\/x\.bin/); assert.match(masked, /확인하지 못한 곳이 있다/);
    assert.doesNotMatch(masked, /남지 않은 것을 확인/);
  });

  test('본문을 열지 못했으면 찾지 못했다고 하지 않고 그것부터 말한다', async () => {
    const z = await JSZip.loadAsync(readFileSync(tmp.path('obj.docx'))); z.file('word/document.xml', await z.file('word/document.xml').async('string') + ' '.repeat(210 * 1048576));
    writeFileSync(tmp.path('huge.docx'), await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
    const found = await ok('office_find_pii', { path: 'huge.docx' });
    assert.match(found, /^본문을 확인하지 못했습니다[^]*word\/document\.xml/); assert.doesNotMatch(found, /찾지 못했/);
    await fails('office_mask_pii', { path: 'huge.docx' }, /본문을 확인하지 못했습니다/);
    // 본문 말고 다른 곳에서 찾은 것이 있어도
    const y = await JSZip.loadAsync(readFileSync(tmp.path('huge.docx'))); y.file('customXml/item1.xml', '<a>010-1234-5678</a>');
    writeFileSync(tmp.path('huge.docx'), await y.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
    assert.match(await ok('office_find_pii', { path: 'huge.docx' }), /^본문을 확인하지 못했습니다[^]*1가지/);
    assert.match(await ok('office_mask_pii', { path: 'huge.docx' }), /참고: 본문을 확인하지 못했습니다[^]*모두 가렸다고 말하지 말 것/);
  });

  test('office_hwpx_batch: 폴더의 hwp → hwpx + 보고서', async () => {
    mkdirSync(tmp.path('batch/sub'), { recursive: true });
    copyFileSync(join(ROOT, 'examples', '신청서.hwp'), tmp.path('batch/a.hwp'));
    copyFileSync(join(ROOT, 'examples', '신청서_채움.hwp'), tmp.path('batch/sub/b.hwp'));
    const t = await ok('office_hwpx_batch', { paths: ['batch'], report: 'batch/결과.csv' });
    assert.match(t, /2개: 같음 2/);
    assert.ok(existsSync(tmp.path('batch/a.hwpx')) && existsSync(tmp.path('batch/sub/b.hwpx')));
    assert.match(readFileSync(tmp.path('batch/결과.csv'), 'utf8'), /같음/);
    assert.match(await ok('office_hwpx_batch', { paths: ['batch/a.hwp'] }), /건너뜀 1/);
  });
});

describe('앱 안 AI 대화의 제한 (열린 문서만 고치기, 그 폴더만 읽기)', () => {
  test('OFFICEKIT_EDIT_FILES·READ_ROOTS: 다른 기존 파일은 덮어쓰지 않고, 새로 만든 파일은 다시 고칠 수 있다', async () => {
    const root = tmp.path('ai-only');
    mkdirSync(root, { recursive: true });
    const opened = join(root, '열린.docx');
    const other = join(root, '다른.docx');
    const { client: setup } = await connect([SERVER]);
    try {
      for (const f of [opened, other, tmp.path('밖.docx')]) {
        const r = await setup.callTool({ name: 'office_create', arguments: { output: f, markdown: '# 제목\n\n본문', overwrite: true } }, undefined, { timeout: 60_000 });
        assert.ok(!r.isError, textOf(r));
      }
    } finally { await setup.close(); }
    const otherBefore = readFileSync(other);
    const { client: c } = await connect([SERVER], { OFFICEKIT_WRITE_ROOTS: root, OFFICEKIT_READ_ROOTS: root, OFFICEKIT_EDIT_FILES: opened });
    const run = (name, args) => c.callTool({ name, arguments: args }, undefined, { timeout: 60_000 });
    try {
      let r = await run('office_replace', { path: opened, replacements: [{ find: '본문', replace: '고친 본문' }], engine: 'file' });
      assert.ok(!r.isError, `열린 문서는 고친다: ${textOf(r)}`);
      r = await run('office_replace', { path: other, replacements: [{ find: '본문', replace: '망가뜨림' }], engine: 'file' });
      assert.equal(r.isError, true, '다른 기존 문서는 고치지 않는다');
      assert.match(textOf(r), /열린 문서와 이번에 새로 만든 파일만/);
      r = await run('office_create', { output: other, markdown: '# 덮어쓰기', overwrite: true });
      assert.equal(r.isError, true, 'overwrite=true여도 다른 문서는 덮어쓰지 않는다');
      assert.deepEqual(readFileSync(other), otherBefore);
      r = await run('office_create', { output: join(root, '새 문서.docx'), markdown: '# 새 문서' });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_replace', { path: join(root, '새 문서.docx'), replacements: [{ find: '새', replace: '다시 고친' }], engine: 'file' });
      assert.ok(!r.isError, `이번에 만든 파일은 다시 고친다: ${textOf(r)}`);
      r = await run('office_read', { path: tmp.path('밖.docx') });
      assert.equal(r.isError, true, '그 폴더 밖은 읽지 않는다');
      assert.match(textOf(r), /폴더 안의 파일만 읽을 수 있습니다/);
    } finally { await c.close(); }
  });
});

describe('앱 안 AI 대화: 경로에 ;가 있을 때', () => {
  test('OFFICEKIT_EDIT_FILES가 JSON 배열이면 ;로 자르지 않는다', async () => {
    const root = tmp.path('ai;semi');
    mkdirSync(root, { recursive: true });
    const opened = join(root, '열린;문서.docx');
    const { client: setup } = await connect([SERVER]);
    try {
      const r = await setup.callTool({ name: 'office_create', arguments: { output: opened, markdown: '# 제목\n\n본문', overwrite: true } }, undefined, { timeout: 60_000 });
      assert.ok(!r.isError, textOf(r));
    } finally { await setup.close(); }
    const { client: c } = await connect([SERVER], { OFFICEKIT_WRITE_ROOTS: JSON.stringify([root]), OFFICEKIT_READ_ROOTS: JSON.stringify([root]), OFFICEKIT_EDIT_FILES: JSON.stringify([opened]) });
    try {
      const r = await c.callTool({ name: 'office_create', arguments: { output: opened, markdown: '# 덮어쓰기', overwrite: true } }, undefined, { timeout: 60_000 });
      assert.ok(!r.isError, textOf(r));
    } finally { await c.close(); }
  });
});

describe('PDF 도구', () => {
  test('office_pdf_tools: 합치기 → 쪽 뽑기 → 돌리기', async () => {
    copyFileSync(join(ROOT, 'test', 'fixtures', 'pdf', '신청서.pdf'), tmp.path('p1.pdf'));
    copyFileSync(join(ROOT, 'test', 'fixtures', 'pdf', '신청서.pdf'), tmp.path('p2.pdf'));
    assert.match(await ok('office_pdf_tools', { action: 'merge', paths: ['p1.pdf', 'p2.pdf'], output: 'm.pdf' }), /\(4쪽\)/);
    assert.match(await ok('office_pdf_tools', { action: 'extract', paths: ['m.pdf'], pages: '2-3', output: 'e.pdf' }), /\(2쪽\)/);
    assert.match(await ok('office_pdf_tools', { action: 'rotate', paths: ['e.pdf'], degrees: 180, output: 'r.pdf' }), /\(2쪽\)/);
    await fails('office_pdf_tools', { action: 'extract', paths: ['m.pdf'], pages: '9', output: 'x.pdf' }, /범위를 벗어났습니다/);
    await fails('office_pdf_tools', { action: 'merge', paths: ['p1.pdf', 'p2.pdf'], output: 'm.pdf' }, /이미 있는 파일/);
  });
});

describe('hwp_edit 세부', () => {
  test('{{ 이름 }} 띄어 쓴 자리표시자 채우기, 대소문자 구분 바꾸기', async () => {
    await ok('office_create', { output: 'space.hwpx', markdown: ['# 제목', '신청인 {{ 이름 }} 입니다', 'AI said the main idea.'].join('\n') });
    const t = await ok('hwp_edit', { path: 'space.hwpx', operations: [
      { op: 'fill', values: { 이름: '최수진' } },
      { op: 'replace', find: 'AI', replace: '인공지능' },
    ] });
    assert.match(t, /채우기: 이름/);
    assert.match(t, /'AI' → '인공지능': 1곳/);
    const read = await ok('office_read', { path: 'space.hwpx' });
    assert.ok(read.includes('신청인 최수진 입니다') && read.includes('인공지능 said the main idea.'), read);
  });
});

describe('오류 처리', () => {
  test('없는 파일', async () => {
    for (const [name, args] of [
      ['office_read', { path: 'nope.hwp' }],
      ['office_info', { path: 'nope.docx' }],
      ['office_fill', { path: 'nope.hwp', values: { a: 'b' } }],
      ['office_page_image', { path: 'nope.hwp' }],
      ['hwp_edit', { path: 'nope.hwp', operations: [{ op: 'add_page_break' }] }],
    ]) await fails(name, args, /파일이 없습니다/);
  });

  test('필수 인수 누락은 한국어 검증 오류', async () => {
    const t = await fails('office_read', {}, /입력값이 올바르지 않습니다/);
    assert.match(t, /'path' 값이 필요합니다/);
  });

  test("검증 오류의 영어 경로 꼬리(' at 경로')는 '(위치: 경로)'로", async () => {
    let t = await fails('hwp_edit', { path: 'report.hwp', operations: [{ op: 'explode' }] }, /알 수 없는 작업\(op\)/);
    assert.match(t, /\(위치: operations\[0\]\.op\)$/);
    assert.doesNotMatch(t, / at operations/);
    t = await fails('office_page_image', { path: 'report.hwp', page: 0 }, /값이 너무 작습니다 \(1 이상\) \(위치: page\)$/);
    assert.doesNotMatch(t, /Too small| at page/);
    // 문제가 여럿이면 줄마다
    const { koreanError } = await import('../src/mcp/server.mjs');
    const msg = koreanError({ message: 'MCP error -32602: Input validation error: Invalid arguments for tool ppt_edit: '
      + '잘못된 입력 at operations[0].slide\nInvalid option: expected one of "a"|"b" at operations[1].effect\n'
      + 'Too small: expected string to have >=1 characters at values.칸 이름\nUnrecognized key: "extra" at operations[2]\n경로 없는 문제' });
    assert.equal(msg, '입력값이 올바르지 않습니다 (ppt_edit): 잘못된 입력 (위치: operations[0].slide)\n'
      + '다음 중 하나여야 합니다: "a", "b" (위치: operations[1].effect)\n너무 짧습니다 (1자 이상) (위치: values.칸 이름)\n'
      + '알 수 없는 인수: "extra" (위치: operations[2])\n경로 없는 문제');
  });

  test('stdout은 프로토콜 전용 (서버 로그는 stderr)', () => {
    assert.ok(serverLog.join('').includes('MCP 서버 시작'));
  });
});

describe('office-kit mcp (명령줄로 시작)', () => {
  test('같은 도구 목록', async () => {
    const { client: c2 } = await connect([CLI, 'mcp']);
    try {
      const { tools } = await c2.listTools();
      assert.deepEqual(tools.map((t) => t.name).sort(), [...TOOLS].sort());
      const r = await c2.callTool({ name: 'office_read', arguments: { path: 'report.hwp' } });
      assert.ok(!r.isError && textOf(r).includes('분기 보고'));
    } finally { await c2.close(); }
  });
});

describe('프로그램 엔진 (Word) — OFFICEKIT_COM_TESTS=1 일 때만', { skip: !COM_TESTS && 'OFFICEKIT_COM_TESTS=1 일 때만' }, () => {
  test('docx 기본(auto) 바꾸기·쪽 그림', { timeout: 300_000 }, async () => {
    await ok('office_create', { output: 'com.docx', markdown: MANUSCRIPT });
    const t = await ok('office_replace', { path: 'com.docx', replacements: [{ find: '매출', replace: '수익' }] });
    assert.match(t, /엔진: word/);
    const r = await call('office_page_image', { path: 'com.docx', page: 1 });
    assert.ok(!r.isError, textOf(r));
    assert.match(textOf(r), /word\+pdf/);
    const pdf = await ok('office_convert', { path: 'com.docx', output: 'com.pdf' });
    assert.match(pdf, /변환 완료/);
    assert.equal(readFileSync(tmp.path('com.pdf')).subarray(0, 4).toString(), '%PDF');
  });
});

describe('HWPX 일괄 변환도 읽기 제한·네트워크 경로 차단을 지킨다', () => {
  const sample = join(ROOT, 'examples', '신청서.hwp');
  async function restrictedRun(root, args) {
    const { client: c } = await connect([SERVER], { OFFICEKIT_WRITE_ROOTS: root, OFFICEKIT_READ_ROOTS: root });
    try { return await c.callTool({ name: 'office_hwpx_batch', arguments: args }, undefined, { timeout: 120_000 }); } finally { await c.close(); }
  }

  test('hwpx_batch는 제한 모드에서 UNC 입력을 거절한다', async () => {
    const root = tmp.path('batch-unc');
    mkdirSync(root, { recursive: true });
    const r = await restrictedRun(root, { paths: ['\\\\host\\share'] });
    assert.equal(r.isError, true);
    assert.match(textOf(r), /네트워크 경로/);
  });

  test('hwpx_batch는 읽기 허용 폴더 밖 입력을 거절한다', async () => {
    const root = tmp.path('batch-in');
    const outside = tmp.path('batch-out');
    mkdirSync(root, { recursive: true });
    mkdirSync(outside, { recursive: true });
    copyFileSync(sample, join(outside, 'x.hwp'));
    const r = await restrictedRun(root, { paths: [join(outside, 'x.hwp')] });
    assert.equal(r.isError, true);
    assert.match(textOf(r), /폴더 안의 파일만 읽을 수 있습니다/);
    assert.ok(!existsSync(join(outside, 'x.hwpx')));
  });

  test('hwpx_batch: 제한 모드에서 이름이 겹쳐 바뀐 결과도 열린 문서 밖의 기존 파일을 건드리지 않는다', async () => {
    const root = tmp.path('batch-renamed');
    for (const f of ['A', 'B', 'out']) mkdirSync(join(root, f), { recursive: true });
    copyFileSync(sample, join(root, 'A', 'x.hwp'));
    copyFileSync(sample, join(root, 'B', 'x.hwp'));
    const other = join(root, 'out', 'x (2).hwpx');
    writeFileSync(other, '사용자의 다른 파일', 'utf8');
    const { client: c } = await connect([SERVER], {
      OFFICEKIT_WRITE_ROOTS: JSON.stringify([root]), OFFICEKIT_READ_ROOTS: JSON.stringify([root]),
      OFFICEKIT_EDIT_FILES: JSON.stringify([join(root, '열린.hwpx')]),
    });
    let r;
    try {
      r = await c.callTool({ name: 'office_hwpx_batch', arguments: { paths: [join(root, 'A', 'x.hwp'), join(root, 'B', 'x.hwp')], outDir: join(root, 'out'), overwrite: true } }, undefined, { timeout: 120_000 });
    } finally { await c.close(); }
    assert.equal(readFileSync(other, 'utf8'), '사용자의 다른 파일', '열린 문서가 아닌 기존 파일을 덮어썼다');
    assert.ok(!r.isError, textOf(r));
    assert.ok(existsSync(join(root, 'out', 'x.hwpx')));
    assert.ok(existsSync(join(root, 'out', 'x (3).hwpx')));
  });

  test('hwpx_batch 보고서 csv는 overwrite=false면 기존 파일을 덮지 않는다', async () => {
    const dir = tmp.path('batch-report');
    mkdirSync(dir, { recursive: true });
    copyFileSync(sample, join(dir, 'a.hwp'));
    const csv = join(dir, '결과.csv');
    writeFileSync(csv, '원래 내용', 'utf8');
    await fails('office_hwpx_batch', { paths: [dir], report: csv }, /이미 있는 파일/);
    assert.equal(readFileSync(csv, 'utf8'), '원래 내용');
  });

  test('hwpx_batch: 제한 모드에서 결과가 이미 있는 것은 건너뛰고 나머지는 바꾼다 (전체를 막지 않는다)', async () => {
    const root = tmp.path('batch-partial');
    mkdirSync(root, { recursive: true });
    copyFileSync(sample, join(root, '하나.hwp'));
    copyFileSync(sample, join(root, '둘.hwp'));
    writeFileSync(join(root, '하나.hwpx'), '있던 결과', 'utf8');
    const { client: c } = await connect([SERVER], {
      OFFICEKIT_WRITE_ROOTS: JSON.stringify([root]), OFFICEKIT_READ_ROOTS: JSON.stringify([root]),
      OFFICEKIT_EDIT_FILES: JSON.stringify([join(root, '열린.hwpx')]),
    });
    let r;
    try {
      r = await c.callTool({ name: 'office_hwpx_batch', arguments: { paths: [root] } }, undefined, { timeout: 120_000 });
    } finally { await c.close(); }
    assert.ok(!r.isError, textOf(r));
    assert.match(textOf(r), /건너뜀 1/);
    assert.ok(existsSync(join(root, '둘.hwpx')));
    assert.equal(readFileSync(join(root, '하나.hwpx'), 'utf8'), '있던 결과');
  });
});

describe('앱 안 AI 대화: 읽기 재료(OFFICEKIT_READ_FILES)', () => {
  // 고칠 문서 폴더(edit)와 재료 폴더(mat) — 재료는 넘겨받은 그 파일만 읽고, 같은 폴더의 다른 파일은 읽지 않는다
  const base = tmp.path('read-files');
  const editDir = join(base, 'edit');
  const matDir = join(base, 'mat');
  const 공문 = join(editDir, '공문.docx');
  const 옆 = join(editDir, '옆.docx');
  const 명단 = join(matDir, '명단.docx');
  const 비밀 = join(matDir, '비밀.docx');
  const J = (v) => JSON.stringify(v);

  before(async () => {
    mkdirSync(editDir, { recursive: true });
    mkdirSync(matDir, { recursive: true });
    for (const f of [공문, 옆, 명단, 비밀]) await ok('office_create', { output: f, markdown: '# 제목\n\n본문', overwrite: true });
  });

  async function withEnv(env, fn) {
    const { client: c } = await connect([SERVER], env);
    const run = (name, args) => c.callTool({ name, arguments: args }, undefined, { timeout: 120_000 });
    try { return await fn(run); } finally { await c.close(); }
  }

  test('EDIT_FILES의 문서는 저장 폴더 밖(바꿔 연 임시 사본)이어도 고치고, 그 폴더의 다른 파일은 거절', async () => {
    const tempDir = join(base, 'converted'); mkdirSync(tempDir, { recursive: true });
    const copy = join(tempDir, '사본.docx');
    await ok('office_create', { output: copy, markdown: '# 제목\n\n본문', overwrite: true });
    await withEnv({ OFFICEKIT_WRITE_ROOTS: J([editDir]), OFFICEKIT_READ_ROOTS: J([editDir]), OFFICEKIT_EDIT_FILES: J([copy]), OFFICEKIT_READ_FILES: J([copy]) }, async (run) => {
      let r = await run('office_replace', { path: copy, replacements: [{ find: '본문', replace: '고침' }], engine: 'file' });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_create', { output: join(tempDir, '새.docx'), markdown: '# 새' });
      assert.equal(r.isError, true);
      assert.match(textOf(r), /폴더 안에만 저장/);
      r = await run('office_create', { output: join(editDir, '원본 옆 새 문서.docx'), markdown: '# 새' });
      assert.ok(!r.isError, textOf(r));
    });
  });

  test('실패한 도구가 쓰려던 이름은 만든 파일로 치지 않는다 (나중에 생긴 남의 파일을 덮어쓰지 않게)', async () => {
    const later = join(editDir, '나중.pdf');
    await withEnv({ OFFICEKIT_WRITE_ROOTS: J([editDir]), OFFICEKIT_READ_ROOTS: J([editDir]), OFFICEKIT_EDIT_FILES: J([공문]) }, async (run) => {
      let r = await run('office_pdf_tools', { action: 'extract', paths: [공문], pages: '1', output: later });
      assert.equal(r.isError, true, textOf(r));
      const pdf = await PDFDocument.create(); pdf.addPage();
      const mine = Buffer.from(await pdf.save());
      writeFileSync(later, mine); // 그 사이 사용자가 같은 이름으로 만든 파일
      const src = join(editDir, '원본.pdf'); writeFileSync(src, mine);
      r = await run('office_pdf_tools', { action: 'extract', paths: [src], pages: '1', output: later, overwrite: true });
      assert.equal(r.isError, true, '덮어쓰지 않는다');
      assert.match(textOf(r), /열린 문서와 이번에 새로 만든 파일만/);
      assert.deepEqual(readFileSync(later), mine);
    });
  });

  test("'..'으로 시작하는 폴더 이름도 허용 폴더 안으로 본다", async () => {
    const dir = join(editDir, '..메모'); mkdirSync(dir, { recursive: true });
    const f = join(dir, '메모.docx');
    await ok('office_create', { output: f, markdown: '# 메모', overwrite: true });
    await withEnv({ OFFICEKIT_WRITE_ROOTS: J([editDir]), OFFICEKIT_READ_ROOTS: J([editDir]), OFFICEKIT_EDIT_FILES: J([공문]) }, async (run) => {
      let r = await run('office_read', { path: f });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_read', { path: join(editDir, '..', 'mat', '비밀.docx') });
      assert.equal(r.isError, true, '진짜 바깥은 그대로 거절');
    });
  });

  test('READ_FILES: 다른 폴더의 재료 파일은 읽고, 그 폴더의 다른 파일은 거절', async () => {
    await withEnv({ OFFICEKIT_WRITE_ROOTS: J([editDir]), OFFICEKIT_READ_ROOTS: J([editDir]), OFFICEKIT_EDIT_FILES: J([공문]), OFFICEKIT_READ_FILES: J([공문, 명단]) }, async (run) => {
      let r = await run('office_read', { path: 명단 });
      assert.ok(!r.isError, `재료 파일은 읽는다: ${textOf(r)}`);
      r = await run('office_read', { path: 비밀 });
      assert.equal(r.isError, true, '재료 폴더의 다른 파일은 읽지 않는다');
      assert.match(textOf(r), /넘겨받은 파일/);
      r = await run('office_read', { path: 옆 });
      assert.ok(!r.isError, `고칠 문서 폴더는 그대로 읽는다: ${textOf(r)}`);
    });
  });

  test('READ_FILES만 있어도 제한 모드다 (UNC 거절)', async () => {
    await withEnv({ OFFICEKIT_READ_FILES: J([명단]) }, async (run) => {
      let r = await run('office_read', { path: '\\\\host\\share\\x.docx' });
      assert.equal(r.isError, true);
      assert.match(textOf(r), /네트워크 경로/);
      r = await run('office_read', { path: 비밀 });
      assert.equal(r.isError, true);
      assert.match(textOf(r), /넘겨받은 파일/);
    });
  });

  test('READ_FILES: 네트워크 재료는 그 파일만 (같은 공유의 다른 파일은 거절)', async () => {
    await withEnv({ OFFICEKIT_READ_FILES: J(['\\\\host\\share\\명단.docx']), OFFICEKIT_WRITE_ROOTS: J([editDir]) }, async (run) => {
      const r = await run('office_read', { path: '\\\\host\\share\\다른.docx' });
      assert.equal(r.isError, true);
      assert.match(textOf(r), /네트워크 경로/);
    });
  });

  test('인터넷 재료(READ_ROOTS 없음): 고칠 문서 폴더의 다른 파일 읽기 거절, 이번에 만든 파일은 읽는다', async () => {
    const 새 = join(editDir, '새.docx');
    await withEnv({ OFFICEKIT_WRITE_ROOTS: J([editDir]), OFFICEKIT_EDIT_FILES: J([공문]), OFFICEKIT_READ_FILES: J([공문, 명단]) }, async (run) => {
      let r = await run('office_read', { path: 옆 });
      assert.equal(r.isError, true, '고칠 문서 폴더의 다른 파일은 읽지 않는다');
      assert.match(textOf(r), /넘겨받은 파일/);
      r = await run('office_read', { path: 공문 });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_create', { output: 새, markdown: '# 새 문서' });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_read', { path: 새 });
      assert.ok(!r.isError, `이번에 만든 파일은 읽는다: ${textOf(r)}`);
    });
  });

  test('재료 전용: 출력 폴더에 새 파일만, 기존 파일·재료 덮어쓰기와 폴더 밖 쓰기는 거절', async () => {
    const before = readFileSync(명단);
    const 비밀before = readFileSync(비밀);
    await withEnv({ OFFICEKIT_WRITE_ROOTS: J([matDir]), OFFICEKIT_EDIT_FILES: '[]', OFFICEKIT_READ_FILES: J([명단]) }, async (run) => {
      let r = await run('office_create', { output: join(matDir, '결과.docx'), markdown: '# 결과\n\n본문' });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_create', { output: 비밀, markdown: '# 덮어쓰기', overwrite: true });
      assert.equal(r.isError, true, '기존 파일은 overwrite=true여도 덮어쓰지 않는다');
      assert.match(textOf(r), /이번에 새로 만든 파일만/);
      r = await run('office_replace', { path: 명단, replacements: [{ find: '본문', replace: 'x' }], engine: 'file' });
      assert.equal(r.isError, true, '재료 파일은 고치지 않는다');
      assert.deepEqual(readFileSync(명단), before);
      assert.deepEqual(readFileSync(비밀), 비밀before);
      r = await run('office_create', { output: join(editDir, '밖.docx'), markdown: '# 밖' });
      assert.equal(r.isError, true);
      assert.match(textOf(r), /다음 폴더 안에만 저장/);
    });
  });

  test('hwpx_batch: READ_FILES만 있으면 폴더 입력·재료 아닌 파일은 거절, 재료 파일은 바꾼다', async () => {
    const sample = join(ROOT, 'examples', '신청서.hwp');
    const a = join(matDir, 'a.hwp');
    const b = join(matDir, 'b.hwp');
    copyFileSync(sample, a);
    copyFileSync(sample, b);
    await withEnv({ OFFICEKIT_WRITE_ROOTS: J([matDir]), OFFICEKIT_EDIT_FILES: '[]', OFFICEKIT_READ_FILES: J([a]) }, async (run) => {
      let r = await run('office_hwpx_batch', { paths: [matDir] });
      assert.equal(r.isError, true, '폴더 입력은 거절');
      assert.match(textOf(r), /넘겨받은 파일/);
      r = await run('office_hwpx_batch', { paths: [b] });
      assert.equal(r.isError, true, '재료가 아닌 파일은 거절');
      assert.match(textOf(r), /넘겨받은 파일/);
      assert.ok(!existsSync(join(matDir, 'b.hwpx')));
      r = await run('office_hwpx_batch', { paths: [a] });
      assert.ok(!r.isError, textOf(r));
      assert.ok(existsSync(join(matDir, 'a.hwpx')));
    });
  });
});

describe('office_merge: 명단 한 줄마다 양식 한 장', () => {
  const J = JSON.stringify;
  const root = tmp.path('merge');
  const p = (...n) => join(root, ...n);
  const outside = tmp.path('merge-outside');
  const limits = (extra = {}) => ({ OFFICEKIT_WRITE_ROOTS: J([root]), OFFICEKIT_READ_ROOTS: J([root]), OFFICEKIT_EDIT_FILES: '[]', ...extra });
  async function limited(fn, extra) {
    const { client: c } = await connect([SERVER], limits(extra));
    try { return await fn((name, args) => c.callTool({ name, arguments: args }, undefined, { timeout: 60_000 })); } finally { await c.close(); }
  }
  const refused = (r, re) => { assert.equal(r.isError, true, textOf(r)); assert.match(textOf(r), re); };

  before(async () => {
    mkdirSync(root, { recursive: true });
    mkdirSync(outside, { recursive: true });
    for (const d of [root, outside]) {
      await ok('office_create', { output: join(d, '양식.docx'), markdown: '성명: {{성명}}\n\n학번: {{학번}}' });
      writeFileSync(join(d, '명단.csv'), '성명,학번,비고\n홍길동,0012,가\n김철수,,나\n', 'utf8');
    }
  });

  test('dry_run: 짝과 파일 이름만 돌려주고 아무것도 만들지 않는다', async () => {
    const t = await ok('office_merge', { template: p('양식.docx'), roster: p('명단.csv'), outDir: p('미리'), name: '{{성명}}', report: p('미리', '결과.csv'), dry_run: true });
    assert.match(t, /성명 ← 성명/);
    assert.match(t, /쓰지 않은 열: 비고/);
    assert.match(t, /2번째 줄 → 홍길동\.docx/);
    assert.match(t, /값이 빈 칸: 학번/);
    assert.ok(!existsSync(p('미리')));
  });

  test('만들기와 보고서, 짝짓기·비워 두기', async () => {
    const args = { template: p('양식.docx'), roster: p('명단.csv'), outDir: p('결과'), name: '{{성명}}', map: { 학번: '' }, report: p('결과', '보고.csv') };
    let t = await ok('office_merge', args);
    assert.match(t, /만듦 2, 실패 0/);
    assert.match(t, /학번 ← \(비워 두기\)/);
    assert.deepEqual(readdirSync(p('결과')).sort(), ['김철수.docx', '보고.csv', '홍길동.docx']);
    assert.match(await ok('office_read', { path: p('결과', '홍길동.docx') }), /성명: 홍길동/);
    t = await ok('office_merge', args);
    assert.match(t, /홍길동 \(2\)\.docx/);
    assert.match(t, /보고 \(2\)\.csv/);
  });

  test('짝이 없는 칸: 칸과 열 이름, map 쓰는 법을 알린다', async () => {
    writeFileSync(p('이름.csv'), '이름,학번\n가,1\n', 'utf8');
    const t = await fails('office_merge', { template: p('양식.docx'), roster: p('이름.csv'), outDir: p('짝') }, /짝이 없는 칸.*성명/);
    assert.match(t, /명단의 열: 이름, 학번/);
    assert.match(t, /map/);
    await fails('office_merge', { template: p('양식.docx'), roster: p('이름.csv'), outDir: p('짝'), map: { 성명: '성함' } }, /성함.*명단의 열: 이름, 학번/);
    assert.ok(!existsSync(p('짝')));
  });

  test('줄이 많으면 앞부분만 적고 몇 줄 줄였는지 알린다', async () => {
    writeFileSync(p('많음.csv'), `성명,학번\n${Array.from({ length: 120 }, (_, i) => `사람${i},${i}`).join('\n')}\n`, 'utf8');
    const t = await ok('office_merge', { template: p('양식.docx'), roster: p('많음.csv'), outDir: p('많음'), dry_run: true });
    assert.match(t, /그 밖에 70줄/);
    assert.ok(t.split('\n').length < 70, t);
  });

  test('알릴 것이 있는 줄은 50줄에 잘리지 않게 앞에 적고 몇 줄인지 센다', async () => {
    writeFileSync(p('빈값.csv'), `성명,학번\n${Array.from({ length: 70 }, (_, i) => `사람${i},${[60, 65].includes(i) ? '' : i}`).join('\n')}\n`, 'utf8');
    const args = { template: p('양식.docx'), roster: p('빈값.csv'), outDir: p('빈값'), name: '{{성명}}' };
    for (const dry_run of [true, false]) {
      const t = await ok('office_merge', { ...args, dry_run });
      assert.match(t.split('\n')[0], /값이 빈 줄 2/);
      const rows = t.split('\n').filter((l) => l.startsWith('- '));
      assert.match(rows[0], /62번째 줄 → 사람60\.docx.*값이 빈 칸: 학번/);
      assert.match(rows[1], /67번째 줄/);
      assert.match(rows[2], / 2번째 줄/);
      assert.match(t, /그 밖에 20줄/);
    }
  });

  test('못 만든 PDF도 앞에 적고 센다', async () => {
    await ok('office_create', { output: p('한글.hwpx'), markdown: '성명: {{성명}}' });
    await limited(async (run) => {
      const t = textOf(await run('office_merge', { template: p('한글.hwpx'), roster: p('명단.csv'), outDir: p('피디'), pdf: true }));
      assert.match(t.split('\n')[0], /만듦 2, 실패 0, PDF 0, PDF를 못 만든 줄 2/);
      assert.match(t, /PDF를 만들지 못했어요/);
    }, { OFFICEKIT_RHWP_CLI: p('없음.exe'), OFFICEKIT_POWERSHELL: p('없음.exe') });
  });

  test('숨은 스트림(이름 속 :)에는 쓰지 않는다', async () => {
    const before = readFileSync(p('양식.docx'));
    const stream = `${p('양식.docx')}:x.csv`;
    await fails('office_merge', { template: p('양식.docx'), roster: p('명단.csv'), outDir: p('스트림'), report: stream }, /콜론|':'/);
    await fails('office_create', { output: `${p('양식.docx')}:x.docx`, markdown: 'x' }, /콜론|':'/);
    assert.ok(!existsSync(stream) && !existsSync(p('스트림')));
    assert.deepEqual(readFileSync(p('양식.docx')), before);
  });

  test('제한 모드: 저장 폴더 거절은 밖에 무엇이 있는지 드러내지 않는다', async () => {
    writeFileSync(join(outside, '있음'), 'x');
    await limited(async (run) => {
      const say = async (name) => textOf(await run('office_merge', { template: p('양식.docx'), roster: p('명단.csv'), outDir: join(outside, name) })).replaceAll(name, '');
      assert.equal(await say('있음'), await say('없음'));
      assert.match(await say('있음'), /폴더 안에만 저장/);
    });
  });

  test('제한 모드: 허용 폴더 밖의 양식·명단·저장 폴더·보고서는 거절하고 아무것도 만들지 않는다', async () => {
    await limited(async (run) => {
      const base = { template: p('양식.docx'), roster: p('명단.csv'), outDir: p('제한') };
      for (const dry_run of [true, false]) {
        refused(await run('office_merge', { ...base, dry_run, template: join(outside, '양식.docx') }), /폴더 안의 파일만 읽을 수 있습니다/);
        refused(await run('office_merge', { ...base, dry_run, roster: join(outside, '명단.csv') }), /폴더 안의 파일만 읽을 수 있습니다/);
        refused(await run('office_merge', { ...base, dry_run, outDir: join(outside, '결과') }), /폴더 안에만 저장/);
        refused(await run('office_merge', { ...base, dry_run, outDir: '\\\\host\\share' }), /네트워크 경로/);
        refused(await run('office_merge', { ...base, dry_run, report: join(outside, '결과.csv') }), /폴더 안에만 저장/);
        refused(await run('office_merge', { ...base, dry_run, report: p('결과.exe') }), /저장할 수 없습니다/);
      }
      assert.ok(!existsSync(p('제한')) && !existsSync(join(outside, '결과')));
    });
  });

  test('제한 모드: 만든 파일은 다시 고칠 수 있고, 있던 파일은 그대로다', async () => {
    mkdirSync(p('대화'));
    for (const f of ['홍길동.docx', '보고.csv']) writeFileSync(p('대화', f), '사용자 파일', 'utf8');
    await limited(async (run) => {
      let r = await run('office_merge', { template: p('양식.docx'), roster: p('명단.csv'), outDir: p('대화'), name: '{{성명}}', report: p('대화', '보고.csv') });
      assert.ok(!r.isError, textOf(r));
      r = await run('office_replace', { path: p('대화', '홍길동 (2).docx'), replacements: [{ find: '홍길동', replace: '홍길순' }], engine: 'file' });
      assert.ok(!r.isError, `이번에 만든 파일: ${textOf(r)}`);
      r = await run('office_create', { output: p('대화', '홍길동.docx'), markdown: 'x', overwrite: true });
      refused(r, /이번에 새로 만든 파일만/);
    });
    for (const f of ['홍길동.docx', '보고.csv']) assert.equal(readFileSync(p('대화', f), 'utf8'), '사용자 파일');
  });

  test('제한 모드: 인터넷에서 받은 양식은 Office로 PDF를 만들지 않는다', { skip: process.platform !== 'win32' && 'Zone.Identifier' }, async () => {
    copyFileSync(p('양식.docx'), p('받은.docx'));
    writeFileSync(`${p('받은.docx')}:Zone.Identifier`, '[ZoneTransfer]\r\nZoneId=3\r\n', 'utf8');
    await limited(async (run) => {
      refused(await run('office_merge', { template: p('받은.docx'), roster: p('명단.csv'), outDir: p('받은'), pdf: true }), /인터넷에서 받은 문서/);
      assert.ok(!existsSync(p('받은')));
    });
  });
});
