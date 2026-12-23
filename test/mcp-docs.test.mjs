// MCP 도구 결과 글이 문서의 실제 상태와 맞는지: 본문 밖의 글, 고칠 수 없는 자리, 변경 추적, 병합된 셀
import { after, before, test } from 'node:test';
import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { maskDocument, scanDocument } from '../src/core/pii.mjs';
import { readDocument } from '../src/core/index.mjs';
import { ROOT, tempDir } from './helpers/fixtures.mjs';
import { hidden, makeHwpx, note, t, table } from './helpers/hwpx.mjs';
import { makeDocx, NS, para, run } from './helpers/ooxml.mjs';

const tmp = tempDir('officekit-mcpdocs-');
let client;
before(async () => {
  client = new Client({ name: 'office-kit-test', version: '1.0.0' });
  await client.connect(new StdioClientTransport({ command: process.execPath, args: [join(ROOT, 'src', 'mcp', 'server.mjs')], cwd: tmp.dir, stderr: 'ignore' }));
});
after(async () => { await client?.close(); tmp.cleanup(); });
const call = async (name, args) => {
  const r = await client.callTool({ name, arguments: args }, undefined, { timeout: 60_000 });
  return { error: !!r.isError, text: r.content.map((c) => c.text ?? '').join('\n') };
};
const ok = async (name, args) => { const r = await call(name, args); assert.ok(!r.error, r.text); return r.text; };
const cli = (...args) => execFileSync(process.execPath, [join(ROOT, 'src', 'cli.mjs'), ...args], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] });

const docxWithHeader = (file, header, body = '본문') => makeDocx(file, para(run(body)), {
  parts: { 'word/header1.xml': `<w:hdr ${NS}>${para(run(header))}</w:hdr>` },
  rels: [['header', 'header1.xml']],
});

test('office_read: 머리말·각주가 있으면 본문만 끝까지 읽었다고 하고 그 글을 따로 알린다', async () => {
  const h = await makeHwpx(tmp.path('read.hwpx'), { header: '대외비', extra: note('footNote', '긴 각주 '.repeat(2000)) });
  const d = await docxWithHeader(tmp.path('read.docx'), '대외비');
  const plain = await makeHwpx(tmp.path('plain.hwpx'));
  for (const p of [h, d]) {
    const s = await ok('office_read', { path: p });
    assert.match(s, /\(본문 끝까지 읽음\)/); assert.doesNotMatch(s, /\(끝까지 읽음\)/);
    assert.match(s, /\[본문 밖의 글\][\s\S]*(머리말|머리글): 대외비/);
    assert.doesNotMatch(s.slice(s.indexOf('[본문]\n')), /대외비/);
    assert.ok(s.length < 6000);
  }
  assert.match(await ok('office_read', { path: h }), /각주: 긴 각주 [\s\S]*전체 \d+자/);
  assert.match(await ok('office_read', { path: plain }), /\(끝까지 읽음\)/);
  assert.equal(cli('text', d).trim(), '본문'); // 안내는 표준 오류로
});

test('개인정보: 머리말·꼬리말·각주·메모와 머리말 안의 표·숨은 설명까지 찾고 가린다', async () => {
  const src = await makeHwpx(tmp.path('pii.hwpx'), { header: '담당 010-1234-5678', footer: '문의 a@example.com', body: '본문 010-9999-8888', extra: note('footNote', '주 010-2222-3333') });
  assert.equal((await scanDocument(src)).total, 4);
  const r = await maskDocument(src, { output: tmp.path('pii-m.hwpx') });
  assert.deepEqual(r.remaining, []);
  assert.equal((await scanDocument(tmp.path('pii-m.hwpx'))).total, 0);

  const stuck = await makeHwpx(tmp.path('pii2.hwpx'), { header: '담당', headerExtra: table(t('010-1234-5678')), extra: hidden('010-1234-5678') });
  const m = await maskDocument(stuck, { output: tmp.path('pii2-m.hwpx') });
  assert.deepEqual(m.remaining, []);
  const parts = Object.values((await JSZip.loadAsync(readFileSync(tmp.path('pii2-m.hwpx')))).files);
  const all = (await Promise.all(parts.map((p) => p.async('string')))).join('\n');
  assert.doesNotMatch(all, /010-1234-5678/);
  assert.equal(all.match(/010-\*{4}-5678/g)?.length >= 2, true, '글이 지워지지 않고 가려진 채로 있다');

  const docx = await docxWithHeader(tmp.path('pii.docx'), '담당 010-1234-5678');
  assert.equal((await scanDocument(docx)).total, 1);
  assert.deepEqual((await maskDocument(docx, { output: tmp.path('pii-m.docx') })).remaining, []);
  assert.doesNotMatch(JSON.stringify(await readDocument(tmp.path('pii-m.docx'), { engine: 'file' })), /1234-5678/);
});

test('office_replace·office_fill: 고칠 수 없는 자리에 남은 수를 알린다, 빈 값(null)은 빈 글로', async () => {
  const src = await makeHwpx(tmp.path('left.hwpx'), { header: '갑 {{회사}}', headerExtra: table(t('갑 {{회사}}')), body: '{{이름}}' });
  assert.match(await ok('office_replace', { path: src, replacements: [{ find: '갑', replace: '을' }], output: 'left1.hwpx', engine: 'file' }), /1곳 바꿈[\s\S]*1곳은 고칠 수 없는 자리/);
  const s = await ok('office_fill', { path: src, values: { 회사: '가사', 이름: null }, output: 'left2.hwpx', engine: 'file' });
  assert.match(s, /채움 2개[\s\S]*1곳은 고칠 수 없는 자리/);
  assert.doesNotMatch((await readDocument(tmp.path('left2.hwpx'), { engine: 'file' })).text, /null|이름/);
});
