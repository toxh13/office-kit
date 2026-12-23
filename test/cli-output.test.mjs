// 명령줄: 결과가 원본과 같은 파일이면(대소문자·링크만 다른 것도) 다른 형식으로 덮어쓰지 않는다
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { linkSync, readFileSync, rmdirSync, symlinkSync } from 'node:fs';
import { basename, dirname, join } from 'node:path';
import { createDocument } from '../src/core/index.mjs';
import { ROOT, tempDir } from './helpers/fixtures.mjs';
import { makeHwpx, memo } from './helpers/hwpx.mjs';

const tmp = tempDir('officekit-cliout-');
after(() => tmp.cleanup());
const cli = (...args) => { const r = spawnSync(process.execPath, [join(ROOT, 'src', 'cli.mjs'), ...args], { encoding: 'utf8' }); return { code: r.status, text: r.stdout + r.stderr }; };

test('text·image·convert·new·보고서: 원본 자리에는 쓰지 않는다', async (t) => {
  const src = tmp.path('원본.hwpx');
  await createDocument(src, '# 제목\n\n010-1234-5678');
  const hard = tmp.path('하드링크.txt'); linkSync(src, hard);
  const dir = `${dirname(src)}-link`; symlinkSync(dirname(src), dir, 'junction'); // 같은 폴더를 가리키는 다른 경로
  t.after(() => rmdirSync(dir));
  const viaDir = join(dir, basename(src));
  const pdf = tmp.path('하드링크.pdf'); linkSync(src, pdf);
  const before = readFileSync(src);
  const outs = [src, src.toUpperCase(), hard, viaDir];
  const runs = [
    ...outs.flatMap((o) => [['text', src, '-o', o], ['image', src, '-o', o], ['new', src, o, '--force']]),
    ['convert', src, pdf], ['pii', src, '--mask', '-o', viaDir, '--overwrite'],
  ];
  for (const args of runs) {
    const r = cli(...args);
    assert.notEqual(r.code, 0, `${args.join(' ')}\n${r.text}`);
    assert.match(r.text, /원본/, args.join(' '));
    assert.deepEqual(readFileSync(src), before, args.join(' '));
  }
  const hwp = tmp.path('옛.hwp'); await createDocument(hwp, '가나');
  const old = readFileSync(hwp);
  const r = cli('hwpx', hwp, '--out', tmp.path('out'), '--report', hwp);
  assert.notEqual(r.code, 0); assert.match(r.text, /원본/); assert.deepEqual(readFileSync(hwp), old);
  assert.equal(cli('text', src, '-o', tmp.path('글.txt')).code, 0);
  assert.match(readFileSync(tmp.path('글.txt'), 'utf8'), /제목/);
});

test('.hwp로 저장하면서 빠진 메모를 알린다 (replace·fill·edit)', async () => {
  const src = await makeHwpx(tmp.path('memo.hwpx'), { extra: memo('확인', '갑'), body: '{{이름}}' });
  const out = tmp.path('memo.hwp');
  for (const args of [['replace', src, '갑', '을'], ['fill', src, '{"이름":"홍"}'], ['edit', src, '[{"op":"add_paragraph","text":"끝"}]', '--overwrite']]) {
    const r = cli(...args, '-o', out, ...(args[0] === 'edit' ? [] : ['--engine', 'file']));
    assert.equal(r.code, 0, r.text); assert.match(r.text, /참고: 메모 1개/, args[0]);
  }
});
