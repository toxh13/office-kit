// 설치 프로그램이 도는 Office Kit를 찾는 명령 (build/running.nsh). 진짜 PowerShell로 돌려 본다.
// 프로세스가 딱 하나일 때(AI 도구가 띄운 MCP 서버)를 놓치면 Office Kit.exe만 옛 파일로 남는다.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawn, spawnSync } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const read = (f) => readFileSync(join(import.meta.dirname, '..', 'build', f), 'utf8');
const NSH = read('running.nsh');

/** running.nsh의 -C "…" 명령을 NSIS가 넘기는 모양으로 푼다 */
function command(macro) {
  const find = /!define \/ifndef OK_RUNNING "(.+)"\r?$/m.exec(NSH)[1];
  const body = NSH.slice(NSH.indexOf(`!macro ${macro} `)).split('!macroend')[0];
  return /-NoProfile -C "(.+)"`/.exec(body)[1]
    .replaceAll('${OK_RUNNING}', () => find).replaceAll('$$', '\0').replaceAll('$pid', String(process.pid)).replaceAll('\0', '$');
}
const run = (macro, dir) => spawnSync(join(process.env.SystemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'), ['-NoProfile', '-C', command(macro)],
  { env: { ...process.env, OFFICEKIT_INSTDIR: `${dir}\\` }, encoding: 'utf8', windowsHide: true });

test('설치 전 점검: 도는 것이 하나뿐이어도 찾아 끝내고, 이름이 비슷한 옆 폴더의 것은 두어야 한다', { skip: process.platform !== 'win32' }, async (t) => {
  const root = mkdtempSync(join(tmpdir(), "ok-inst-O'B-"));
  const kids = [];
  t.after(async () => {
    for (const k of kids) if (k.exitCode === null && k.signalCode === null) { k.kill(); await once(k, 'exit'); }
    rmSync(root, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
  });
  const start = async (name) => {
    mkdirSync(join(root, name), { recursive: true });
    const exe = join(root, name, 'Office Kit.exe');
    copyFileSync(process.execPath, exe);
    const k = spawn(exe, ['-e', 'console.log(1); setInterval(() => {}, 1e3)'], { stdio: ['ignore', 'pipe', 'ignore'], windowsHide: true });
    kids.push(k);
    await once(k.stdout, 'data');
    return k;
  };
  const app = join(root, 'Office Kit');
  const twin = await start('Office Kit 2');
  assert.equal(run('FIND_PROCESS', app).status, 1, '아무것도 돌지 않으면 1');
  const one = await start('Office Kit');
  assert.equal(run('FIND_PROCESS', app).status, 0, '하나만 돌아도 0');
  const gone = once(one, 'exit');
  run('KILL_PROCESS', app);
  await gone;
  assert.equal(run('FIND_PROCESS', app).status, 1);
  assert.equal(twin.exitCode ?? twin.signalCode, null, '옆 폴더의 프로그램은 그대로 돈다');
});

test('installer.nsh가 running.nsh의 매크로로 점검한다', () => {
  const body = read('installer.nsh').split('!macro customCheckAppRunning')[1].split('!macroend')[0];
  assert.match(body, /running\.nsh[\s\S]*IS_POWERSHELL_AVAILABLE[\s\S]*_CHECK_APP_RUNNING/);
});
