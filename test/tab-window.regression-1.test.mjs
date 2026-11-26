// 탭 줄 화면이 연달아 죽으면 다시 싣기를 멈춘다 (QA 2026-11-26 M1)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { makeFakeElectron } from './helpers/fake-electron.mjs';
import { createTabWindow, crashReloadGate } from '../src/app/tab-window.mjs';

// Regression: ISSUE-001 — 죽은 화면 다시 싣기에 횟수 제한이 없음 (탭 줄)
// Found by /qa on 2026-11-26
// Report: .gstack/qa-reports/qa-report-office-kit-tabs-2026-11-26.md
test('crashReloadGate: 시간 창 안에서 정한 횟수만 허락하고, 시간이 지나면 다시 허락한다', () => {
  let now = 1000;
  const allow = crashReloadGate({ max: 3, windowMs: 60_000, now: () => now });
  assert.deepEqual([allow(), allow(), allow(), allow()], [true, true, true, false]);
  now += 60_001;
  assert.equal(allow(), true, '1분이 지나면 다시 싣는다');
});

test('탭 줄 화면이 연달아 죽으면 몇 번만 다시 싣고 멈춘다 (QA M1)', () => {
  const f = makeFakeElectron();
  const s = createTabWindow({ BaseWindow: f.BaseWindow, WebContentsView: f.WebContentsView, bounds: { x: 0, y: 0, width: 1200, height: 800 } });
  const wc = s.tabstrip.webContents;
  const loads = [];
  const orig = wc.loadFile.bind(wc);
  wc.loadFile = (file) => { loads.push(file); return orig(file); };
  const err0 = console.error;
  console.error = () => {};
  try {
    for (let i = 0; i < 6; i++) f.crash(wc, 'crashed');
  } finally {
    console.error = err0;
  }
  assert.equal(loads.length, 3);
});
