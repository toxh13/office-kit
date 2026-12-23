// 탭 형식 배지·형식별 묶기 (v0.2.0): 순수 탭 목록 로직
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createTabList, formatOfTab, tabFormat } from '../src/app/tabs.mjs';

let n = 0;
const make = (o) => createTabList({ newId: () => 't' + ++n, ...o });
const names = (tl) => tl.tabs.map((t) => t.title);
const doc = (title) => ({ type: 'doc', path: 'C:\\문서\\' + title, title });

test('tabFormat: 확장자로 형식·묶음 차례 (한글 → Word → Excel → PowerPoint → PDF → 기타)', () => {
  assert.deepEqual(tabFormat('a.HWPX'), { kind: '한글', rank: 0 });
  assert.deepEqual(tabFormat('a.hwp'), { kind: '한글', rank: 0 });
  assert.deepEqual(tabFormat('a.docx'), { kind: 'Word', rank: 1 });
  assert.deepEqual(tabFormat('a.csv'), { kind: 'Excel', rank: 2 });
  assert.deepEqual(tabFormat('a.pptx'), { kind: 'PowerPoint', rank: 3 });
  assert.deepEqual(tabFormat('a.pdf'), { kind: 'PDF', rank: 4 });
  assert.deepEqual(tabFormat('a.txt'), { kind: '기타', rank: 5 });
  assert.deepEqual(tabFormat(null), { kind: '기타', rank: 5 });
});

test('묶기 켬: 새 탭은 자기 형식 묶음의 끝에 (활성 탭 옆이 아니라)', () => {
  let on = true;
  const tl = make({ groupBy: () => on });
  tl.add(doc('가.hwpx'));
  tl.add(doc('나.pdf'));
  tl.add(doc('다.xlsx'));
  assert.deepEqual(names(tl), ['홈', '가.hwpx', '다.xlsx', '나.pdf']);
  tl.activate(tl.tabs[3].id); // 나.pdf 활성
  tl.add(doc('라.hwp'));
  assert.deepEqual(names(tl), ['홈', '가.hwpx', '라.hwp', '다.xlsx', '나.pdf'], '한글 묶음 끝');
  // 끄면 예전처럼 활성 탭 바로 뒤
  on = false;
  tl.add(doc('마.docx'));
  assert.deepEqual(names(tl), ['홈', '가.hwpx', '라.hwp', '마.docx', '다.xlsx', '나.pdf']);
});

test('묶기 켬이어도 자리(at)를 준 추가(세션 복원)는 그 자리에', () => {
  const tl = make({ groupBy: () => true });
  tl.add(doc('가.pdf'), { at: 1, activate: false });
  tl.add(doc('나.hwpx'), { at: 2, activate: false });
  assert.deepEqual(names(tl), ['홈', '가.pdf', '나.hwpx']);
});

test('sortByFormat: 홈은 맨 앞, 같은 형식 안의 차례는 그대로, 활성 탭 그대로, 바뀌었을 때만 change', () => {
  const tl = make();
  for (const t of ['가.pdf', '나.docx', '다.hwpx', '라.pdf', '마.txt', '바.hwp']) tl.add(doc(t), { at: tl.tabs.length });
  tl.activate(tl.tabs[4].id); // 라.pdf
  let changes = 0;
  tl.on('change', () => changes++);
  tl.sortByFormat();
  assert.deepEqual(names(tl), ['홈', '다.hwpx', '바.hwp', '나.docx', '가.pdf', '라.pdf', '마.txt']);
  assert.equal(tl.active.title, '라.pdf');
  assert.equal(changes, 1);
  tl.sortByFormat();
  assert.equal(changes, 1, '이미 묶였으면 알리지 않는다');
});

test('설정 → 보기: \'탭을 형식별로 묶기\' 체크 상자 (라벨 안의 input, 바꾸면 tabGroups 저장, 열 때 지금 값)', async () => {
  const { readFileSync } = await import('node:fs');
  const html = readFileSync(new URL('../src/app/renderer/index.html', import.meta.url), 'utf8');
  const view = html.slice(html.indexOf('data-page="view"'), html.indexOf('</section>', html.indexOf('data-page="view"')));
  assert.match(view, /<label class="check-row"><input type="checkbox" id="opt-tab-groups">[^]*?탭을 형식별로 묶기[^]*?<\/label>/);
  const js = readFileSync(new URL('../src/app/renderer/home.js', import.meta.url), 'utf8');
  assert.match(js, /#opt-tab-groups'\)\.checked = !!s\.tabGroups/);
  assert.match(js, /saveSettings\(\{ tabGroups: [^}]*checked \}\)/);
});

test('formatOfTab: 배지와 묶음 차례가 같은 형식을 쓴다 (바꿔 연 탭은 원본 형식, 홈은 형식 없음)', () => {
  assert.deepEqual(formatOfTab({ type: 'home', path: null }), { kind: null, rank: -1 });
  assert.deepEqual(formatOfTab({ type: 'editor', path: 'C:/t/x.docx', convertedFrom: 'C:/d/x.doc' }), { kind: 'Word', rank: 1 });
  assert.deepEqual(formatOfTab({ type: 'editor', path: 'C:/t/x.txt', convertedFrom: 'C:/d/x.hwp' }), { kind: '한글', rank: 0 }, '원본 형식을 따른다');
  assert.deepEqual(formatOfTab({ type: 'doc', path: 'C:/d/y.pdf' }), { kind: 'PDF', rank: 4 });
  const list = createTabList({ newId: (() => { let n = 0; return () => `t${++n}`; })(), groupBy: () => true });
  list.add({ type: 'doc', path: 'C:/d/a.pdf' });
  list.add({ type: 'editor', path: 'C:/t/b.txt', convertedFrom: 'C:/d/b.hwp' });
  assert.deepEqual(list.tabs.map((t) => formatOfTab(t).kind), [null, '한글', 'PDF'], '원본이 한글이면 한글 묶음에');
});
