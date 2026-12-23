// mergetext.mjs — 명단으로 여러 장 만들기: 명령줄(cli.mjs)과 MCP(office_merge)가 함께 쓰는 계획 준비와 결과 글
import { existsSync, statSync } from 'node:fs';
import { basename } from 'node:path';
import { HWP_PDF_NOTE } from './index.mjs';
import { leftNote, MERGE_STATUS_KO, planMerge, readRoster } from './merge.mjs';

// 고칠 수 있게 명단·양식에 실제로 있는 이름을 오류에 덧붙인다
function withNames(e, roster) {
  if (e?.code === 'BAD_MAP' && e.fields) e.message += ` (양식의 칸: ${e.fields.join(', ')})`;
  else if (e?.code === 'BAD_MAP' || e?.code === 'BAD_NAME') e.message += ` (명단의 열: ${roster.columns.join(', ')})`;
  else if (e?.code === 'NO_ROWS' && roster.hidden) e.message += ` (숨긴 줄 ${roster.hidden}개는 뺐어요)`;
  return e;
}

async function openRoster(path, sheet) {
  try { return await readRoster(path, { sheet }); } catch (e) {
    if (e?.code === 'NO_SHEET') e.message += ` (있는 시트: ${(await readRoster(path)).sheets.join(', ')})`;
    throw e;
  }
}

/**
 * 명단을 읽고 계획을 세운다 (아무것도 쓰지 않는다) → { plan, lines: 짝·뺀 줄 같은 알림 }
 * mapHelp(칸): 짝이 없는 칸이 있을 때 덧붙일 고치는 법. 그대로 두면 만들 수 없으므로 여기서 오류로 알린다
 */
export async function prepareMerge({ template, roster: list, outDir, name, map = {}, sheet, mapHelp }) {
  if (existsSync(outDir) && !statSync(outDir).isDirectory()) throw new Error(`저장할 곳이 폴더가 아니라 파일이에요: ${outDir}`);
  const roster = await openRoster(list, sheet);
  let plan;
  try { plan = await planMerge({ template, roster, map, name, outDir }); } catch (e) { throw withNames(e, roster); }
  if (plan.unmatched.length) {
    throw new Error(`짝이 없는 칸이 있어요: ${plan.unmatched.join(', ')}\n명단의 열: ${roster.columns.join(', ')}\n${mapHelp(plan.unmatched[0])}`);
  }
  const unused = roster.columns.filter((c) => !plan.pairs.some(([, used]) => used === c));
  const lines = [
    `양식: ${basename(plan.template)}`,
    `명단: ${basename(roster.path)}${roster.sheet ? ` ‘${roster.sheet}’ 시트` : ''}, ${plan.items.length}줄`,
    `저장 폴더: ${plan.outDir}`,
    '칸 ← 열:',
    ...plan.pairs.map(([f, c]) => `  ${f} ← ${c || '(비워 두기)'}`),
  ];
  if (unused.length) lines.push(`양식에 쓰지 않은 열: ${unused.join(', ')}`);
  if (plan.hidden) lines.push(`숨긴 줄 ${plan.hidden}개는 뺐어요`);
  if (plan.unreachable.length) lines.push(`주의: 이 자리의 칸은 채우지 못해 그대로 남아요: ${plan.unreachable.join(', ')}`);
  return { plan, lines };
}

/** 만들기 전 한 줄: '2번째 줄 → 홍길동.hwpx (값이 빈 칸: 학번)' */
export const planItemText = (item) => `${item.line}번째 줄 → ${basename(item.out)}${item.empty.length ? ` (값이 빈 칸: ${item.empty.join(', ')})` : ''}`;

/** 만들기 전 요약: '문서 3장, 값이 빈 줄 1' */
export function planSummary(plan) {
  const blank = plan.items.filter((it) => it.empty.length).length;
  return `문서 ${plan.items.length}장${blank ? `, 값이 빈 줄 ${blank}` : ''}`;
}

/** 그 줄에만 해당하는 알림. 모든 줄에 똑같은 것(채우지 못하는 자리, 내장 엔진 PDF 안내)은 한 번만 알리므로 뺀다 */
export function rowNotes(plan, r) {
  const same = plan.unreachable.map(leftNote);
  return r.notes.filter((n) => !n.startsWith(HWP_PDF_NOTE) && !same.includes(n));
}

/** 모든 줄에 똑같이 붙는 PDF 안내 (한 번만 보여 줄 것) */
export const commonNotes = ({ results }) => [...new Set(results.flatMap((r) => r.notes.filter((n) => n.startsWith(HWP_PDF_NOTE))))];

/** 만든 뒤 한 줄 */
export function resultText(plan, r) {
  const notes = rowNotes(plan, r);
  const file = r.status === 'ok' ? ` → ${basename(r.out)}${r.pdf ? `, ${basename(r.pdf)}` : ''}` : ` (${basename(r.out)})`;
  return `${MERGE_STATUS_KO[r.status]}  ${r.line}번째 줄${file}${notes.length ? ` — ${notes.join(' / ')}` : ''}`;
}

/** 조건에 맞는 것을 앞으로 (앞 조건부터, 같으면 원래 순서) */
export function noticeFirst(list, ...tests) {
  const rank = new Map(list.map((x) => { const i = tests.findIndex((t) => t(x)); return [x, i < 0 ? tests.length : i]; }));
  return [...list].sort((a, b) => rank.get(a) - rank.get(b));
}

/** 끝난 뒤 요약: '만듦 5, 실패 1, PDF 4, PDF를 못 만든 줄 1, 값이 빈 줄 2, 그 밖에 알릴 줄 1' (뒤의 셋은 있을 때만) */
export function summaryText(plan, { results, summary }, pdf) {
  const made = results.map((r, i) => ({ r, item: plan.items[i] })).filter(({ r }) => r.status === 'ok'); // 결과는 계획과 같은 순서
  const noPdf = pdf ? made.filter(({ r }) => !r.pdf).length : 0;
  const blank = made.filter(({ item }) => item.empty.length).length;
  const other = made.filter(({ r, item }) => rowNotes(plan, r).length > (item.empty.length ? 1 : 0) + (pdf && !r.pdf ? 1 : 0)).length;
  return [`만듦 ${summary.ok}, 실패 ${summary.fail}`, pdf && `PDF ${made.length - noPdf}`, noPdf && `PDF를 못 만든 줄 ${noPdf}`,
    blank && `값이 빈 줄 ${blank}`, other && `그 밖에 알릴 줄 ${other}`].filter(Boolean).join(', ');
}
