// mergetext.mjs — 명단으로 여러 장 만들기: 명령줄(cli.mjs)과 MCP(office_merge)가 함께 쓰는 계획 준비와 결과 글
import { existsSync, statSync } from 'node:fs';
import { basename } from 'node:path';
import { HWP_PDF_NOTE, listFields } from './index.mjs';
import { matchFields, planMerge, readRoster } from './merge.mjs';

export const MERGE_STATUS_KO = { ok: '만듦', fail: '실패', cancelled: '취소' };

// 고칠 수 있게 명단·양식에 실제로 있는 이름을 오류에 덧붙인다
async function withNames(e, { template, roster, map }) {
  const columns = `명단의 열: ${roster.columns.join(', ')}`;
  if (e?.code === 'BAD_NAME') e.message += ` (${columns})`;
  else if (e?.code === 'BAD_MAP') {
    const badColumn = Object.values(map).some((c) => c !== '' && !roster.columns.includes(c));
    const fields = badColumn ? [] : (await listFields(template, { engine: 'file' })).map((f) => f.name);
    e.message += ` (${badColumn ? columns : `양식의 칸: ${[...new Set(fields)].join(', ')}`})`;
  } else if (e?.code === 'NO_ROWS' && roster.hidden) e.message += ` (숨긴 줄 ${roster.hidden}개는 뺐어요)`;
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
  try { plan = await planMerge({ template, roster, map, name, outDir }); } catch (e) { throw await withNames(e, { template, roster, map }); }
  if (plan.unmatched.length) {
    throw new Error(`짝이 없는 칸이 있어요: ${plan.unmatched.join(', ')}\n명단의 열: ${roster.columns.join(', ')}\n${mapHelp(plan.unmatched[0])}`);
  }
  const auto = matchFields(plan.fields, roster.columns);
  const pairs = plan.fields.map((f) => [f, Object.hasOwn(map, f) ? map[f] : auto[f]]);
  const unused = roster.columns.filter((c) => !pairs.some(([, used]) => used === c));
  const lines = [
    `양식: ${basename(plan.template)}`,
    `명단: ${basename(roster.path)}${roster.sheet ? ` ‘${roster.sheet}’ 시트` : ''}, ${plan.items.length}줄`,
    `저장 폴더: ${plan.outDir}`,
    '칸 ← 열:',
    ...pairs.map(([f, c]) => `  ${f} ← ${c || '(비워 두기)'}`),
  ];
  if (unused.length) lines.push(`양식에 쓰지 않은 열: ${unused.join(', ')}`);
  if (plan.hidden) lines.push(`숨긴 줄 ${plan.hidden}개는 뺐어요`);
  if (plan.unreachable.length) lines.push(`주의: 이 자리의 칸은 채우지 못해 그대로 남아요: ${plan.unreachable.join(', ')}`);
  return { plan, lines };
}

/** 만들기 전 한 줄: '2번째 줄 → 홍길동.hwpx (값이 빈 칸: 학번)' */
export const planItemText = (item) => `${item.line}번째 줄 → ${basename(item.out)}${item.empty.length ? ` (값이 빈 칸: ${item.empty.join(', ')})` : ''}`;

/** 만든 뒤 한 줄. 줄마다 똑같은 알림(채우지 못하는 자리, 내장 엔진 PDF 안내)은 prepareMerge·summaryText가 한 번만 알리므로 뺀다 */
export function resultText(plan, r) {
  const everyRow = plan.unreachable.join(', ');
  const notes = r.notes.filter((n) => n !== HWP_PDF_NOTE && !(everyRow && n.endsWith(everyRow)));
  const file = r.status === 'ok' ? ` → ${basename(r.out)}${r.pdf ? `, ${basename(r.pdf)}` : ''}` : ` (${basename(r.out)})`;
  return `${MERGE_STATUS_KO[r.status]}  ${r.line}번째 줄${file}${notes.length ? ` — ${notes.join(' / ')}` : ''}`;
}

/** 끝난 뒤: '만듦 2, 실패 0, PDF 2' (내장 엔진으로 만든 PDF가 있으면 다음 줄에 안내) */
export const summaryText = ({ results, summary }, pdf) => `만듦 ${summary.ok}, 실패 ${summary.fail}${pdf ? `, PDF ${results.filter((r) => r.pdf).length}` : ''}`
  + (results.some((r) => r.notes.includes(HWP_PDF_NOTE)) ? `\n참고: ${HWP_PDF_NOTE}` : '');
