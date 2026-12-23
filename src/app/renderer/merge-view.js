// merge-view.js — "명단으로 여러 장 만들기" 창의 셈과 그림 조각. 화면 상태·IPC는 home.js가 다룬다.
// DOM은 h·icon을 받아서 그린다 (시험에서 가짜로 넣는다).
// 사용자 자료(칸·열·시트·파일 이름)는 data-no-i18n: 사전에 '{0} (시트)' 같은 틀이 있어 이름까지 번역되기 때문이다.
// 번역할 것은 채우지 못하는 자리와 줄마다의 메모뿐이고, 하나씩 따로 된 글이어야 자리 이름까지 번역된다.
'use strict';
(() => {
  const baseName = (p) => String(p ?? '').split(/[\\/]/).pop();

  // ── 셈 ──

  /** 칸마다 지금 고른 열: 사람이 고른 것(그 열이 아직 있을 때) → 저절로 맞춘 것 → null(골라야 함). '' = 비워 두기 */
  function chosenMap({ fields, columns, auto, picked }) {
    const have = new Set(columns);
    return new Map(fields.map((f) => {
      const p = picked.get(f);
      return [f, p === '' || have.has(p) ? p : auto[f] ?? null];
    }));
  }

  /** 짝을 마지막으로 보여 준 양식·명단 → { form, list, sheet, columns }. 지금 못 읽으면 앞의 것 그대로 */
  function seenOf(seen, { form, list, map }) {
    if (!form || !list || list.error || !Object.keys(map ?? {}).length) return seen;
    return { form: form.path, list: list.path, sheet: list.sheet, columns: list.columns };
  }
  /**
   * 새로 읽은 뒤에도 남길 고른 열. 다른 양식·명단이면 모두 버리고, 다른 시트이거나 열이 새로 생겼으면 이름이 맞는 열이 있는 칸만 버린다
   * (앞 명단에 없던 열이라 '비워 두기'로 한 것이 그 열이 있는 명단에 그대로 쓰이지 않게)
   */
  function keepPicks(picked, seen, { form, list, map }) {
    if (!seen) return picked;
    if ((form && form.path !== seen.form) || (list && list.path !== seen.list)) return new Map();
    const had = new Set(list?.sheet === seen.sheet ? seen.columns : []);
    return new Map([...picked].filter(([field]) => !map?.[field] || had.has(map[field])));
  }

  /** 결과 한 줄의 갈래: 만들었어도 메모나 값이 빈 칸이 있으면 확인할 것 */
  const kindOf = (r) => (r.status === 'ok' && (r.notes?.length || r.empty?.length) ? 'check' : r.status);
  const ORDER = ['fail', 'check', 'ok', 'cancelled'];
  /** 실패 → 확인할 것 → 만듦 → 안 만듦, 같은 갈래는 명단 차례 */
  const inOrder = (results) => ORDER.flatMap((k) => results.filter((r) => kindOf(r) === k));
  const counts = (results) => Object.fromEntries(ORDER.map((k) => [k, results.filter((r) => kindOf(r) === k).length]));

  /** 다 끝난 뒤의 한마디 → 글 조각들 (글마다 따로 넣어야 번역된다) */
  function doneTexts({ summary: s, pdfFail, unreachable }) {
    const left = s.ok > 0 && unreachable.length > 0;
    const [ok, total] = [s.ok.toLocaleString(), s.total.toLocaleString()];
    return [
      s.cancelled ? `멈췄어요. ${total}장 가운데 ${ok}장을 만들었어요` : s.fail ? `${total}장 가운데 ${ok}장을 만들었어요`
        : pdfFail || left ? `${ok}장을 만들었어요` : `${ok}장을 모두 만들었어요`,
      ...(pdfFail ? [`PDF ${pdfFail.toLocaleString()}개는 만들지 못했어요`] : []),
      ...(left ? ['채우지 못한 자리가 있어요'] : []),
    ];
  }

  const PILL = { fail: ['실패', 'err'], check: ['확인하세요', 'warn'], ok: ['만듦', 'on'], cancelled: ['안 만듦', 'off'] };

  // ── 그림 ──

  /** 앞글 + 사용자의 칸·열 이름. 이름은 번역하지 않게 앞글과 떼어 놓는다 */
  const named = (head, names, { h }) => h('span', {}, h('span', { text: head }), ' ', h('span', { text: [].concat(names).join(', '), 'data-no-i18n': true }));
  /** 한 줄의 메모들 → 글 조각들 */
  const memos = (r, { h }) => [
    ...(r.empty?.length ? [named('값이 빈 칸:', r.empty, { h })] : []),
    ...(r.notes ?? []).map((text) => h('span', { text })),
  ];

  /** 짝 상태: 모양과 글로 함께 (색만으로 알리지 않는다) */
  function mapState(value, { h, icon }) {
    if (value === null) return [icon('alert'), h('span', { text: '골라 주세요' })];
    if (value === '') return [icon('minus'), h('span', { text: '비워 둠' })];
    return [icon('check'), h('span', { text: '짝지음' })];
  }
  const stateClass = (value) => `merge-state${value === null ? ' need' : value === '' ? '' : ' done'}`;

  /** 칸 하나 = 이름표 + 열 고르기 + 상태 */
  function mapRow({ field, index, columns, value, onpick }, { h, icon }) {
    const id = `merge-map-${index}`;
    const mark = h('span', { class: stateClass(value), id: `${id}-state` }, ...mapState(value, { h, icon }));
    const select = h('select', { class: 'select', id, 'aria-describedby': `${id}-state`,
      onchange: () => {
        mark.className = stateClass(select.value);
        mark.replaceChildren(...mapState(select.value, { h, icon }));
        onpick(field, select.value);
      } },
    // 아직 고르지 않음: 한 번 고르면 다시 고를 수 없는 자리 (열을 고르거나 '비워 두기'를 고른다)
    value === null && h('option', { value: '', disabled: true, selected: true, hidden: true, text: '열 고르기…' }),
    h('option', { value: '', selected: value === '', text: '비워 두기' }),
    ...columns.map((c) => h('option', { value: c, selected: value === c, text: c, 'data-no-i18n': true })));
    return h('div', { class: 'merge-row' }, h('label', { for: id, text: field, title: field, 'data-no-i18n': true }), select, mark);
  }

  /** 채우지 못하는 자리 알림 */
  function unreachableNote(places, { h, icon }) {
    if (!places.length) return null;
    return h('div', { class: 'warn-note' }, icon('alert'), h('div', {},
      h('div', { text: '이 자리의 칸은 채우지 못해서 만든 문서에 그대로 남아요. 양식에서 칸을 지우고 본문이나 표 안의 빈 문단에 하나씩 새로 만들면 채울 수 있어요.' }),
      h('ul', { class: 'merge-places' }, ...places.map((p) => h('li', { text: p })))));
  }

  /** 모든 줄에 해당하는 것: 표 위에 한 번만 */
  const sharedNotes = (r, { h, icon }) => (!r.summary.ok ? [] : [
    ...r.common.map((n) => h('div', { class: 'nd-msg' }, icon('info'), h('span', { text: n }))),
    ...(r.blank.length ? [h('div', { class: 'nd-msg' }, icon('info'), named('비워 둔 칸:', r.blank, { h }))] : []),
    ...[unreachableNote(r.unreachable, { h, icon })].filter(Boolean),
  ]);

  function resultRow(r, { h, icon, onopen }) {
    const [label, cls] = PILL[kindOf(r)];
    const name = baseName(r.out);
    return h('tr', {},
      h('td', {}, h('span', { class: `pill ${cls}`, text: label })),
      h('td', { class: 'num', text: String(r.line) }),
      h('td', { class: 'file', 'data-no-i18n': true },
        r.status === 'ok' ? h('button', { class: 'link-btn', text: name, title: r.out, onclick: () => onopen(r.out) }) : h('span', { text: name }),
        r.pdf && h('button', { class: 'link-btn', text: baseName(r.pdf), title: r.pdf, onclick: () => onopen(r.pdf) })),
      h('td', { class: 'memo' }, ...memos(r, { h }).map((n) => h('div', {}, n))));
  }

  /** 갈래마다 몇 장인지. 못 채운 자리가 있으면 만든 문서가 모두 덜 채워진 것이라 '만듦'도 주의 색으로 */
  const resultPills = (n, { unreachable }, { h }) => ORDER.filter((k) => n[k])
    .map((k) => h('span', { class: `pill ${k === 'ok' && unreachable.length ? 'warn' : PILL[k][1]}` }, h('span', { text: k === 'check' ? '만들었지만 확인하세요' : PILL[k][0] }), ` ${n[k].toLocaleString()}`));

  globalThis.OKMergeView = Object.freeze({ chosenMap, seenOf, keepPicks, kindOf, inOrder, counts, named, memos, mapRow, unreachableNote, sharedNotes, doneTexts, resultRow, resultPills });
})();
