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

  /** 결과 한 줄의 갈래: 만들었어도 메모가 있으면 확인할 것 */
  const kindOf = (r) => (r.status === 'ok' && r.notes?.length ? 'check' : r.status);
  const ORDER = ['fail', 'check', 'ok', 'cancelled'];
  /** 실패 → 확인할 것 → 만듦 → 안 만듦, 같은 갈래는 명단 차례 */
  const inOrder = (results) => ORDER.flatMap((k) => results.filter((r) => kindOf(r) === k));
  const counts = (results) => Object.fromEntries(ORDER.map((k) => [k, results.filter((r) => kindOf(r) === k).length]));

  const PILL = { fail: ['실패', 'err'], check: ['확인하세요', 'warn'], ok: ['만듦', 'on'], cancelled: ['안 만듦', 'off'] };

  // ── 그림 ──

  // 엔진의 글 가운데 뒤에 사용자의 칸·열 이름이 붙는 것 (core/merge.mjs). 이름은 번역하지 않게 앞글과 떼어 놓는다
  const NAMED = ['값이 빈 칸:', '파일 이름 틀에 적은 열이 명단에 없어요:'];
  /** 메모·오류 한 줄 → 글 조각들 */
  function message(text, { h }) {
    const head = NAMED.find((x) => text.startsWith(`${x} `));
    if (!head) return [h('span', { text })];
    return [h('span', {}, h('span', { text: head }), ' ', h('span', { text: text.slice(head.length + 1), 'data-no-i18n': true }))];
  }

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
      h('div', { text: '이 자리의 칸은 채우지 못해서 만든 문서에 그대로 남아요. 본문이나 표 안으로 옮겨 주세요.' }),
      h('ul', { class: 'merge-places' }, ...places.map((p) => h('li', { text: p })))));
  }

  function resultRow(r, { h, icon, onopen }) {
    const [label, cls] = PILL[kindOf(r)];
    const name = baseName(r.out);
    return h('tr', {},
      h('td', {}, h('span', { class: `pill ${cls}`, text: label })),
      h('td', { class: 'num', text: String(r.line) }),
      h('td', { class: 'file', 'data-no-i18n': true },
        r.status === 'ok' ? h('button', { class: 'link-btn', text: name, title: r.out, onclick: () => onopen(r.out) }) : h('span', { text: name }),
        r.pdf && h('button', { class: 'link-btn', text: baseName(r.pdf), title: r.pdf, onclick: () => onopen(r.pdf) })),
      h('td', { class: 'memo' }, ...(r.notes ?? []).map((n) => h('div', {}, ...message(n, { h, icon })))));
  }

  /** 갈래마다 몇 장인지 */
  const resultPills = (n, { h }) => ORDER.filter((k) => n[k])
    .map((k) => h('span', { class: `pill ${PILL[k][1]}` }, h('span', { text: k === 'check' ? '만들었지만 확인하세요' : PILL[k][0] }), ` ${n[k].toLocaleString()}`));

  globalThis.OKMergeView = Object.freeze({ chosenMap, kindOf, inOrder, counts, message, mapRow, unreachableNote, resultRow, resultPills });
})();
