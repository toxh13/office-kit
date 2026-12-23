// 엔진으로 만들 수 없는 HWPX 조각(머리말 속 표, 칸 안 각주, 변경 추적 등)을 넣은 시험 문서
import { Hwp } from '../../src/core/hwp.mjs';
import { editZip } from './ooxml.mjs';

const SUB = 'textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0"';
export const p = (inner) => `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">${inner}</hp:run></hp:p>`;
export const t = (s) => `<hp:t>${s}</hp:t>`;
export const sub = (inner) => `<hp:subList id="" ${SUB}>${inner}</hp:subList>`;
export const note = (tag, text, n = 1) => `<hp:ctrl><hp:${tag} number="${n}" instId="${700 + n}">${sub(p(t(text)))}</hp:${tag}></hp:ctrl>`;
export const hidden = (text) => `<hp:ctrl><hp:hiddenComment>${sub(p(t(text)))}</hp:hiddenComment></hp:ctrl>`;
export const table = (cell) => '<hp:tbl id="901" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" rowCnt="1" colCnt="1" cellSpacing="0" borderFillIDRef="1" noAdjust="0">'
  + '<hp:sz width="20000" widthRelTo="ABSOLUTE" height="2000" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
  + '<hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>'
  + `<hp:tr><hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="1">${sub(p(cell))}<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="20000" height="2000"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/></hp:tc></hp:tr></hp:tbl>`;
export const deleted = (s) => `<hp:deleteBegin Id="1" TcId="1" paraend="0"/>${s}<hp:deleteEnd Id="1" TcId="1" paraend="0"/>`;
export const inserted = (s) => `<hp:insertBegin Id="2" TcId="2" paraend="0"/>${s}<hp:insertEnd Id="2" TcId="2" paraend="0"/>`;

/**
 * 시험 문서: 본문 '본문 갑' 문단 + 머리말·꼬리말. extra: 본문 글 앞에 넣을 조각들, headerExtra: 머리말 문단에 넣을 조각,
 * edit(xml): 구역 XML을 더 고친다
 */
export async function makeHwpx(file, { body = '본문 갑', header = '', footer = '', extra = '', headerExtra = '', edit = (x) => x } = {}) {
  const h = Hwp.create();
  try {
    h.addParagraph('첫 문단'); h.addParagraph('@@');
    if (header) h.setHeaderFooter('header', header);
    if (footer) h.setHeaderFooter('footer', footer);
    h.save(file);
  } finally { h.close(); }
  await editZip(file, file, { 'Contents/section0.xml': (x) => {
    let s = x.replace('<hp:t>@@</hp:t>', () => `${extra}${t(body)}`);
    if (headerExtra) s = s.replace(`<hp:t>${header}</hp:t>`, (m) => `${headerExtra}${m}`);
    return edit(s);
  } });
  return file;
}
export const caption = (inner) => `<hp:caption side="BOTTOM" fullSz="0" width="8504" gap="850" lastWidth="20000">${sub(p(inner))}</hp:caption>`;
export const captioned = (cell, cap) => table(cell).replace('<hp:inMargin', `${caption(cap)}<hp:inMargin`);
export const autoNum = (type = 'TABLE') => `<hp:ctrl><hp:autoNum num="1" numType="${type}"><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar="" supscript="0"/></hp:autoNum></hp:ctrl>`;
export const memo = (text, on) => '<hp:ctrl><hp:fieldBegin id="31" type="MEMO" name="" editable="0" dirty="0" zorder="-1" fieldid="32"><hp:parameters cnt="1" name=""><hp:stringParam name="Author">홍</hp:stringParam></hp:parameters>'
  + `${sub(p(t(text)))}</hp:fieldBegin></hp:ctrl>${t(on)}<hp:ctrl><hp:fieldEnd beginIDRef="31" fieldid="32"/></hp:ctrl>`;
let fieldNo = 100;
/** 누름틀 (type을 바꾸면 하이퍼링크 등) */
export const field = (name, inner, type = 'CLICK_HERE', command = `Clickhere:set:44:Direction:wstring:2:${name} HelpState:wstring:0:  `) => {
  const id = ++fieldNo;
  return `<hp:ctrl><hp:fieldBegin id="${id}" type="${type}" name="${name}" editable="1" dirty="0" zorder="-1" fieldid="${id}"><hp:parameters cnt="2" name=""><hp:integerParam name="Prop">9</hp:integerParam><hp:stringParam name="Command">${command}</hp:stringParam></hp:parameters></hp:fieldBegin></hp:ctrl>`
    + `${inner}<hp:ctrl><hp:fieldEnd beginIDRef="${id}" fieldid="${id}"/></hp:ctrl>`;
};
/** 구역 끝에 문단들을 붙이는 edit */
export const append = (...paras) => (xml) => xml.replace('</hs:sec>', () => `${paras.join('')}</hs:sec>`);
/** 구역 XML들의 글: 누름틀 시작 '[' 끝 ']', 자동 번호 '#', 문단 끝 '|' */
export const flowOf = (xmls) => {
  let out = ''; let inText = false;
  for (const [, close, tag, empty, chars] of xmls.join('').matchAll(/<(\/?)hp:(\w+)[^>]*?(\/?)>|<[^>]*>|([^<]+)/g)) {
    if (tag === 't') inText = !close && !empty;
    else if (chars) out += inText ? chars : '';
    else if (close) out += tag === 'p' ? '|' : '';
    else out += { autoNum: '#', fieldBegin: '[', fieldEnd: ']', lineBreak: '\n', tab: '\t' }[tag] ?? '';
  }
  return out;
};
