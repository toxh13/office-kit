// text.mjs — 문서에 넣을 글 다듬기 (파일 엔진 공통).

/**
 * 문서에 넣을 수 없는 문자를 정리한다: 줄바꿈(CRLF·CR·세로 탭·쪽 넘김)은 \n으로, 나머지 제어 문자는 뺀다.
 * XML은 제어 문자가 있으면 문서가 열리지 않고, hwp는 뒤 글자까지 개체 자리로 읽어 글이 사라진다.
 */
export function cleanText(v) {
  return String(v ?? '').replace(/\r\n?|[\v\f]/g, '\n').replace(/[\x00-\x08\x0e-\x1f\ufffe\uffff]/g, '').toWellFormed();
}
