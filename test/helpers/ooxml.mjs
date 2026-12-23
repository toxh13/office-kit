// ooxml.mjs — 시험용: 손으로 쓴 XML로 docx 만들기, 꾸러미 안 XML 짝 확인
import { readFileSync, writeFileSync } from 'node:fs';
import JSZip from 'jszip';

export const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
  + 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const run = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
export const para = (...x) => `<w:p>${x.join('')}</w:p>`;

/** body(XML)로 docx 만들기. main: 본문 부품 이름, parts: { 경로: XML }, rels: 본문의 관계 [[종류, 대상]] */
export async function makeDocx(file, body, { main = 'word/document.xml', parts = {}, rels = [] } = {}) {
  const z = new JSZip();
  const relXml = (list) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
    list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
  z.file('_rels/.rels', relXml([['officeDocument', main]]));
  z.file(main, `<?xml version="1.0"?><w:document ${NS}><w:body>${body}</w:body></w:document>`);
  if (rels.length) z.file(main.replace(/([^/]+)$/, '_rels/$1.rels'), relXml(rels));
  for (const [name, xml] of Object.entries(parts)) z.file(name, xml);
  writeFileSync(file, await z.generateAsync({ type: 'nodebuffer' }));
  return file;
}

export const partOf = async (file, name) => (await JSZip.loadAsync(readFileSync(file))).file(name).async('string');

/** 꾸러미를 고쳐 다시 쓴다: edits = { 경로: (xml) => xml } */
export async function editZip(from, to, edits) {
  const z = await JSZip.loadAsync(readFileSync(from));
  for (const [name, fn] of Object.entries(edits)) z.file(name, fn(await z.file(name).async('string')));
  writeFileSync(to, await z.generateAsync({ type: 'nodebuffer' }));
  return to;
}

/** 꾸러미 안 XML이 모두 올바른지: 태그 짝, 글 속 <, 쓸 수 없는 제어 문자 → 문제 목록 (없으면 []) */
export async function xmlProblems(file) {
  const z = await JSZip.loadAsync(readFileSync(file));
  const bad = [];
  for (const name of Object.keys(z.files).filter((n) => /\.(xml|rels)$/.test(n))) {
    const xml = await z.file(name).async('string');
    if (/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(xml)) bad.push(`${name}: 제어 문자`);
    const stack = [];
    for (const m of xml.matchAll(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<(\/?)([\w:.-]+)(?:\s+[\w:.-]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*\s*(\/?)>|</g)) {
      if (m[0] === '<') { bad.push(`${name}: 잘못된 태그 (${m.index})`); break; }
      if (!m[2] || m[3]) continue;
      if (!m[1]) stack.push(m[2]);
      else if (stack.pop() !== m[2]) { bad.push(`${name}: 짝이 안 맞음 </${m[2]}>`); break; }
    }
    if (stack.length) bad.push(`${name}: 닫지 않음 <${stack.at(-1)}>`);
  }
  return bad;
}
