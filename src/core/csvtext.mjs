// csvtext.mjs — csv·txt 바이트 ↔ 글자 (인코딩 알아내기·되돌리기)와 csv 구분자 짐작. 읽기(officefile)와 고치기(excel)가 같이 쓴다

const utf16be = (buf) => Buffer.from(buf.subarray(0, buf.length & ~1)).swap16();

/**
 * at 자리부터를 UTF-16 글로. 바이트 수는 늘 짝수로 자른다:
 * Node 24는 홀수 자리에서 시작하는 홀수 바이트를 toString('utf16le')하면 메모리를 넘어 써서 프로그램이 죽는다
 */
export const utf16Text = (buf, at = 0) => buf.subarray(at, at + ((buf.length - at) & ~1)).toString('utf16le');

/**
 * 바이트 → { text, encoding }. encoding: utf8 | utf8bom | utf16le | utf16be | cp949 | unknown
 * unknown(서유럽 등)은 읽기용 어림이라 고쳐 쓰면 안 된다 (글자가 깨질 수 있다)
 */
export function decodeBytes(buf) {
  if (buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return { text: buf.subarray(3).toString('utf8'), encoding: 'utf8bom' };
  if (buf[0] === 0xff && buf[1] === 0xfe) return { text: buf.subarray(2).toString('utf16le'), encoding: 'utf16le' };
  if (buf[0] === 0xfe && buf[1] === 0xff) return { text: utf16be(buf.subarray(2)).toString('utf16le'), encoding: 'utf16be' };
  // BOM 없는 UTF-16: 쉼표·줄바꿈 같은 ASCII 글자의 0 바이트가 한쪽 자리에 몰려 있다
  const n = Math.min(buf.length, 4096) & ~1;
  let even = 0; let odd = 0;
  for (let i = 0; i < n; i += 2) { if (!buf[i]) even++; if (!buf[i + 1]) odd++; }
  if (odd > n / 40 && odd > even * 2) return { text: buf.toString('utf16le'), encoding: 'utf16le' };
  if (even > n / 40 && even > odd * 2) return { text: utf16be(buf).toString('utf16le'), encoding: 'utf16be' };
  try { return { text: new TextDecoder('utf-8', { fatal: true }).decode(buf), encoding: 'utf8' }; } catch { /* 다음 */ }
  try { return { text: new TextDecoder('euc-kr', { fatal: true }).decode(buf), encoding: 'cp949' }; } catch { /* 다음 */ }
  return { text: new TextDecoder('windows-1252').decode(buf), encoding: 'unknown' };
}

/** 글자 → 바이트. CP949는 UTF-8(BOM)로 바꾼다 (부르는 쪽이 알린다) */
export function encodeBytes(text, encoding) {
  if (encoding === 'utf16le') return Buffer.from(`\ufeff${text}`, 'utf16le');
  if (encoding === 'utf16be') return Buffer.from(`\ufeff${text}`, 'utf16le').swap16();
  return Buffer.from(encoding === 'utf8' ? text : `\ufeff${text}`, 'utf8');
}

/**
 * 글자 자리로 적은 곳만 바꾼다 → 새 바이트. 나머지는 한 바이트도 바뀌지 않는다 (인코딩·BOM·줄 끝·따옴표).
 * edits: [{ at, length, text }] (앞에서부터, 겹치지 않게). text의 한글 등은 그 자리에 있던 글자여야 한다
 */
export function spliceText(buf, edits, { text, encoding } = decodeBytes(buf)) {
  if (encoding === 'unknown') throw new Error('글자 인코딩을 알 수 없는 파일입니다');
  const wide = encoding.startsWith('utf16');
  const width = (ch) => (wide ? ch.length * 2 : ch < '\x80' ? 1 : encoding === 'cp949' ? 2 : encoding === 'single' ? 1 : Buffer.byteLength(ch));
  const bom = encoding === 'utf8bom' ? 3 : wide && ((buf[0] === 0xff && buf[1] === 0xfe) || (buf[0] === 0xfe && buf[1] === 0xff)) ? 2 : 0;
  const out = []; let byte = bom; let done = 0; let i = 0;
  const walk = (to) => { while (i < to) { const ch = String.fromCodePoint(text.codePointAt(i)); byte += width(ch); i += ch.length; } };
  for (const e of edits) {
    walk(e.at); out.push(buf.subarray(done, byte));
    const was = new Map(); // 원래 글자 → 바이트
    while (i < e.at + e.length) { const from = byte; const ch = String.fromCodePoint(text.codePointAt(i)); walk(i + 1); was.set(ch, buf.subarray(from, byte)); }
    for (const ch of e.text) {
      const same = was.get(ch);
      if (same) out.push(same);
      else if (ch < '\x80') out.push(encoding === 'utf16le' ? Buffer.from([ch.charCodeAt(0), 0]) : encoding === 'utf16be' ? Buffer.from([0, ch.charCodeAt(0)]) : Buffer.from(ch));
      else if (encoding === 'cp949' || encoding === 'single') throw new Error(`이 파일의 글자 방식으로 적을 수 없는 글자입니다: ${ch}`);
      else { const b = Buffer.from(ch, wide ? 'utf16le' : 'utf8'); out.push(encoding === 'utf16be' ? b.swap16() : b); }
    }
    done = byte;
  }
  out.push(buf.subarray(done));
  return Buffer.concat(out);
}

const SAMPLE = 20; // 구분자를 짐작할 때 볼 줄 수
/**
 * 줄마다 고르게 나오는 구분자 (쉼표·탭·세미콜론, 같으면 쉼표 먼저). 따옴표 안은 세지 않는다.
 * 첫 줄만 보면 제목 줄이 있거나 머리글에 쉼표가 섞인 파일을 잘못 나눈다
 */
export function guessSeparator(text) {
  const lines = [];
  let count = { ',': 0, '\t': 0, ';': 0 }; let quoted = false; let any = false;
  const flush = () => { if (any) lines.push(count); count = { ',': 0, '\t': 0, ';': 0 }; any = false; };
  for (const ch of text) {
    if (ch === '"') { quoted = !quoted; any = true; } else if (quoted) continue;
    else if (ch === '\n' || ch === '\r') { flush(); if (lines.length >= SAMPLE) break; } else { any = true; if (ch in count) count[ch]++; }
  }
  if (lines.length < SAMPLE) flush();
  // [같은 개수인 줄 수, 그 개수]
  const score = (s) => {
    const same = new Map();
    for (const l of lines) if (l[s]) same.set(l[s], (same.get(l[s]) ?? 0) + 1);
    return [...same].map(([n, k]) => [k, n]).sort((a, b) => b[0] - a[0] || b[1] - a[1])[0] ?? [0, 0];
  };
  return [',', '\t', ';'].map((s) => [s, ...score(s)]).reduce((best, x) => (x[1] > best[1] || (x[1] === best[1] && x[2] > best[2]) ? x : best))[0];
}
