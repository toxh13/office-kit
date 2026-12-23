// unpack.mjs — 압축된 부품을 한도 안에서 푼다. 몇 KB짜리 파일이 몇 GB로 풀려 앱이 멈추거나 메모리가 차지 않게.
//   머리글에 적힌 크기는 믿지 않고 실제로 풀린 바이트를 센다. 한도는 문서 하나(안에 든 문서까지) 전체에 건다.
//   - 풀린 양: 파일 크기 + 파일 크기의 50배 (적어도 200MB, 많아야 1GB). 보통 문서는 10~20배, 긴 표가 든 hwpx는 50~130배로 풀리고, 이미 압축된 그림·동영상은 1배라 첫 항으로 충분하다
//   - 깊이: 문서 안의 문서 8겹. OLE 포장도 한 겹으로 세므로 문서로는 네 겹쯤이다
//   넘친 부품은 열지 않은 것으로 둔다: 부르는 쪽이 이름을 알린다 (code: 'TOO_BIG')
import { inflateRawSync, inflateSync } from 'node:zlib';

const MB = 1048576;
const MAX_DEPTH = 8;
const PER_BOX = 16384; // 안에 든 zip·복합 파일을 여는 값: 아주 작은 것 수만 개도 끝이 있게
const TEXT_MAX = 500 * MB; // 글 하나의 최대 길이 (V8)

export const tooBig = (name = '') => Object.assign(new Error(`압축을 풀면 너무 커서 열지 않았습니다: ${name}`), { code: 'TOO_BIG' });

export class Budget {
  constructor(size) { this.left = size + Math.min(Math.max(size * 50, 200 * MB), 1024 * MB); this.depth = 0; this.spared = false; }
  /** 넘친 부품이 쓴 양. 첫 번째 것은 돌려줘서, 하나가 넘쳐도 나머지는 볼 수 있게 한다 */
  over(used) { if (this.spared) this.left = Math.max(0, this.left - used); this.spared = true; }
  /** 안에 든 zip·복합 파일 하나를 연다 → fn()의 결과. 너무 깊거나 남은 양이 없으면 TOO_BIG */
  async box(fn) {
    if (this.depth >= MAX_DEPTH || this.left < PER_BOX) throw tooBig();
    this.left -= PER_BOX; this.depth++;
    try { return await fn(); } finally { this.depth--; }
  }
  /** 압축된 바이트를 푼다. raw: 머리글 없는 deflate */
  inflate(buf, raw = true) {
    if (this.left < 1) throw tooBig();
    const max = this.left;
    try { const out = (raw ? inflateRawSync : inflateSync)(buf, { maxOutputLength: max }); this.left -= out.length; return out; } catch (e) {
      if (e?.code !== 'ERR_BUFFER_TOO_LARGE') throw e;
      this.over(max); throw tooBig();
    }
  }
  /** zip 부품의 앞부분만 (size바이트 남짓). 한도에서 빼지 않는다 */
  head(f, size) {
    return new Promise((done, failed) => {
      const parts = []; let n = 0; let ended = false; const end = () => { if (!ended) { ended = true; done(Buffer.concat(parts, n)); } };
      const s = f.internalStream('uint8array');
      s.on('data', (b) => { if (ended) return; parts.push(b); n += b.length; if (n >= size) { s.pause(); end(); } }).on('error', (e) => { if (!ended) { ended = true; failed(e); } }).on('end', end).resume();
    });
  }
  /** zip 부품 하나의 내용 */
  read(f, { text = false } = {}) {
    const max = Math.min(this.left, text ? TEXT_MAX : Infinity);
    if (max < 1) return Promise.reject(tooBig(f.name));
    return new Promise((done, failed) => {
      const parts = []; let n = 0; let ended = false;
      const s = f.internalStream('uint8array');
      s.on('data', (b) => {
        if (ended) return;
        n += b.length;
        if (n > max) { ended = true; parts.length = 0; s.pause(); this.over(n); failed(tooBig(f.name)); return; }
        parts.push(b);
      }).on('error', (e) => { if (!ended) { ended = true; failed(e); } }).on('end', () => { if (!ended) { ended = true; this.left -= n; done(Buffer.concat(parts, n)); } }).resume();
    });
  }
}
/** 한도를 넘긴 부품: 다시 읽으려 하면 TOO_BIG. 저장할 때는 압축된 그대로 옮겨진다 */
export function shutPart(zip, f) {
  (zip.shut ??= new Set()).add(f.name);
  f.async = () => Promise.reject(tooBig(f.name));
  f.internalStream = () => { throw tooBig(f.name); };
  f.nodeStream = f.internalStream;
}
