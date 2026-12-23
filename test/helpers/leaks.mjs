// 파일을 끝까지 풀어 모든 글을 모은다 (제품 코드의 가리기·확인과 따로). 복합 파일은 제품의 읽기를 쓴다 (Windows의 storage API와 맞춰 본 것)
import { inflateRawSync } from 'node:zlib';
import JSZip from 'jszip';
import { readCfb, writeCfb } from '../../src/core/cfb.mjs';
import { utf16Text } from '../../src/core/csvtext.mjs';

/** { '폴더/이름': 바이트 } → 복합 파일 */
export function makeCfb(streams) {
  const header = Buffer.alloc(512); Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(header);
  header.writeUInt16LE(0x3e, 24); header.writeUInt16LE(3, 26); header.writeUInt16LE(0xfffe, 28); header.writeUInt16LE(9, 30); header.writeUInt16LE(6, 32);
  const nodes = [{ name: 'Root Entry', type: 5, kids: [] }]; const dirs = new Map([['', 0]]);
  for (const [path, data] of Object.entries(streams)) {
    const parts = path.split('/'); let at = '';
    parts.forEach((name, i) => {
      const up = dirs.get(at); at = at ? `${at}/${name}` : name;
      if (dirs.has(at)) return;
      const n = nodes.push({ name, type: i === parts.length - 1 ? 2 : 1, data, kids: [] }) - 1;
      nodes[up].kids.push(n); dirs.set(at, n);
    });
  }
  const dir = Buffer.alloc(Math.ceil(nodes.length / 4) * 512);
  for (let i = 0; i < dir.length / 128; i++) dir.fill(0xff, i * 128 + 68, i * 128 + 80);
  const order = (a, b) => a.name.length - b.name.length || (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : 1);
  nodes.forEach((x, i) => {
    const at = i * 128; dir.write(x.name, at, 'utf16le'); dir.writeUInt16LE((x.name.length + 1) * 2, at + 64); dir[at + 66] = x.type; dir[at + 67] = 1;
    const kids = x.kids.sort((a, b) => order(nodes[a], nodes[b]));
    if (kids.length) { dir.writeUInt32LE(kids[0], at + 76); kids.forEach((k, j) => { if (kids[j + 1]) dir.writeUInt32LE(kids[j + 1], k * 128 + 72); }); }
  });
  return writeCfb({ header, dir, entries: nodes.map((x, i) => ({ i, type: x.type, data: x.data })) });
}

const views = (b) => { const out = [b.toString('utf8'), b.toString('latin1'), utf16Text(b), utf16Text(b, 1), ...[0, 1].map((o) => { const x = Buffer.from(b.subarray(o, o + ((b.length - o) & ~1))); return x.swap16().toString('utf16le'); })]; try { out.unshift(new TextDecoder('euc-kr', { fatal: true }).decode(b)); } catch { /* 다른 글자 방식 */ } return out.join('\n'); };
/** 바이트 → [{ name, text }] : 압축·복합 파일·앞에 4바이트가 붙은 것까지 끝까지 푼다 */
export async function unpackAll(b, name = '', depth = 0) {
  if (depth > 8 || !b.length) return [];
  for (const skip of [0, 4]) {
    const x = b.subarray(skip);
    if (x.subarray(0, 4).toString('latin1') === 'PK\x03\x04') {
      const z = await JSZip.loadAsync(x); const out = [];
      for (const f of Object.values(z.files)) if (!f.dir) out.push({ name: `${name}${f.name}`, text: f.name }, ...await unpackAll(await f.async('nodebuffer'), `${name}${f.name}/`, depth + 1));
      return out.filter((e, i) => !out.some((o, j) => j > i && o.name === e.name));
    }
    if (x.subarray(0, 8).toString('hex') === 'd0cf11e0a1b11ae1') {
      const out = [];
      for (const e of readCfb(x).entries) if (e.type === 2) {
        out.push(...await unpackAll(e.data, `${name}${e.path}/`, depth + 1));
        try { const i = inflateRawSync(e.data); if (i.length) out.push(...await unpackAll(i, `${name}${e.path}/`, depth + 1)); } catch { /* 압축하지 않은 것 */ }
      }
      return out;
    }
  }
  // OLE로 싼 파일(Ole10Native) 등: 안쪽에서 시작하는 zip
  const at = b.indexOf('PK\x03\x04', 0, 'latin1');
  return [{ name: name.replace(/\/$/, ''), text: views(b) }, ...(at > 4 && at < 2000 ? await unpackAll(b.subarray(at), name, depth + 1).catch(() => []) : [])];
}
