// cfb.mjs — 복합 파일(CFB: .hwp·.doc·.xls·OLE 개체의 그릇) 읽기와 다시 쓰기. 스트림 내용만 바꾸고 폴더 구조·이름·순서는 그대로 둔다
const MAGIC = Buffer.from('d0cf11e0a1b11ae1', 'hex');
const FREE = 0xffffffff; const END = 0xfffffffe; const FAT_SECT = 0xfffffffd; const DIF_SECT = 0xfffffffc;
const MINI = 64; const CUTOFF = 4096;

export const isCfb = (buf) => buf.length >= 512 && buf.subarray(0, 8).equals(MAGIC);

/** 바이트 → { header, dir, entries: [{ i, name, path, type(1 저장소·2 스트림·5 뿌리), data? }] } */
export function readCfb(buf) {
  if (!isCfb(buf)) throw new Error('복합 파일(CFB)이 아닙니다');
  const ss = 1 << buf.readUInt16LE(30);
  const sector = (n) => { const b = buf.subarray((n + 1) * ss, (n + 2) * ss); if (b.length < ss) return Buffer.concat([b, Buffer.alloc(ss - b.length)]); return b; };
  const max = Math.ceil(buf.length / ss) + 1;
  const bad = () => new Error('복합 파일(CFB) 구조가 깨져 있습니다');
  const fatAt = [];
  for (let i = 0; i < 109; i++) fatAt.push(buf.readUInt32LE(76 + i * 4));
  for (let n = buf.readUInt32LE(68), left = max; n < DIF_SECT; left--) {
    if (left < 0) throw bad();
    const s = sector(n);
    for (let i = 0; i < ss / 4 - 1; i++) fatAt.push(s.readUInt32LE(i * 4));
    n = s.readUInt32LE(ss - 4);
  }
  const fat = [];
  for (const n of fatAt) if (n < DIF_SECT) { const s = sector(n); for (let i = 0; i < ss; i += 4) fat.push(s.readUInt32LE(i)); }
  const chain = (start, next, read, limit) => {
    const out = [];
    for (let n = start; n < DIF_SECT; n = next[n] ?? END) { if (out.length > limit) throw bad(); out.push(read(n)); }
    return Buffer.concat(out);
  };
  const big = (start) => chain(start, fat, sector, max);
  const dir = Buffer.from(big(buf.readUInt32LE(48)));
  const miniTable = big(buf.readUInt32LE(60)); const miniFat = [];
  for (let i = 0; i + 4 <= miniTable.length; i += 4) miniFat.push(miniTable.readUInt32LE(i));

  const entries = [];
  for (let i = 0; i * 128 < dir.length; i++) {
    const e = dir.subarray(i * 128, i * 128 + 128); const type = e[66];
    const len = e.readUInt16LE(64);
    if (type) entries.push({ i, name: e.toString('utf16le', 0, Math.max(0, Math.min(64, len) - 2)), path: '', type, start: e.readUInt32LE(116), size: e.readUInt32LE(120), left: e.readUInt32LE(68), right: e.readUInt32LE(72), child: e.readUInt32LE(76) });
  }
  const root = entries.find((e) => e.type === 5);
  if (!root) throw bad();
  const byNo = new Map(entries.map((e) => [e.i, e]));
  // 폴더 이름까지 (형제는 이진 나무로 이어져 있다)
  const seen = new Set(); const walk = [[root.child, '']];
  while (walk.length) {
    const [n, at] = walk.pop(); const e = byNo.get(n);
    if (!e || seen.has(n)) continue;
    seen.add(n); e.path = at + e.name;
    walk.push([e.left, at], [e.right, at]);
    if (e.type === 1) walk.push([e.child, `${e.path}/`]);
  }
  const mini = big(root.start); let left = buf.length * 2; // 스트림들은 겹치지 않는다: 모두 더해도 파일보다 크면 깨진(또는 부풀린) 것
  for (const e of entries) {
    if (e.type === 2) {
      const all = e.size >= CUTOFF ? big(e.start) : chain(e.start, miniFat, (n) => mini.subarray(n * MINI, (n + 1) * MINI), miniFat.length);
      if ((left -= all.length) < 0) throw bad();
      e.data = Buffer.from(all.subarray(0, e.size));
    }
    if (!e.path) e.path = e.name;
    for (const k of ['start', 'size', 'left', 'right', 'child']) delete e[k];
  }
  return { header: Buffer.from(buf.subarray(0, 512)), dir, entries };
}

/** entries의 data로 파일을 다시 짠다 → 바이트 */
export function writeCfb({ header, dir, entries }) {
  const ss = 1 << header.readUInt16LE(30); const per = ss / 4;
  const chunks = []; const fat = []; // 구역 내용과 다음 구역 번호
  const put = (data) => {
    if (!data.length) return END;
    const start = fat.length;
    for (let p = 0; p < data.length; p += ss) {
      const s = data.subarray(p, p + ss);
      chunks.push(s.length === ss ? s : Buffer.concat([s, Buffer.alloc(ss - s.length)]));
      fat.push(p + ss < data.length ? fat.length + 1 : END);
    }
    return start;
  };
  const table = (list, fill = FREE) => {
    const b = Buffer.alloc(Math.ceil(list.length / per) * ss);
    for (let i = 0; i < b.length / 4; i++) b.writeUInt32LE(list[i] ?? fill, i * 4);
    return b;
  };
  dir = Buffer.from(dir);
  const place = (e, start, size) => { dir.writeUInt32LE(start, e.i * 128 + 116); dir.writeUInt32LE(size, e.i * 128 + 120); dir.writeUInt32LE(0, e.i * 128 + 124); };
  const minis = []; const miniFat = [];
  for (const e of entries.filter((x) => x.type === 2)) {
    const { data } = e;
    if (data.length >= CUTOFF || !data.length) { place(e, put(data), data.length); continue; }
    const n = Math.ceil(data.length / MINI);
    place(e, miniFat.length, data.length);
    for (let k = 1; k <= n; k++) miniFat.push(k < n ? miniFat.length + 1 : END);
    minis.push(data, Buffer.alloc(n * MINI - data.length));
  }
  const mini = Buffer.concat(minis);
  place(entries.find((e) => e.type === 5), put(mini), mini.length);
  const miniAt = put(table(miniFat)); const miniCount = Math.ceil(miniFat.length / per);
  const dirAt = put(dir); const dirCount = dir.length / ss;
  // FAT는 자기 자리와 DIFAT의 자리도 적는다
  let nFat = 0; let nDif = 0;
  for (;;) {
    const f = Math.ceil((fat.length + nFat + nDif) / per); const d = f > 109 ? Math.ceil((f - 109) / (per - 1)) : 0;
    if (f === nFat && d === nDif) break;
    nFat = f; nDif = d;
  }
  const difAt = fat.length; for (let i = 0; i < nDif; i++) fat.push(DIF_SECT);
  const fatAt = fat.length; for (let i = 0; i < nFat; i++) fat.push(FAT_SECT);
  const fatNo = Array.from({ length: nFat }, (_, i) => fatAt + i);
  for (let i = 0; i < nDif; i++) {
    const s = Buffer.alloc(ss, 0xff); const part = fatNo.slice(109 + i * (per - 1), 109 + (i + 1) * (per - 1));
    part.forEach((n, k) => s.writeUInt32LE(n, k * 4));
    s.writeUInt32LE(i + 1 < nDif ? difAt + i + 1 : END, ss - 4);
    chunks.push(s);
  }
  chunks.push(table(fat));

  const head = Buffer.alloc(ss); header.copy(head);
  head.writeUInt32LE(header.readUInt16LE(26) >= 4 ? dirCount : 0, 40);
  head.writeUInt32LE(nFat, 44); head.writeUInt32LE(dirAt, 48); head.writeUInt32LE(CUTOFF, 56);
  head.writeUInt32LE(miniAt, 60); head.writeUInt32LE(miniCount, 64);
  head.writeUInt32LE(nDif ? difAt : END, 68); head.writeUInt32LE(nDif, 72);
  for (let i = 0; i < 109; i++) head.writeUInt32LE(fatNo[i] ?? FREE, 76 + i * 4);
  return Buffer.concat([head, ...chunks]);
}
