// Minimal archive helpers on Node built-ins, so building a release needs no dependencies:
//   unzip(buffer, wanted)   -> { name: Buffer } for the entries whose name `wanted(name)` accepts
//   untar(gzBuffer, wanted) -> same, for a .tgz
//   zip(entries)            -> Buffer of a .zip from [{ name, data }]   (deflate, UTF-8 names, < 4 GB)
'use strict';
const zlib = require('zlib');

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
function crc32(buf) {
  if (typeof zlib.crc32 === 'function') return zlib.crc32(buf) >>> 0;
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function unzip(buf, wanted) {
  let eocd = buf.length - 22;
  while (eocd >= 0 && buf.readUInt32LE(eocd) !== 0x06054b50) eocd--;
  if (eocd < 0) throw new Error('not a zip file');
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const out = {};
  for (let i = 0; i < count; i++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) throw new Error('bad zip directory');
    const method = buf.readUInt16LE(p + 10), csize = buf.readUInt32LE(p + 20), usize = buf.readUInt32LE(p + 24);
    const nlen = buf.readUInt16LE(p + 28), xlen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32), local = buf.readUInt32LE(p + 42);
    const name = buf.slice(p + 46, p + 46 + nlen).toString('utf8');
    p += 46 + nlen + xlen + clen;
    if (name.endsWith('/') || !wanted(name)) continue;
    const dataStart = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const raw = buf.slice(dataStart, dataStart + csize);
    const data = method === 0 ? raw : method === 8 ? zlib.inflateRawSync(raw) : null;
    if (!data) throw new Error('unsupported zip compression in ' + name);
    if (data.length !== usize) throw new Error('size mismatch in ' + name);
    out[name] = data;
  }
  return out;
}

function untar(gz, wanted) {
  const buf = zlib.gunzipSync(gz), out = {};
  let p = 0, longName = null;
  while (p + 512 <= buf.length) {
    const h = buf.slice(p, p + 512);
    if (h.every(b => b === 0)) break;
    const str = (a, n) => { const s = h.slice(a, a + n); const z = s.indexOf(0); return s.slice(0, z < 0 ? n : z).toString('utf8'); };
    const size = parseInt(str(124, 12).trim() || '0', 8), type = String.fromCharCode(h[156] || 48);
    let name = longName || (str(345, 155) ? str(345, 155) + '/' : '') + str(0, 100);
    longName = null;
    const data = buf.slice(p + 512, p + 512 + size);
    if (type === 'L') longName = data.toString('utf8').replace(/\0+$/, '');          // GNU long file name
    else if ((type === '0' || type === '\0') && wanted(name)) out[name] = Buffer.from(data);
    p += 512 + Math.ceil(size / 512) * 512;
  }
  return out;
}

function zip(entries) {
  const parts = [], central = [];
  let offset = 0;
  const DATE = ((2026 - 1980) << 9) | (1 << 5) | 1;        // fixed timestamp: the same input gives the same zip
  for (const e of entries) {
    const name = Buffer.from(e.name.replace(/\\/g, '/'), 'utf8'), data = e.data;
    const packed = zlib.deflateRawSync(data, { level: 9 });
    const store = packed.length >= data.length, body = store ? data : packed, crc = crc32(data);
    const head = Buffer.alloc(30);
    head.writeUInt32LE(0x04034b50, 0); head.writeUInt16LE(20, 4); head.writeUInt16LE(0x0800, 6); head.writeUInt16LE(store ? 0 : 8, 8);
    head.writeUInt16LE(0, 10); head.writeUInt16LE(DATE, 12); head.writeUInt32LE(crc, 14);
    head.writeUInt32LE(body.length, 18); head.writeUInt32LE(data.length, 22); head.writeUInt16LE(name.length, 26);
    parts.push(head, name, body);
    const c = Buffer.alloc(46);
    c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(0x0800, 8); c.writeUInt16LE(store ? 0 : 8, 10);
    c.writeUInt16LE(0, 12); c.writeUInt16LE(DATE, 14); c.writeUInt32LE(crc, 16);
    c.writeUInt32LE(body.length, 20); c.writeUInt32LE(data.length, 24); c.writeUInt16LE(name.length, 28); c.writeUInt32LE(offset, 42);
    central.push(c, name);
    offset += 30 + name.length + body.length;
  }
  const dir = Buffer.concat(central), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(dir.length, 12); end.writeUInt32LE(offset, 16);
  if (offset + dir.length > 0xFFFFFFF0 || entries.length > 65000) throw new Error('archive too large for a plain zip');
  return Buffer.concat(parts.concat([dir, end]));
}

module.exports = { unzip, untar, zip, crc32 };
