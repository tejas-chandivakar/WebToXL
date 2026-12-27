import { crc32 } from './crc32.js';
import { deflateSync, deflateAsync } from './deflate.js';

const encoder = new TextEncoder();

const LOCAL_HEADER = 0x04034b50;
const CENTRAL_HEADER = 0x02014b50;
const END_OF_CENTRAL_DIR = 0x06054b50;
const VERSION_STORE = 20;
const VERSION_DEFLATE = 20;
const FLAG_UTF8 = 0x0800;
const METHOD_STORE = 0;
const METHOD_DEFLATE = 8;
const MAX_UINT32 = 0xffffffff;

function dosDateTime(date) {
  const year = Math.min(Math.max(date.getFullYear(), 1980), 2107);
  return {
    time: (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1),
    date: ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate(),
  };
}

function buildZip(entries, modified) {
  const { time, date } = dosDateTime(modified);

  let size = 22;
  for (const e of entries) size += 30 + 46 + 2 * e.name.length + e.compressed.length;
  if (size > MAX_UINT32 || entries.length > 0xffff) {
    throw new RangeError('Archive too large for ZIP32 (ZIP64 support is planned)');
  }

  const out = new Uint8Array(size);
  const view = new DataView(out.buffer);
  const offsets = [];
  let p = 0;

  for (const e of entries) {
    offsets.push(p);
    view.setUint32(p, LOCAL_HEADER, true);
    view.setUint16(p + 4, VERSION_DEFLATE, true);
    view.setUint16(p + 6, FLAG_UTF8, true);
    view.setUint16(p + 8, e.method, true);
    view.setUint16(p + 10, time, true);
    view.setUint16(p + 12, date, true);
    view.setUint32(p + 14, e.crc, true);
    view.setUint32(p + 18, e.compressed.length, true);
    view.setUint32(p + 22, e.size, true);
    view.setUint16(p + 26, e.name.length, true);
    view.setUint16(p + 28, 0, true);
    out.set(e.name, p + 30);
    out.set(e.compressed, p + 30 + e.name.length);
    p += 30 + e.name.length + e.compressed.length;
  }

  const centralStart = p;
  entries.forEach((e, i) => {
    view.setUint32(p, CENTRAL_HEADER, true);
    view.setUint16(p + 4, VERSION_DEFLATE, true);
    view.setUint16(p + 6, VERSION_DEFLATE, true);
    view.setUint16(p + 8, FLAG_UTF8, true);
    view.setUint16(p + 10, e.method, true);
    view.setUint16(p + 12, time, true);
    view.setUint16(p + 14, date, true);
    view.setUint32(p + 16, e.crc, true);
    view.setUint32(p + 20, e.compressed.length, true);
    view.setUint32(p + 24, e.size, true);
    view.setUint16(p + 28, e.name.length, true);
    view.setUint16(p + 30, 0, true);
    view.setUint16(p + 32, 0, true);
    view.setUint16(p + 34, 0, true);
    view.setUint16(p + 36, 0, true);
    view.setUint32(p + 38, 0, true);
    view.setUint32(p + 42, offsets[i], true);
    out.set(e.name, p + 46);
    p += 46 + e.name.length;
  });

  view.setUint32(p, END_OF_CENTRAL_DIR, true);
  view.setUint16(p + 4, 0, true);
  view.setUint16(p + 6, 0, true);
  view.setUint16(p + 8, entries.length, true);
  view.setUint16(p + 10, entries.length, true);
  view.setUint32(p + 12, p - centralStart, true);
  view.setUint32(p + 16, centralStart, true);
  view.setUint16(p + 20, 0, true);

  return out;
}

export class ZipWriter {
  #entries = [];
  #names = new Set();

  add(name, data) {
    if (this.#names.has(name)) throw new Error(`Duplicate ZIP entry: ${name}`);
    const bytes = typeof data === 'string' ? encoder.encode(data) : data;
    if (!(bytes instanceof Uint8Array)) throw new TypeError('ZIP entry data must be a string or Uint8Array');
    this.#names.add(name);
    this.#entries.push({ nameStr: name, name: encoder.encode(name), data: bytes, crc: crc32(bytes) });
  }

  toUint8Array(modified = new Date()) {
    const processed = this.#entries.map(e => {
      const deflated = e.data.length > 0 ? deflateSync(e.data) : null;
      if (deflated && deflated.length < e.data.length) {
        return { name: e.name, compressed: deflated, size: e.data.length, crc: e.crc, method: METHOD_DEFLATE };
      }
      return { name: e.name, compressed: e.data, size: e.data.length, crc: e.crc, method: METHOD_STORE };
    });
    return buildZip(processed, modified);
  }

  async toUint8ArrayAsync(modified = new Date()) {
    const processed = await Promise.all(this.#entries.map(async e => {
      if (e.data.length === 0) {
        return { name: e.name, compressed: e.data, size: 0, crc: e.crc, method: METHOD_STORE };
      }
      const deflated = await deflateAsync(e.data);
      if (deflated && deflated.length < e.data.length) {
        return { name: e.name, compressed: deflated, size: e.data.length, crc: e.crc, method: METHOD_DEFLATE };
      }
      return { name: e.name, compressed: e.data, size: e.data.length, crc: e.crc, method: METHOD_STORE };
    }));
    return buildZip(processed, modified);
  }
}
