import { crc32 } from './crc32.js';
import { inflateRawSync } from '#zlib';

/** True in Node.js (sync inflate available), false in the browser. */
export const hasSyncInflate = typeof inflateRawSync === 'function';

async function inflateAsync(data) {
  if (hasSyncInflate) {
    const r = inflateRawSync(data);
    return new Uint8Array(r.buffer, r.byteOffset, r.byteLength);
  }
  if (typeof globalThis.DecompressionStream === 'function') {
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    const reader = ds.readable.getReader();
    writer.write(data);
    writer.close();
    const chunks = [];
    let total = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value);
      total += value.length;
    }
    const out = new Uint8Array(total);
    let off = 0;
    for (const c of chunks) { out.set(c, off); off += c.length; }
    return out;
  }
  throw new Error('No inflate implementation available (needs Node.js zlib or DecompressionStream)');
}

function inflateSync(data) {
  if (!hasSyncInflate) {
    throw new Error('Sync inflate requires Node.js zlib. In the browser, use `await XlsxReader.load(bytes)` instead of `XlsxReader.from(bytes)`.');
  }
  const r = inflateRawSync(data);
  return new Uint8Array(r.buffer, r.byteOffset, r.byteLength);
}

const decoder = new TextDecoder();

export class ZipReader {
  #entries = new Map();

  constructor(bytes) {
    if (!(bytes instanceof Uint8Array)) throw new TypeError('ZipReader needs a Uint8Array');
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const len = bytes.length;

    // Detect legacy .xls (OLE2 / BIFF) files.
    if (len >= 8 && view.getUint32(0, false) === 0xD0CF11E0 && view.getUint32(4, false) === 0xA1B11AE1) {
      throw new Error(
        'This is a legacy .xls file (OLE2/BIFF format), not .xlsx. ' +
        'Convert it to .xlsx in Excel or LibreOffice before reading.',
      );
    }

    let eocdPos = len - 22;
    while (eocdPos >= 0 && view.getUint32(eocdPos, true) !== 0x06054b50) eocdPos--;
    if (eocdPos < 0) throw new Error('Not a ZIP file (EOCD not found)');

    // Detect ZIP64 (unsupported): EOCD64 locator sits right before the EOCD.
    if (eocdPos >= 20 && view.getUint32(eocdPos - 20, true) === 0x07064b50) {
      throw new Error(
        'This file uses ZIP64 extensions (> 4 GB or > 65 535 entries), which are not supported.',
      );
    }
    // Also flag ZIP64 when EOCD values overflow.
    if (view.getUint32(eocdPos + 16, true) === 0xFFFFFFFF || view.getUint16(eocdPos + 10, true) === 0xFFFF) {
      throw new Error(
        'This file uses ZIP64 extensions (> 4 GB or > 65 535 entries), which are not supported.',
      );
    }

    const count = view.getUint16(eocdPos + 10, true);
    let p = view.getUint32(eocdPos + 16, true);

    for (let i = 0; i < count; i++) {
      if (view.getUint32(p, true) !== 0x02014b50) throw new Error('Bad central directory');
      const method = view.getUint16(p + 10, true);
      const expectedCrc = view.getUint32(p + 16, true);
      const compressedSize = view.getUint32(p + 20, true);
      const uncompressedSize = view.getUint32(p + 24, true);
      const nameLen = view.getUint16(p + 28, true);
      const extraLen = view.getUint16(p + 30, true);
      const commentLen = view.getUint16(p + 32, true);
      const localOffset = view.getUint32(p + 42, true);
      const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLen));

      const localNameLen = view.getUint16(localOffset + 26, true);
      const localExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + localNameLen + localExtraLen;

      this.#entries.set(name, {
        method, compressedSize, uncompressedSize, expectedCrc,
        compressedData: bytes.subarray(dataStart, dataStart + compressedSize),
      });

      p += 46 + nameLen + extraLen + commentLen;
    }

    // Detect encrypted .xlsx files (password-protected).
    if (this.#entries.has('EncryptedPackage')) {
      throw new Error(
        'This .xlsx file is encrypted (password-protected). Decrypt or remove the password before reading.',
      );
    }
  }

  get names() { return [...this.#entries.keys()]; }
  has(name) { return this.#entries.has(name); }

  readSync(name) {
    const e = this.#entries.get(name);
    if (!e) throw new Error(`Entry not found: ${name}`);
    let data;
    if (e.method === 0) {
      data = e.compressedData;
    } else if (e.method === 8) {
      data = inflateSync(e.compressedData);
    } else {
      throw new Error(`Unsupported compression method ${e.method} for ${name}`);
    }
    if (crc32(data) !== e.expectedCrc) throw new Error(`CRC mismatch in ${name}`);
    return data;
  }

  async read(name) {
    const e = this.#entries.get(name);
    if (!e) throw new Error(`Entry not found: ${name}`);
    let data;
    if (e.method === 0) {
      data = e.compressedData;
    } else if (e.method === 8) {
      data = await inflateAsync(e.compressedData);
    } else {
      throw new Error(`Unsupported compression method ${e.method} for ${name}`);
    }
    if (crc32(data) !== e.expectedCrc) throw new Error(`CRC mismatch in ${name}`);
    return data;
  }

  readTextSync(name) { return decoder.decode(this.readSync(name)); }
  async readText(name) { return decoder.decode(await this.read(name)); }
}
