import { crc32 } from '../src/zip/crc32.js';
import { inflateRawSync } from 'node:zlib';

const decoder = new TextDecoder();

export function allXmlText(wb) {
  const bytes = wb.toUint8Array();
  const files = readStoredZip(bytes);
  return [...files.values()].join('\n');
}

export function readStoredZip(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const eocd = bytes.length - 22;
  if (view.getUint32(eocd, true) !== 0x06054b50) throw new Error('End of central directory not found');
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const files = new Map();
  for (let i = 0; i < count; i++) {
    if (view.getUint32(p, true) !== 0x02014b50) throw new Error(`Bad central header at ${p}`);
    const method = view.getUint16(p + 10, true);
    const crc = view.getUint32(p + 16, true);
    const compressedSize = view.getUint32(p + 20, true);
    const uncompressedSize = view.getUint32(p + 24, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const offset = view.getUint32(p + 42, true);
    const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLen));
    if (method !== 0 && method !== 8) throw new Error(`${name}: unexpected method ${method}`);
    if (view.getUint32(offset, true) !== 0x04034b50) throw new Error(`${name}: bad local header`);
    const localName = view.getUint16(offset + 26, true);
    const localExtra = view.getUint16(offset + 28, true);
    const start = offset + 30 + localName + localExtra;
    let data;
    if (method === 8) {
      const compressed = bytes.subarray(start, start + compressedSize);
      const inflated = inflateRawSync(compressed);
      data = new Uint8Array(inflated.buffer, inflated.byteOffset, inflated.byteLength);
    } else {
      data = bytes.subarray(start, start + uncompressedSize);
    }
    if (crc32(data) !== crc) throw new Error(`${name}: CRC mismatch`);
    files.set(name, decoder.decode(data));
    p += 46 + nameLen + extraLen + commentLen;
  }
  return files;
}
