let _deflateRawSync = null;

try {
  const zlib = await import('node:zlib');
  _deflateRawSync = zlib.deflateRawSync;
} catch {}

export function deflateSync(data) {
  if (!_deflateRawSync) return null;
  const result = _deflateRawSync(data, { level: 6 });
  return new Uint8Array(result.buffer, result.byteOffset, result.byteLength);
}

export async function deflateAsync(data) {
  const sync = deflateSync(data);
  if (sync) return sync;

  if (typeof globalThis.CompressionStream === 'function') {
    const cs = new CompressionStream('deflate-raw');
    const writer = cs.writable.getWriter();
    const reader = cs.readable.getReader();
    writer.write(data);
    writer.close();
    const chunks = [];
    let totalLen = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value);
      totalLen += value.length;
    }
    const out = new Uint8Array(totalLen);
    let offset = 0;
    for (const c of chunks) { out.set(c, offset); offset += c.length; }
    return out;
  }

  return null;
}
