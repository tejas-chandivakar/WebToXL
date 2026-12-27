// Browser: no `node:zlib`. Exports null so the compressed-stream fallback
// (DecompressionStream / CompressionStream) is used instead.
// Resolved via the package.json "imports" field (#zlib) when a bundler
// targets the browser (the "default" condition).
export const inflateRawSync = null;
export const deflateRawSync = null;
