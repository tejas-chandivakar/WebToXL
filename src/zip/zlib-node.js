// Node.js: re-export the sync inflate/deflate from the built-in zlib.
// Resolved via the package.json "imports" field (#zlib) when running in Node.
// Browsers get `zlib-browser.js` instead, which exports nulls.
export { inflateRawSync, deflateRawSync } from 'node:zlib';
