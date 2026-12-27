// Runs under `node --conditions=browser`. XlsxReader.from() must throw
// a message that mentions load().
import { XlsxReader } from '../src/index.js';

const emptyEocd = new Uint8Array([
  0x50, 0x4b, 0x05, 0x06, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
]);

try {
  XlsxReader.from(emptyEocd);
  process.stdout.write('NO-THROW');
  process.exit(1);
} catch (e) {
  process.stdout.write(e.message);
}
