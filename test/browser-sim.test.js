import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const here = path.dirname(fileURLToPath(import.meta.url));
const runScript = path.join(here, '_browser-sim-run.mjs');
const repoRoot = path.resolve(here, '..');

test('XlsxReader.load() works with node:zlib unavailable (--conditions=browser)', () => {
  const result = spawnSync(
    process.execPath,
    ['--conditions=browser', runScript],
    { encoding: 'utf8', cwd: repoRoot },
  );
  if (result.status !== 0) {
    throw new Error(
      `subprocess exit ${result.status}\nstdout:\n${result.stdout}\nstderr:\n${result.stderr}`,
    );
  }
  assert.equal(result.stdout.trim(), 'PASS');
});

test('XlsxReader.from() throws a helpful error when sync inflate is missing', () => {
  const result = spawnSync(
    process.execPath,
    ['--conditions=browser', path.join(here, '_browser-sim-from-run.mjs')],
    { encoding: 'utf8', cwd: repoRoot },
  );
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /XlsxReader\.load/);
});
