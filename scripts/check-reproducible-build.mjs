import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { setTimeout } from 'node:timers/promises';

function build() {
  const result = spawnSync(process.execPath, ['esbuild.config.mjs'], { stdio: 'inherit' });
  assert.equal(result.status, 0, 'Production build failed');
  const bytes = readFileSync('main.js');
  return { hash: createHash('sha256').update(bytes).digest('hex'), bytes: bytes.length };
}
const first = build();
await setTimeout(1100);
const second = build();
assert.deepEqual(second, first, 'Production builds from the same tree must be identical');
console.log(JSON.stringify(second, null, 2));
if (process.argv[2]) writeFileSync(process.argv[2], `${second.hash}\n`);
