import { readFile } from 'node:fs/promises';

const file = process.argv[2] ?? 'main.js';
const source = await readFile(file, 'utf8');
const patterns = [/createElement\(\s*["'`]script["'`]\s*\)/g, /(?<![\w$.])eval\s*\(/g, /new\s+Function\s*\(/g, /document\.write(?:ln)?\s*\(/g, /importScripts/g];
let failed = false;
for (const pattern of patterns) {
  for (const match of source.matchAll(pattern)) {
    const line = source.slice(0, match.index).split('\n').length;
    console.error(`${file}:${line}: forbidden ${match[0]}`);
    failed = true;
  }
}
if (failed) process.exitCode = 1;
else console.log(`Bundle check passed: ${file}`);
