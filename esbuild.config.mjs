import { build } from 'esbuild';
import { readFile } from 'node:fs/promises';
import { jszipShimsPlugin } from './scripts/jszip-shims.mjs';

const manifest = JSON.parse(await readFile('manifest.json', 'utf8'));
const packageJson = JSON.parse(await readFile('package.json', 'utf8'));
const versions = JSON.parse(await readFile('versions.json', 'utf8'));
if (manifest.id !== 'excel-hands' || manifest.version !== packageJson.version || versions[manifest.version] !== manifest.minAppVersion) {
  throw new Error('manifest.json, package.json and versions.json must declare the same plugin release.');
}
await build({
  entryPoints: ['src/main.ts'], bundle: true, outfile: 'main.js', format: 'cjs',
  platform: 'browser', target: 'es2022', sourcemap: false, logLevel: 'info',
  external: ['obsidian', 'electron', 'node:crypto', 'node:fs/promises', 'node:zlib'],
  banner: { js: `/* ${manifest.name} ${manifest.version} | MIT | Includes JSZip; see THIRD_PARTY_NOTICES.md */` },
  plugins: [jszipShimsPlugin()],
});
