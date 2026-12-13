import { readFile } from 'node:fs/promises';
import { execFileSync } from 'node:child_process';
import { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export function validateRelease({ manifest, pkg, versions, tracked }, tag) {
  const semver = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/;
  if (!semver.test(manifest.version) || !semver.test(manifest.minAppVersion)) throw new Error('Manifest versions must use x.y.z');
  if (manifest.version !== pkg.version || versions[manifest.version] !== manifest.minAppVersion) throw new Error('Package, manifest and versions metadata disagree');
  if (tag !== undefined && tag !== manifest.version) throw new Error('Release tag does not match manifest version');
  if (manifest.id !== 'excel-hands' || pkg.name !== 'obsidian-excel-hands') throw new Error('Unexpected plugin identity');
  const description = manifest.description;
  if (manifest.isDesktopOnly !== true || typeof description !== 'string' || !description.endsWith('.') || description.length > 250 || description.startsWith('This plugin') || !manifest.author || !manifest.authorUrl) throw new Error('Incomplete manifest metadata');
  const forbidden = tracked.filter(path => /(^|\/)(AGENTS|CLAUDE)\.md$|(^|\/)[^/]*(PLAN|REVIEW)[^/]*\.md$|^(\.claude|\.codex|\.cursor|docs|tests|node_modules)\/|(^|\/)data\.json$|^main\.js$|\.map$/i.test(path));
  if (forbidden.length) throw new Error(`Forbidden tracked files: ${forbidden.join(', ')}`);
  const required = ['README.md', 'README.ko.md', 'LICENSE', 'THIRD_PARTY_NOTICES.md', 'manifest.json', 'versions.json', 'styles.css', 'package.json', 'package-lock.json', `release-notes/${manifest.version}.md`];
  const missing = required.filter(path => !tracked.includes(path));
  if (missing.length) throw new Error(`Missing tracked files: ${missing.join(', ')}`);
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const [manifest, pkg, versions] = await Promise.all(['manifest.json', 'package.json', 'versions.json'].map(async path => JSON.parse(await readFile(path, 'utf8'))));
  const tracked = execFileSync('git', ['ls-files', '-z'], { encoding: 'utf8' }).split('\0').filter(Boolean);
  validateRelease({ manifest, pkg, versions, tracked }, process.argv[2]);
  if (!(await readFile(`release-notes/${manifest.version}.md`, 'utf8')).trim()) throw new Error('Release notes are empty');
  console.log('Release metadata and tracked-file checks passed.');
}
