import { execFileSync } from 'node:child_process';
import { readFile, stat } from 'node:fs/promises';
import { resolve } from 'node:path';
import { ReadmeProcessor, readManifest } from '@vscode/vsce/out/package.js';

const output = execFileSync(
  process.execPath,
  [resolve('node_modules', '@vscode', 'vsce', 'vsce'), 'ls', '--no-dependencies'],
  { encoding: 'utf8' },
);
const files = output
  .split(/\r?\n/)
  .map((line) => line.trim())
  .filter(Boolean);
const allowedFiles = new Set([
  'CHANGELOG.md',
  'LICENSE',
  'README.md',
  'SECURITY.md',
  'THIRD-PARTY-NOTICES.md',
  'package.json',
  // The only media file read at run time: the Marketplace icon. README images
  // are excluded (.vscodeignore) because vsce points them at the repository.
  'media/icon.png',
]);
const allowedPrefixes = ['dist/'];
// Upper bounds, so that bundling something unintended fails here rather than
// reaching users. Raise them deliberately when the extension really grows.
const maxFileBytes = 1.5 * 1024 * 1024;
const maxTotalBytes = 3 * 1024 * 1024;
const unexpected = files.filter((file) => (
  !allowedFiles.has(file)
  && !allowedPrefixes.some((prefix) => file.startsWith(prefix))
));

if (unexpected.length > 0) {
  throw new Error(`Unexpected VSIX files:\n${unexpected.join('\n')}`);
}

for (const required of [
  'dist/extension.js',
  'dist/mammoth.js',
  'dist/webview/main.js',
  'dist/webview/main.css',
  'LICENSE',
  'THIRD-PARTY-NOTICES.md',
]) {
  if (!files.includes(required)) {
    throw new Error(`Required VSIX file is missing: ${required}`);
  }
}

let totalBytes = 0;
for (const file of files) {
  const { size } = await stat(file);
  totalBytes += size;
  if (size > maxFileBytes) {
    throw new Error(`${file} is ${size} bytes, over the ${maxFileBytes} byte limit per file.`);
  }
}
if (totalBytes > maxTotalBytes) {
  throw new Error(`The VSIX contents total ${totalBytes} bytes, over the ${maxTotalBytes} byte limit.`);
}

// vsce rewrites Markdown links and <img>/<video> sources to absolute URLs, but
// leaves raw HTML attributes alone. A relative one ships unchanged and resolves
// against the Marketplace page instead of the repository, so the README is
// checked in the form vsce produces for the VSIX.
const readmeProcessor = new ReadmeProcessor(await readManifest(), {});
const packagedReadme = (
  await readmeProcessor.processFile({ contents: await readFile('README.md') })
).contents.toString('utf8');
const relativeReferences = [...packagedReadme.matchAll(/\b(href|src)\s*=\s*("([^"]*)"|'([^']*)')/gi)]
  .map((match) => ({ attribute: match[1].toLowerCase(), value: (match[3] ?? match[4]).trim() }))
  .filter(({ value }) => !/^(?:[a-z][a-z0-9+.-]*:|\/\/|#)/i.test(value));

if (relativeReferences.length > 0) {
  const listed = relativeReferences.map(({ attribute, value }) => `${attribute}="${value}"`);
  throw new Error(`Relative href/src in packaged README.md:\n${listed.join('\n')}`);
}

console.log(`Verified ${files.length} VSIX files (${Math.round(totalBytes / 1024)} KB uncompressed).`);
