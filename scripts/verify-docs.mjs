// Checks that the documentation still describes the manifest: every command and
// setting in package.json appears in the README tables (and nothing else does),
// defaults match, local media references resolve, and the `npm run` scripts the
// guides mention exist.
import { existsSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const read = (file) => readFileSync(join(root, file), 'utf8');
const manifest = JSON.parse(read('package.json'));
const readme = read('README.md');
const problems = [];

/** The rows of the first table under a heading, as arrays of trimmed cells. */
function tableRows(markdown, heading) {
  const lines = markdown.split(/\r?\n/);
  const start = lines.findIndex((line) => line.trim() === heading);
  if (start === -1) {
    problems.push(`README.md has no "${heading}" section.`);
    return [];
  }
  const rows = [];
  for (const line of lines.slice(start + 1)) {
    if (/^#{1,6} /.test(line)) {
      break;
    }
    if (!line.startsWith('|')) {
      if (rows.length > 0) {
        break;
      }
      continue;
    }
    const cells = line.replace(/^\||\|$/g, '').split(/(?<!\\)\|/).map((cell) => cell.trim());
    rows.push(cells);
  }
  return rows.slice(2);
}

const stripCode = (cell) => cell.replace(/^`|`$/g, '');

function compareSets(kind, documented, declared) {
  for (const name of declared) {
    if (!documented.includes(name)) {
      problems.push(`${kind} ${name} is in package.json but not in README.md.`);
    }
  }
  for (const name of documented) {
    if (!declared.includes(name)) {
      problems.push(`${kind} ${name} is in README.md but not in package.json.`);
    }
  }
  const seen = new Set();
  for (const name of documented) {
    if (seen.has(name)) {
      problems.push(`${kind} ${name} is listed twice in README.md.`);
    }
    seen.add(name);
  }
}

// Commands: the README lists the palette title, "<category>: <title>".
const declaredCommands = (manifest.contributes?.commands ?? []).map((command) =>
  command.category ? `${command.category}: ${command.title}` : command.title);
const documentedCommands = tableRows(readme, '## Commands').map((row) => stripCode(row[0]));
compareSets('Command', documentedCommands, declaredCommands);

// Settings: key and default.
const properties = manifest.contributes?.configuration?.properties ?? {};
const settingRows = tableRows(readme, '## Settings');
compareSets('Setting', settingRows.map((row) => stripCode(row[0])), Object.keys(properties));
for (const row of settingRows) {
  const key = stripCode(row[0]);
  if (!(key in properties) || row[1] === undefined) {
    continue;
  }
  const value = properties[key].default;
  const expected = typeof value === 'string' ? (value === '' ? '""' : value) : String(value);
  if (stripCode(row[1]) !== expected) {
    problems.push(`Setting ${key} defaults to ${expected} in package.json but README.md says ${row[1]}.`);
  }
}

// Local images and links in the guides must point at files that exist.
for (const file of ['README.md', 'CONTRIBUTING.md']) {
  const text = read(file);
  const targets = [
    ...text.matchAll(/(?:src|href)="([^"]+)"/g),
    ...text.matchAll(/\]\(([^)\s]+)\)/g),
  ].map((match) => match[1]);
  for (const target of targets) {
    if (/^(?:[a-z][a-z0-9+.-]*:|#|\/\/)/i.test(target)) {
      continue;
    }
    const path = target.split('#')[0];
    if (path && !existsSync(join(root, path))) {
      problems.push(`${file} refers to ${path}, which does not exist.`);
    }
  }
}

// `npm run <script>` in the guides must name a script that exists.
for (const file of ['README.md', 'CONTRIBUTING.md']) {
  for (const match of read(file).matchAll(/npm run ([a-z][\w:-]*)/g)) {
    if (!(match[1] in manifest.scripts)) {
      problems.push(`${file} mentions "npm run ${match[1]}", which is not a script in package.json.`);
    }
  }
}

if (problems.length > 0) {
  console.error(`Documentation does not match the manifest:\n${[...new Set(problems)].map((p) => `  - ${p}`).join('\n')}`);
  process.exit(1);
}
console.log(`Documentation matches the manifest (${declaredCommands.length} commands, ${Object.keys(properties).length} settings).`);
