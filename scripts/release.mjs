import { readFileSync, writeFileSync } from 'node:fs';

/**
 * Release helpers, shared by CI and the release workflow.
 *
 *   node scripts/release.mjs check [--tag vX.Y.Z[-pre]]
 *       Fails unless CHANGELOG.md has a dated, non-empty "## [version]" section
 *       and a link definition for package.json's version. With --tag (or when
 *       GITHUB_REF_NAME names a tag) the tag must be v<version>, or
 *       v<version>-pre for a Marketplace pre-release.
 *
 *   node scripts/release.mjs notes [--out file]
 *       Prints that version's CHANGELOG section, for the release body.
 *
 * See docs/releases.md for the whole release process.
 */

const [command, ...args] = process.argv.slice(2);
const { version } = JSON.parse(readFileSync('package.json', 'utf8'));
const changelog = readFileSync('CHANGELOG.md', 'utf8').replace(/\r\n/g, '\n');
const escapedVersion = version.replace(/\./g, '\\.');

function option(name) {
  const index = args.indexOf(name);
  return index === -1 ? undefined : args[index + 1];
}

function section() {
  const heading = new RegExp(`^## \\[${escapedVersion}\\] - \\d{4}-\\d{2}-\\d{2}[ \\t]*$`, 'm').exec(changelog);
  if (!heading) {
    throw new Error(`CHANGELOG.md has no "## [${version}] - YYYY-MM-DD" heading.`);
  }
  const rest = changelog.slice(heading.index + heading[0].length);
  const next = rest.search(/^(?:## |\[[^\]]+\]: )/m);
  const body = (next === -1 ? rest : rest.slice(0, next)).trim();
  if (body === '') {
    throw new Error(`The CHANGELOG.md section for ${version} is empty.`);
  }
  return body;
}

function check() {
  section();
  if (!new RegExp(`^\\[${escapedVersion}\\]: https://`, 'm').test(changelog)) {
    throw new Error(`CHANGELOG.md has no "[${version}]: <compare link>" definition at the end.`);
  }
  const tag = option('--tag') ?? (process.env.GITHUB_REF_TYPE === 'tag' ? process.env.GITHUB_REF_NAME : undefined);
  if (tag !== undefined && tag !== `v${version}` && tag !== `v${version}-pre`) {
    throw new Error(`Tag ${tag} does not match package.json version ${version} (expected v${version} or v${version}-pre).`);
  }
  console.log(`CHANGELOG.md documents ${version}${tag ? `; tag ${tag} matches` : ''}.`);
}

try {
  if (command === 'check') {
    check();
  } else if (command === 'notes') {
    const notes = `${section()}\n`;
    const out = option('--out');
    if (out) {
      writeFileSync(out, notes);
    } else {
      process.stdout.write(notes);
    }
  } else {
    throw new Error('Usage: node scripts/release.mjs check [--tag vX.Y.Z] | notes [--out file]');
  }
} catch (error) {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
}
