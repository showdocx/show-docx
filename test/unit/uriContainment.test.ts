import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';

interface FakeUri {
  readonly scheme: string;
  readonly authority: string;
  readonly path: string;
  readonly fsPath: string;
}

type IsUriContained = (target: FakeUri, base: FakeUri, platform: string) => Promise<boolean>;

function fileUri(authority: string, uriPath: string): FakeUri {
  return { scheme: 'file', authority, path: uriPath, fsPath: `\\\\${authority}${uriPath.replaceAll('/', '\\')}` };
}

/** Loads the compiled module with physical containment answered by `contained`. */
function load(contained: (target: string, base: string) => boolean): IsUriContained {
  const exports: Record<string, unknown> = {};
  runInNewContext(readFileSync(path.resolve(__dirname, '..', '..', 'src', 'utils', 'uriContainment.js'), 'utf8'), {
    exports,
    require: (name: string) => {
      if (name === 'node:path' || name === 'path') {return path;}
      if (name === 'vscode') {return { FileType: { SymbolicLink: 64, Directory: 2 }, workspace: {} };}
      if (name === '../mirror/mirrorSafety') {
        return { isPhysicalPathContained: async (target: string, base: string) => contained(target, base) };
      }
      throw new Error(`unexpected require: ${name}`);
    },
  });
  return exports.isUriContained as IsUriContained;
}

describe('isUriContained', () => {
  const isUriContained = load(() => true);
  const base = fileUri('server', '/share/out');

  it('takes a UNC server spelled in another case for the same one on Windows', async () => {
    assert.equal(await isUriContained(fileUri('SERVER', '/share/out/a.png'), base, 'win32'), true);
    assert.equal(await isUriContained(fileUri('Server', '/share/out/a.png'), fileUri('sErVeR', '/share/out'), 'win32'), true);
  });

  it('still refuses another server, or another scheme', async () => {
    assert.equal(await isUriContained(fileUri('other', '/share/out/a.png'), base, 'win32'), false);
    assert.equal(await isUriContained(fileUri('', '/share/out/a.png'), base, 'win32'), false);
    assert.equal(
      await isUriContained({ ...fileUri('server', '/share/out/a.png'), scheme: 'vscode-remote' }, base, 'win32'),
      false,
    );
  });

  it('compares a host exactly where the platform does not fold case', async () => {
    assert.equal(await isUriContained(fileUri('SERVER', '/share/out/a.png'), base, 'linux'), false);
    assert.equal(await isUriContained(fileUri('server', '/share/out/a.png'), base, 'linux'), true);
  });

  it('leaves the path itself to physical containment', async () => {
    const refusing = load(() => false);
    assert.equal(await refusing(fileUri('SERVER', '/share/out/a.png'), base, 'win32'), false);
  });

  it('compares a remote authority exactly, whatever the platform', async () => {
    const remote = (authority: string, uriPath: string): FakeUri =>
      ({ scheme: 'vscode-remote', authority, path: uriPath, fsPath: uriPath });
    assert.equal(
      await isUriContained(remote('ssh-remote+Host', '/out/a.png'), remote('ssh-remote+host', '/out'), 'win32'),
      false,
    );
  });
});
