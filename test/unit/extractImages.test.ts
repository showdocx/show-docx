import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';
import * as documentExtensions from '../../shared/documentExtensions';
import * as documentFacts from '../../src/text/documentFacts';
import { forNotification } from '../../src/utils/forNotification';

const FIXTURES = path.join(__dirname, '..', '..', '..', 'test', 'fixtures');

interface FakeUri {
  readonly path: string;
  readonly fsPath: string;
  with(change: { path: string }): FakeUri;
}

function uri(fsPath: string): FakeUri {
  return {
    path: fsPath,
    fsPath,
    with: (change) => uri(change.path),
  };
}

interface Run {
  readonly written: Map<string, Uint8Array>;
  readonly info: string[];
  readonly warnings: Array<{ message: string; modal: boolean }>;
  readonly errors: string[];
  readonly dialogs: number;
  readonly read: number;
}

/**
 * Runs the Extract Images command against a fake editor: the folder the user
 * picks holds `existing`, and `answer` is what they choose when names clash.
 */
async function extract(options: {
  readonly source: FakeUri | undefined;
  readonly data?: () => Uint8Array;
  readonly folder?: FakeUri | undefined;
  readonly existing?: readonly string[];
  readonly answer?: 'Replace' | 'Keep Both';
  /** Names in the folder that are links leading outside it. */
  readonly escaping?: readonly string[];
}): Promise<Run> {
  const written = new Map<string, Uint8Array>();
  const info: string[] = [];
  const warnings: Array<{ message: string; modal: boolean }> = [];
  const errors: string[] = [];
  let dialogs = 0;
  let read = 0;
  const folder = 'folder' in options ? options.folder : uri('/out');
  const fakeVscode = {
    Uri: {
      joinPath: (base: FakeUri, name: string) => uri(path.posix.join(base.path, name)),
    },
    window: {
      showWarningMessage: async (message: string, ...rest: unknown[]) => {
        const settings = rest[0] as { modal?: boolean } | undefined;
        warnings.push({ message, modal: typeof settings === 'object' && settings?.modal === true });
        return settings?.modal ? options.answer : undefined;
      },
      showInformationMessage: async (message: string) => {
        info.push(message);
        return undefined;
      },
      showErrorMessage: async (message: string) => {
        errors.push(message);
        return undefined;
      },
      showOpenDialog: async () => {
        dialogs += 1;
        return folder ? [folder] : undefined;
      },
    },
    workspace: {
      fs: {
        readDirectory: async () => (options.existing ?? []).map((name) => [name, 1]),
        writeFile: async (target: FakeUri, bytes: Uint8Array) => {
          written.set(path.posix.basename(target.path), bytes);
        },
      },
    },
    commands: { executeCommand: async () => undefined },
  };
  const dependencies: Record<string, unknown> = {
    'node:path': path,
    vscode: fakeVscode,
    './text/documentFacts': documentFacts,
    '../shared/documentExtensions': documentExtensions,
    './utils/forNotification': { forNotification },
    './utils/uriContainment': {
      isUriContained: async (file: FakeUri, base: FakeUri) => {
        assert.equal(base.path, folder?.path, 'containment is judged against the chosen folder');
        return !(options.escaping ?? []).includes(path.posix.basename(file.path));
      },
    },
    './log': { getLog: () => ({ info: () => undefined, warn: () => undefined, error: () => undefined }) },
  };
  const exports: Record<string, unknown> = {};
  runInNewContext(readFileSync(path.resolve(__dirname, '..', '..', 'src', 'extractImages.js'), 'utf8'), {
    exports,
    require: (name: string) => {
      if (!(name in dependencies)) {
        throw new Error(`Unexpected require in extractImages test: ${name}`);
      }
      return dependencies[name];
    },
    Promise,
    Uint8Array,
    Error,
  });
  const extractImages = exports.extractImages as (
    source: FakeUri | undefined,
    host: { read(target: FakeUri): Promise<Uint8Array> },
  ) => Promise<void>;
  await extractImages(options.source, {
    read: async () => {
      read += 1;
      return (options.data ?? (() => readFileSync(path.join(FIXTURES, 'with-images.docx'))))();
    },
  });
  return { written, info, warnings, errors, dialogs, read };
}

async function expectedImages(): Promise<Map<string, Uint8Array>> {
  const media = await documentFacts.readMedia(new Uint8Array(readFileSync(path.join(FIXTURES, 'with-images.docx'))));
  assert.ok(media.length > 0, 'the fixture must hold images');
  return new Map(media.map((entry, index) => [
    documentFacts.imageName('spec', index, media.length, entry.name),
    entry.bytes,
  ]));
}

describe('Extracting the images of a document', () => {
  const source = uri('/docs/spec.docx');

  it('asks for a document when the command has none, without reading anything', async () => {
    const run = await extract({ source: undefined });

    assert.equal(run.read, 0);
    assert.equal(run.warnings.length, 1);
    assert.match(run.warnings[0]?.message ?? '', /open or select a Word document/);
  });

  it('writes each valid image under a name taken from the document', async () => {
    const expected = await expectedImages();

    const run = await extract({ source });

    assert.deepEqual([...run.written.keys()].sort(), [...expected.keys()].sort());
    for (const [name, bytes] of expected) {
      assert.deepEqual(run.written.get(name), bytes, name);
    }
    assert.ok(run.info.some((message) => message.includes(`extracted ${expected.size} valid image`)));
  });

  it('says a document has no images without asking for a folder', async () => {
    const run = await extract({ source, data: () => readFileSync(path.join(FIXTURES, 'simple.docx')) });

    assert.equal(run.dialogs, 0);
    assert.deepEqual([...run.written.keys()], []);
    assert.ok(run.info.some((message) => message.includes('contains no valid images')));
  });

  it('writes nothing when the folder dialog is dismissed', async () => {
    const run = await extract({ source, folder: undefined });

    assert.equal(run.dialogs, 1);
    assert.equal(run.written.size, 0);
  });

  it('asks before writing over images already in the folder, and writes nothing when dismissed', async () => {
    const [first] = (await expectedImages()).keys();
    assert.ok(first);

    const run = await extract({ source, existing: [first.toUpperCase()] });

    assert.deepEqual(run.warnings.map((warning) => warning.modal), [true]);
    assert.match(run.warnings[0]?.message ?? '', /^1 of these images already exists in out\.$/);
    assert.equal(run.written.size, 0);
  });

  it('keeps both by giving the new images free numbered names', async () => {
    const expected = await expectedImages();
    const [first] = expected.keys();
    assert.ok(first);

    const run = await extract({ source, existing: [first], answer: 'Keep Both' });

    assert.equal(run.written.has(first), false, 'the image already there is not written over');
    const renamed = documentFacts.freeName(first, (name) => name === first);
    assert.notEqual(renamed, first);
    assert.deepEqual(run.written.get(renamed), expected.get(first));
    assert.equal(run.written.size, expected.size);
  });

  it('writes over the clashing images when the user chooses Replace', async () => {
    const expected = await expectedImages();
    const [first] = expected.keys();
    assert.ok(first);

    const run = await extract({ source, existing: [first], answer: 'Replace' });

    assert.deepEqual([...run.written.keys()].sort(), [...expected.keys()].sort());
  });

  it('does not write through a name in the folder that links outside it', async () => {
    const expected = await expectedImages();
    const [first, ...rest] = expected.keys();
    assert.ok(first);

    const run = await extract({ source, existing: [first], answer: 'Replace', escaping: [first] });

    assert.equal(run.written.has(first), false);
    assert.deepEqual([...run.written.keys()].sort(), rest.sort());
    assert.ok(
      run.warnings.some((warning) => !warning.modal && /skipped 1 image: .*leads outside it/.test(warning.message)),
      JSON.stringify(run.warnings),
    );
  });

  it('reports a document that cannot be read in its own words, with a safe name', async () => {
    const hostile = uri('/docs/[x](command:evil).docx');

    const run = await extract({ source: hostile, data: () => { throw new Error('EACCES: /secret/path'); } });

    assert.equal(run.errors.length, 1);
    assert.match(run.errors[0] ?? '', /could not extract images from/);
    const shown = run.errors[0] ?? '';
    assert.ok(!shown.includes('secret'), shown);
    assert.ok(!shown.includes('](command:'), shown);
    assert.equal(run.written.size, 0);
  });
});
