import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';

/**
 * Runs a compiled module in a fresh context whose `require` and globals the
 * test supplies, so the module's dependencies can be stubbed without loading
 * `vscode`.
 *
 * The script is named after the file it came from. V8 then reports its
 * coverage under that path, and c8 maps it back through the source map to the
 * TypeScript source; an unnamed script's coverage is dropped.
 */
export function runCompiled(compiledPath: string, context: Record<string, unknown>): void {
  runInNewContext(readFileSync(compiledPath, 'utf8'), context, { filename: compiledPath });
}
