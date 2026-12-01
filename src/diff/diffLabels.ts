import * as path from 'node:path';

/**
 * Labels two working-tree documents for the diff editor. Different file names
 * need only their basenames; two files that share a basename in different
 * folders include the enclosing folder name (or the shortest folder suffix
 * where they diverge) so the two diff URIs and titles stay distinct.
 */
export function disambiguateDiffLabels(
  leftPath: string,
  rightPath: string,
): readonly [string, string] {
  const leftSegments = splitPathSegments(leftPath);
  const rightSegments = splitPathSegments(rightPath);
  const leftBase = leftSegments.at(-1) ?? path.basename(leftPath);
  const rightBase = rightSegments.at(-1) ?? path.basename(rightPath);

  if (leftBase !== rightBase) {
    return [leftBase, rightBase];
  }

  const leftParents = leftSegments.slice(0, -1);
  const rightParents = rightSegments.slice(0, -1);
  const maxDepth = Math.max(leftParents.length, rightParents.length);

  for (let depth = 1; depth <= maxDepth; depth += 1) {
    const leftFolder = leftParents.slice(Math.max(0, leftParents.length - depth)).join('/');
    const rightFolder = rightParents.slice(Math.max(0, rightParents.length - depth)).join('/');
    if (leftFolder !== rightFolder) {
      return [
        `${leftBase} (${leftFolder || '/'})`,
        `${rightBase} (${rightFolder || '/'})`,
      ];
    }
  }

  return [`${leftBase} (1)`, `${rightBase} (2)`];
}

export function splitPathSegments(filePath: string): string[] {
  return filePath
    .replaceAll('\\', '/')
    .split('/')
    .filter((segment) => segment !== '' && segment !== '.');
}

/**
 * True when two file paths refer to the same path on disk, comparing
 * case-insensitively on Windows.
 */
export function isSameFilePath(
  leftPath: string,
  rightPath: string,
  platform: string = process.platform,
): boolean {
  const normalizedLeft = path.win32.normalize(leftPath);
  const normalizedRight = path.win32.normalize(rightPath);
  if (platform === 'win32') {
    return normalizedLeft.toLowerCase() === normalizedRight.toLowerCase();
  }
  return path.posix.normalize(leftPath) === path.posix.normalize(rightPath);
}

/**
 * Replaces path separators inside a diff label so the virtual diff URI keeps a
 * single filename segment instead of splitting on folder slashes or branch
 * names (such as `spec.docx (v1/docs)` or `spec.docx (origin/main)`).
 */
export function sanitizeDiffUriLabel(label: string): string {
  return label.replaceAll(/[\\/]/g, '›');
}
