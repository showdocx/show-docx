import type JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';

/**
 * Resolves Open Packaging Conventions (ECMA-376 Part 2) relationships so every
 * reader and sanitizer operates on the exact same set of package parts as Word,
 * mammoth and docx-preview — rather than assuming fixed `word/document.xml` or
 * `word/header1.xml` paths.
 */

const RELS_NAMESPACE = 'http://schemas.openxmlformats.org/package/2006/relationships';

const OFFICE_DOCUMENT_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument',
]);

const STYLES_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/styles',
]);

const NUMBERING_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/numbering',
]);

const FOOTNOTES_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/footnotes',
]);

const ENDNOTES_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/endnotes',
]);

const HEADER_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/header',
]);

const FOOTER_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/footer',
]);

const COMMENTS_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/comments',
]);

const COMMENTS_EXTENDED_TYPES = new Set([
  'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
]);

const CORE_PROPERTIES_TYPES = new Set([
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  'http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties',
]);

const EXTENDED_PROPERTIES_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/extended-properties',
]);

interface PackageRelationship {
  readonly type: string;
  readonly target: string;
}

export interface DocxPartPaths {
  readonly mainDocument: string | undefined;
  readonly styles: string | undefined;
  readonly numbering: string | undefined;
  readonly footnotes: readonly string[];
  readonly endnotes: readonly string[];
  readonly headers: readonly string[];
  readonly footers: readonly string[];
  readonly comments: readonly string[];
  readonly commentsExtended: string | undefined;
  readonly coreProperties: string | undefined;
  readonly extendedProperties: string | undefined;
}

export interface VisibleTextPartOptions {
  readonly includeHeadersAndFooters?: boolean;
  readonly includeComments?: boolean;
}

/** Resolves the main WordprocessingML document part from `_rels/.rels`, falling back to `word/document.xml`. */
export async function resolveMainDocumentPath(zip: JSZip): Promise<string | undefined> {
  const packageRels = await readRelationships(zip, '_rels/.rels');
  return firstExistingTarget(zip, packageRels, OFFICE_DOCUMENT_TYPES, '', 'word/document.xml');
}

/** Resolves the package's WordprocessingML and metadata parts via `_rels/.rels` and the main document's `.rels`. */
export async function resolveDocxParts(zip: JSZip): Promise<DocxPartPaths> {
  const packageRels = await readRelationships(zip, '_rels/.rels');
  const mainDocument = firstExistingTarget(zip, packageRels, OFFICE_DOCUMENT_TYPES, '', 'word/document.xml');
  const coreProperties = firstExistingTarget(zip, packageRels, CORE_PROPERTIES_TYPES, '', 'docProps/core.xml');
  const extendedProperties = firstExistingTarget(zip, packageRels, EXTENDED_PROPERTIES_TYPES, '', 'docProps/app.xml');

  const mainDir = mainDocument ? dirname(mainDocument) : 'word';
  const docRels = mainDocument ? await readRelationships(zip, relationshipsPathFor(mainDocument)) : [];

  const styles = firstExistingTarget(zip, docRels, STYLES_TYPES, mainDir, 'word/styles.xml');
  const numbering = firstExistingTarget(zip, docRels, NUMBERING_TYPES, mainDir, 'word/numbering.xml');
  const commentsExtended = firstExistingTarget(zip, docRels, COMMENTS_EXTENDED_TYPES, mainDir, 'word/commentsExtended.xml');

  const footnotes = allExistingTargets(zip, docRels, FOOTNOTES_TYPES, mainDir, () => existingSingle(zip, 'word/footnotes.xml'));
  const endnotes = allExistingTargets(zip, docRels, ENDNOTES_TYPES, mainDir, () => existingSingle(zip, 'word/endnotes.xml'));
  const comments = allExistingTargets(zip, docRels, COMMENTS_TYPES, mainDir, () => existingSingle(zip, 'word/comments.xml'));
  const headers = allExistingTargets(zip, docRels, HEADER_TYPES, mainDir, () => matchEntries(zip, /^word\/header\d+\.xml$/i));
  const footers = allExistingTargets(zip, docRels, FOOTER_TYPES, mainDir, () => matchEntries(zip, /^word\/footer\d+\.xml$/i));

  return {
    mainDocument,
    styles,
    numbering,
    footnotes,
    endnotes,
    headers,
    footers,
    comments,
    commentsExtended,
    coreProperties,
    extendedProperties,
  };
}

/**
 * Returns the deduplicated, deterministically ordered set of text-bearing XML parts.
 * The main document always comes first so search line numbers remain stable.
 */
export function getVisibleTextPartPaths(
  parts: DocxPartPaths,
  options: VisibleTextPartOptions = {},
): string[] {
  const includeHeadersAndFooters = options.includeHeadersAndFooters ?? true;
  const includeComments = options.includeComments ?? false;

  const seen = new Set<string>();
  const result: string[] = [];
  if (parts.mainDocument) {
    seen.add(parts.mainDocument);
    result.push(parts.mainDocument);
  }

  const secondary: string[] = [
    ...parts.footnotes,
    ...parts.endnotes,
    ...(includeHeadersAndFooters ? [...parts.headers, ...parts.footers] : []),
    ...(includeComments ? parts.comments : []),
  ];
  secondary.sort((left, right) => left.localeCompare(right));
  for (const name of secondary) {
    if (!seen.has(name)) {
      seen.add(name);
      result.push(name);
    }
  }
  return result;
}

function relationshipsPathFor(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  if (slash < 0) {
    return `_rels/${partPath}.rels`;
  }
  const dir = partPath.slice(0, slash);
  const base = partPath.slice(slash + 1);
  return `${dir}/_rels/${base}.rels`;
}

function dirname(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  return slash < 0 ? '' : partPath.slice(0, slash);
}

async function readRelationships(zip: JSZip, relsPath: string): Promise<PackageRelationship[]> {
  const entryName = findZipEntryName(zip, relsPath);
  if (!entryName) {return [];}
  const file = zip.file(entryName);
  if (!file || file.dir) {return [];}
  const xml = await file.async('text');
  return parseRelationshipsXml(xml);
}

function parseRelationshipsXml(xml: string): PackageRelationship[] {
  if (xml.trim() === '' || /<!DOCTYPE|<!ENTITY/i.test(xml)) {
    return [];
  }
  let malformed = false;
  let document;
  try {
    const parser = new DOMParser({
      onError: () => {malformed = true;},
    });
    document = parser.parseFromString(xml, 'application/xml');
  } catch {
    return [];
  }
  if (malformed || !document.documentElement) {
    return [];
  }

  const results: PackageRelationship[] = [];
  const elements = document.getElementsByTagName('*');
  for (let index = 0; index < elements.length; index += 1) {
    const element = elements.item(index);
    if (!element || element.localName !== 'Relationship' || element.namespaceURI !== RELS_NAMESPACE) {
      continue;
    }
    const targetMode = element.getAttribute('TargetMode')?.trim().toLowerCase();
    if (targetMode === 'external') {continue;}
    const type = element.getAttribute('Type')?.trim();
    const target = element.getAttribute('Target')?.trim();
    if (type && target) {
      results.push({ type, target });
    }
  }
  return results;
}

function firstExistingTarget(
  zip: JSZip,
  relationships: readonly PackageRelationship[],
  types: ReadonlySet<string>,
  baseDir: string,
  fallbackPath: string,
): string | undefined {
  for (const rel of relationships) {
    if (!types.has(rel.type)) {continue;}
    const resolved = resolveZipTarget(zip, baseDir, rel.target);
    if (resolved !== undefined) {return resolved;}
  }
  return findZipEntryName(zip, fallbackPath);
}

function allExistingTargets(
  zip: JSZip,
  relationships: readonly PackageRelationship[],
  types: ReadonlySet<string>,
  baseDir: string,
  fallback: () => string[],
): string[] {
  const seen = new Set<string>();
  const targets: string[] = [];
  for (const rel of relationships) {
    if (!types.has(rel.type)) {continue;}
    const resolved = resolveZipTarget(zip, baseDir, rel.target);
    if (resolved !== undefined && !seen.has(resolved)) {
      seen.add(resolved);
      targets.push(resolved);
    }
  }
  if (targets.length > 0) {
    return targets;
  }
  return fallback();
}

function existingSingle(zip: JSZip, path: string): string[] {
  const entry = findZipEntryName(zip, path);
  return entry ? [entry] : [];
}

function matchEntries(zip: JSZip, pattern: RegExp): string[] {
  return Object.keys(zip.files)
    .filter((name) => {
      const entry = zip.files[name];
      return entry !== undefined && !entry.dir && pattern.test(name);
    })
    .sort((left, right) => left.localeCompare(right));
}

function resolveZipTarget(zip: JSZip, baseDir: string, rawTarget: string): string | undefined {
  const normalized = resolveRelationshipTarget(baseDir, rawTarget);
  if (normalized === undefined) {return undefined;}
  const direct = findZipEntryName(zip, normalized);
  if (direct !== undefined) {return direct;}
  if (normalized.includes('%')) {
    try {
      const decoded = resolveRelationshipTarget(baseDir, decodeURIComponent(rawTarget));
      if (decoded !== undefined) {
        return findZipEntryName(zip, decoded);
      }
    } catch {
      return undefined;
    }
  }
  return undefined;
}

function resolveRelationshipTarget(baseDir: string, target: string): string | undefined {
  const cleaned = target.trim().replaceAll('\\', '/');
  if (cleaned === '') {return undefined;}
  const withoutFragment = cleaned.split('#')[0]?.split('?')[0] ?? '';
  if (withoutFragment === '') {return undefined;}
  const combined = withoutFragment.startsWith('/')
    ? withoutFragment.slice(1)
    : (baseDir === '' ? withoutFragment : `${baseDir}/${withoutFragment}`);
  const segments: string[] = [];
  for (const segment of combined.split('/')) {
    if (segment === '' || segment === '.') {continue;}
    if (segment === '..') {
      if (segments.length === 0) {return undefined;}
      segments.pop();
    } else {
      segments.push(segment);
    }
  }
  return segments.length === 0 ? undefined : segments.join('/');
}

function findZipEntryName(zip: JSZip, targetPath: string): string | undefined {
  const exact = zip.file(targetPath);
  if (exact && !exact.dir) {
    return exact.name;
  }
  const lower = targetPath.toLowerCase();
  for (const name of Object.keys(zip.files)) {
    if (name.toLowerCase() === lower) {
      const entry = zip.files[name];
      if (entry && !entry.dir) {
        return entry.name;
      }
    }
  }
  return undefined;
}
