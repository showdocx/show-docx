import { findFolded } from '../../shared/searchFold';
import { decodeEntities } from './xmlEntities';
import { DocxPackage, isXmlPartName, loadDocxPackage } from '../docxLoader';
import type { ZipValidationOptions } from '../docxLoader';
import { readHiddenStyleInfo, removeHiddenRuns } from './hiddenText';
import type { HiddenStyleInfo } from './hiddenText';
import { getVisibleTextPartPaths } from './ooxmlParts';
import { resolveAlternateContent, xmlTextContent } from './xmlScanner';

/**
 * Plain text pulled straight out of a document's XML, for finding words in it.
 *
 * This is deliberately not the converter the viewer and the exports use. That
 * one produces something to read; this one produces something to search, over
 * every Word file in a workspace at once, where the cost of a full conversion
 * per file would be the difference between a search that feels instant and one
 * that does not. Nothing here is ever shown as the document — only as the line
 * a match was found on.
 */

export interface SearchTextOptions {
  /**
   * Whether headers and footers are read. They are for searching; a word count
   * leaves them out, as Word's does, because they repeat on every page rather
   * than being part of what the document says.
   */
  readonly headersAndFooters?: boolean;
}

/**
 * Given bytes, the package is opened with only its markup inflated: a search
 * over a workspace must not decompress every picture in every document.
 */
export async function extractSearchText(
  data: Uint8Array | DocxPackage,
  options: SearchTextOptions = {},
  zipOptions?: ZipValidationOptions,
): Promise<string> {
  const docx = data instanceof DocxPackage
    ? data
    : await loadDocxPackage(data, { ...zipOptions, entryFilter: isXmlPartName });
  const headersAndFooters = options.headersAndFooters ?? true;
  const parts = await docx.parts();
  const stylesXml = parts.styles ? (await docx.readText(parts.styles) ?? '') : '';
  const hiddenStyles = readHiddenStyleInfo(stylesXml);
  // The body first, then the rest by name, so the same document always reads
  // the same way and a match keeps the same line number between searches.
  const names = getVisibleTextPartPaths(parts, {
    includeHeadersAndFooters: headersAndFooters,
    includeComments: false,
  });

  const partsText: string[] = [];
  for (const name of names) {
    const xml = await docx.readText(name);
    if (xml !== undefined) {
      partsText.push(xmlToLines(xml, hiddenStyles));
    }
  }
  return partsText.filter((part) => part !== '').join('\n');
}

/**
 * Turns WordprocessingML into one line per paragraph.
 *
 * Alternate content is resolved using Word's Choice/Fallback rule first, hidden
 * runs are stripped, and only visible text nodes (`w:t`, `a:t`, `m:t`) are
 * collected while skipping non-visible subtrees such as field codes, field
 * data, deleted runs, and move-source blocks.
 */
export function xmlToLines(xml: string, hiddenStyles?: HiddenStyleInfo): string {
  const resolved = resolveAlternateContent(xml);
  const withoutHidden = removeHiddenRuns(resolved, hiddenStyles);
  const text = xmlTextContent(withoutHidden);

  return decodeEntities(text)
    .split('\n')
    .map((line) => line.replaceAll(/[^\S\n]+/g, ' ').trim())
    .filter((line) => line !== '')
    .join('\n');
}
export interface TextMatch {
  /** Zero-based index of the line the match is on. */
  readonly line: number;
  /** The whole line, for showing the match in context. */
  readonly text: string;
  /** Where the match starts within `text`. */
  readonly column: number;
}

/**
 * Every occurrence of `query`, matched literally and without regard to case.
 * Literally: someone searching a specification for "s. 4(a)" means those
 * characters, not a pattern.
 */
export function findMatches(
  text: string,
  query: string,
  limit: number,
): { matches: TextMatch[]; truncated: boolean } {
  const matches: TextMatch[] = [];
  if (query === '' || text === '') {
    return { matches, truncated: false };
  }

  const lines = text.split('\n');
  for (let line = 0; line < lines.length; line += 1) {
    const value = lines[line] ?? '';
    // One more than the room left, so running out is reported as truncation.
    const found = findFolded(value, query, limit - matches.length + 1);
    for (const match of found.matches) {
      if (matches.length >= limit) {
        return { matches, truncated: true };
      }
      matches.push({ line, text: value, column: match.start });
    }
  }
  return { matches, truncated: false };
}

/**
 * A window of the line around the match, so a hit in a long paragraph is
 * readable in a list rather than being cut off before it.
 */
export function snippet(match: TextMatch, queryLength: number, width = 120): string {
  const { text, column } = match;
  if (text.length <= width) {
    return text;
  }

  const half = Math.max(0, Math.floor((width - queryLength) / 2));
  const start = Math.max(0, column - half);
  const end = Math.min(text.length, start + width);
  return `${start > 0 ? '...' : ''}${text.slice(start, end)}${end < text.length ? '...' : ''}`;
}
