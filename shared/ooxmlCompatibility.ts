/**
 * WordprocessingML namespaces and the markup-compatibility rule both sides of
 * the extension read packages by. The host scans XML text
 * (`src/text/xmlScanner.ts`); the webview reads `word/styles.xml` through
 * DOMParser before the host's details arrive. Both have to agree on which
 * elements are Word's and which `mc:AlternateContent` branch counts, or the
 * outline changes the moment the host's answer lands.
 */

export const WORD_MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const WORD_STRICT_NAMESPACE = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
export const MC_NAMESPACE = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** Transitional and Strict OOXML name the same WordprocessingML elements. */
export const WORD_NAMESPACES: ReadonlySet<string> = new Set([WORD_MAIN_NAMESPACE, WORD_STRICT_NAMESPACE]);

/**
 * OOXML namespaces understood by Word and this extension when evaluating
 * `<mc:Choice Requires="...">` (ECMA-376 Part 3, §10.2.1). Kept equal to the
 * host scanner's list.
 */
export const SUPPORTED_MC_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://purl.oclc.org/ooxml/drawingml/main',
  'http://schemas.openxmlformats.org/drawingml/2006/picture',
  'http://purl.oclc.org/ooxml/drawingml/picture',
  'http://schemas.microsoft.com/office/drawing/2010/main',
  'http://schemas.microsoft.com/office/drawing/2014/main',
  'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
  'http://schemas.microsoft.com/office/word/2010/wordml',
  'http://schemas.microsoft.com/office/word/2012/wordml',
  'http://schemas.microsoft.com/office/word/2015/wordml/symex',
  'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  'http://schemas.microsoft.com/office/word/2018/wordml',
  'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
  'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
  'http://schemas.openxmlformats.org/officeDocument/2006/math',
  'http://purl.oclc.org/ooxml/officeDocument/math',
  'urn:schemas-microsoft-com:vml',
  'urn:schemas-microsoft-com:office:office',
  'urn:schemas-microsoft-com:office:word',
]);

/**
 * Prefix bindings assumed only for bare XML that declares no namespaces at
 * all. Kept equal to the host scanner's list.
 */
export const WELL_KNOWN_PREFIX_URIS: Readonly<Record<string, string>> = {
  mc: MC_NAMESPACE,
  w: WORD_MAIN_NAMESPACE,
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  wpg: 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  wpc: 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
  wpi: 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  a14: 'http://schemas.microsoft.com/office/drawing/2010/main',
  a16: 'http://schemas.microsoft.com/office/drawing/2014/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  asvg: 'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  w16: 'http://schemas.microsoft.com/office/word/2018/wordml',
  w16se: 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
  w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  w16sdtdh: 'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
  w16du: 'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  v: 'urn:schemas-microsoft-com:vml',
  o: 'urn:schemas-microsoft-com:office:office',
  w10: 'urn:schemas-microsoft-com:office:word',
};

/**
 * Whether Word would take an `mc:Choice` with this `Requires` value: every
 * prefix it lists must name a namespace Word understands. `resolvePrefix`
 * returns the namespace a prefix is bound to where the Choice stands, or
 * undefined when it is not bound. A Choice that requires nothing is not taken.
 */
export function isMcChoiceSupported(
  requires: string | null | undefined,
  resolvePrefix: (prefix: string) => string | undefined,
): boolean {
  if (requires === null || requires === undefined) {
    return false;
  }
  const prefixes = requires.trim().split(/\s+/).filter((prefix) => prefix !== '');
  if (prefixes.length === 0) {
    return false;
  }
  return prefixes.every((prefix) => {
    const uri = resolvePrefix(prefix);
    return uri !== undefined && SUPPORTED_MC_NAMESPACES.has(uri);
  });
}
