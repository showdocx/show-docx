/**
 * Character references and entity decoding, shared by every reader that decodes
 * document text, so the HTML and the XML readers agree on which references name
 * a character.
 */

const NAMED_ENTITIES: Readonly<Record<string, string>> = {
  amp: '&',
  apos: "'",
  gt: '>',
  lt: '<',
  nbsp: ' ',
  quot: '"',
};

/** Whether a code point may appear in an XML 1.0 document: the `Char` production. */
export function isXmlCharacter(code: number): boolean {
  return code === 0x09 || code === 0x0a || code === 0x0d
    || (code >= 0x20 && code <= 0xd7ff)
    || (code >= 0xe000 && code <= 0xfffd)
    || (code >= 0x10000 && code <= 0x10ffff);
}

/**
 * The character a numeric reference names, from its digits alone (`65` for
 * `&#65;`, `41` for `&#x41;`). Undefined for one that names no character a
 * document may hold — NUL, a lone surrogate, or past the last code point — so
 * the caller keeps the reference as the literal text it then is.
 */
export function decodeCharacterReference(digits: string, hex: boolean): string | undefined {
  if (!(hex ? /^[0-9a-fA-F]+$/ : /^[0-9]+$/).test(digits)) {
    return undefined;
  }
  const code = Number.parseInt(digits, hex ? 16 : 10);
  return Number.isSafeInteger(code) && isXmlCharacter(code) ? String.fromCodePoint(code) : undefined;
}

export function decodeEntities(value: string): string {
  if (!value.includes('&')) {
    return value;
  }
  // Decimal and hexadecimal digits are told apart by the `x`, so `&#10a;` is
  // text rather than a line feed followed by nothing.
  return value.replaceAll(/&(#(?:[0-9]+|[xX][0-9a-fA-F]+)|[a-zA-Z]+);/g, (match, entity: string) => {
    if (entity.startsWith('#')) {
      const isHex = entity[1] === 'x' || entity[1] === 'X';
      return decodeCharacterReference(entity.slice(isHex ? 2 : 1), isHex) ?? match;
    }
    const name = entity.toLowerCase();
    // Own keys only: `&constructor;` is text, not Object's constructor.
    return Object.hasOwn(NAMED_ENTITIES, name) ? NAMED_ENTITIES[name] ?? match : match;
  });
}
