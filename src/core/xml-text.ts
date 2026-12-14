export function decodeXmlBytes(bytes: Uint8Array, fatal = true): string {
  const [first, second] = bytes;
  const encoding = first === 0xff && second === 0xfe || first === 0x3c && second === 0
    ? 'utf-16le'
    : first === 0xfe && second === 0xff || first === 0 && second === 0x3c
      ? 'utf-16be'
      : 'utf-8';
  return new TextDecoder(encoding, { fatal }).decode(bytes);
}

/**
 * The XML declaration of a part (an optional BOM, then `<?xml ... ?>` at the very start) passed through `edit`; the rest of
 * the part is never looked at. R7a-D1: the declaration is the only place that says how a part is encoded. A pattern that
 * searches the whole text found `encoding=` in the CONTENT of a part (a literal XML example in a w:t) when the
 * declaration itself had none, and rewrote it.
 */
export function inXmlDeclaration(xml: string, edit: (declaration: string) => string): string {
  const declaration = /^\uFEFF?<\?xml(?=[\s?])[^]*?\?>/.exec(xml)?.[0];
  if (declaration === undefined) return xml;
  const next = edit(declaration);
  return next === declaration ? xml : next + xml.slice(declaration.length);
}

/**
 * R7a-C2: a part that was read through decodeXmlBytes (UTF-16 included) and is written back as a JS string is written as
 * UTF-8, so its XML declaration must say UTF-8 (a strict parser reads the bytes as declared). A declaration without an
 * encoding says nothing that could be wrong (UTF-8 is the default) and stays as it is.
 */
export function declaredAsUtf8(xml: string): string {
  return inXmlDeclaration(xml, (declaration) => declaration.replace(/(\sencoding\s*=\s*["'])[^"']*(["'])/i, '$1UTF-8$2'));
}

export function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function unescapeXml(str: string): string {
  const named: Record<string, string> = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' };
  return str.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|quot|apos|amp);/g, (entity, value: string) => {
    if (!value.startsWith('#')) return named[value];
    const hex = value.startsWith('#x');
    const codePoint = Number.parseInt(value.slice(hex ? 2 : 1), hex ? 16 : 10);
    return codePoint <= 0x10ffff ? String.fromCodePoint(codePoint) : entity;
  });
}

/**
 * The value of attribute `name` (a qualified name such as `w:id`) in one XML open tag, entity-decoded; either quote
 * style, whitespace around `=`; `undefined` when the attribute is absent. `name` is matched literally (regex-escaped).
 * The one attribute reader of the core: regexes over raw tags used to be copy-pasted in several modules.
 */
export function xmlAttribute(openTag: string, name: string): string | undefined {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = new RegExp(`(?:^|[ \\t\\r\\n])${escaped}[ \\t\\r\\n]*=[ \\t\\r\\n]*(?:"([^"]*)"|'([^']*)')`).exec(openTag);
  return match ? unescapeXml(match[1] ?? match[2] ?? '') : undefined;
}

/**
 * R4e: the text of an element as the XML parser reads it: CDATA sections are their content, entities and character
 * references are decoded, comments are gone. Identity strings are compared on this text, never on the raw markup.
 */
export function decodeTextContent(raw: string): string {
  return raw.replace(/<!\[CDATA\[([^]*?)\]\]>|<!--[^]*?-->|([^<]+)/g, (_match, cdata: string | undefined, text: string | undefined) =>
    cdata !== undefined ? cdata : text !== undefined ? unescapeXml(text) : '');
}

/**
 * R4e: CDATA sections written as the escaped text they stand for; the rest of the markup is left as it is (a spelling
 * such as `&#65;systent` in a package that had it from the start is the user's own and stays as written).
 */
export function cdataAsText(raw: string): string {
  return raw.replace(/<!\[CDATA\[([^]*?)\]\]>/g, (_section, text: string) => escapeXml(text));
}
