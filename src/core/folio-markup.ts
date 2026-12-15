import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { applyXmlEdits, type XmlEdit } from './ooxml-structure';
import { unescapeXml } from './xml-text';

/**
 * Markup that the folio engine adds to the working copy (R4). It carries folio's own bookkeeping for
 * rejecting format changes (`folio:resolutionJoins` and others, namespace `urn:stella:folio:review-history:1`)
 * and the previous header/footer references of a section change (element `previousReferences`, namespace
 * `urn:stella:folio:section-reference-history:1`). The working copy keeps it, because folio needs it; a file that
 * leaves for the other side must not carry it: it names the tool and is no part of the document.
 */
export const folioNamespacePrefix = 'urn:stella:folio';
const folioNamespace = /^urn:stella:folio(?::|$)/i;

/** Whether a namespace URI is folio's own (the same rule the export stripper uses). */
export const isFolioNamespace = (uri: string): boolean => folioNamespace.test(uri);

export interface StrippedFolioMarkup {
  xml: string;
  /** Attributes, namespace declarations, Ignorable tokens and elements that were taken out. */
  removed: number;
}

const attributeWithSpace = /(\s+)([^\s=<'"/>]+)(\s*=\s*)(["'])(.*?)\4/gs;

/**
 * Takes the folio markup out of one XML part: the attributes and elements in a folio namespace (whatever
 * prefix the part binds to it), the declarations of those prefixes, and their tokens in `mc:Ignorable` and
 * `mc:PreserveElements`. The prefix is read from the declarations, never assumed. Everything else stays byte for byte.
 */
export function stripFolioMarkup(xml: string): StrippedFolioMarkup {
  // A URI written with character references (`urn:stella:&#102;olio`) has no literal prefix in the text.
  if (!xml.toLowerCase().includes(folioNamespacePrefix) && !xml.includes('&#')) return { xml, removed: 0 };
  const edits: XmlEdit[] = [];
  let removed = 0;

  const visit = (element: XmlElementSpan, inherited: ReadonlySet<string>): void => {
    const open = xml.slice(element.start, element.openEnd);
    const scope = new Set(inherited);
    for (const [, , name, , , value] of open.matchAll(attributeWithSpace)) {
      const declared = /^xmlns:(.+)$/.exec(name);
      if (!declared) continue;
      if (folioNamespace.test(unescapeXml(value))) scope.add(declared[1]);
      else scope.delete(declared[1]);
    }
    const prefix = element.name.includes(':') ? element.name.slice(0, element.name.indexOf(':')) : '';
    if (prefix && scope.has(prefix)) {
      edits.push({ span: { start: element.start, end: element.end }, replacement: '' });
      removed += 1;
      return;
    }
    if (scope.size > 0 || /xmlns:/i.test(open)) {
      let count = 0;
      const rewritten = open.replace(attributeWithSpace, (attribute, space: string, name: string, equals: string, quote: string, value: string) => {
        const declared = /^xmlns:(.+)$/.exec(name);
        if (declared && folioNamespace.test(unescapeXml(value))) {
          count += 1;
          return '';
        }
        const attributePrefix = name.includes(':') ? name.slice(0, name.indexOf(':')) : '';
        if (attributePrefix && scope.has(attributePrefix)) {
          count += 1;
          return '';
        }
        if (/^(?:[^:]+:)?(?:Ignorable|PreserveElements)$/.test(name)) {
          const tokens = value.split(/\s+/).filter(Boolean);
          const kept = tokens.filter((token) => !scope.has(token.includes(':') ? token.slice(0, token.indexOf(':')) : token));
          if (kept.length === tokens.length) return attribute;
          count += tokens.length - kept.length;
          return kept.length === 0 ? '' : `${space}${name}${equals}${quote}${kept.join(' ')}${quote}`;
        }
        return attribute;
      });
      if (rewritten !== open) {
        edits.push({ span: { start: element.start, end: element.openEnd }, replacement: rewritten });
        removed += count;
      }
    }
    element.children.forEach((child) => visit(child, scope));
  };
  indexXmlElements(xml).forEach((root) => visit(root, new Set()));
  return { xml: edits.length ? applyXmlEdits(xml, edits) : xml, removed };
}
