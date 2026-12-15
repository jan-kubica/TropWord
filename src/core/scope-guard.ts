import { w14ParaIdOf, w14Prefixes, withoutW14Ids } from './para-ids';
import { SaxesParser } from 'saxes';
import { canonicalizeBlocks, canonicalizeElement, canonicalizeXml, parseXml, type XmlElement } from './canon-xml';
import { decodeXmlBytes } from './xml-text';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { equalBytes } from './bytes';
import { isDisposableBlockSdt } from './block-sdt-mark';
import { readZipPackage } from './zip-cache';

/**
 * Scope guard (R2): after an operation the package may differ from the last good bytes only where the operation
 * works. Parts outside `parts` must be byte for byte the same after a selective save, and canonically the same after
 * a full repack (folio rewrites the package then). In word/document.xml every paragraph whose canonical form changed,
 * appeared or disappeared must carry a `w14:paraId` from `paragraphs` (the operation's paragraphs and the ones it
 * created); `w14:paraId`, `w14:textId` and `w:rsid*` are ignored by the canonical form.
 */
export interface ScopeExpectation {
  /** Part names (exact) the operation may change. */
  parts: readonly string[];
  /** paraIds of the paragraphs the operation may change, create or remove. */
  paragraphs: ReadonlySet<string>;
  /** True when the engine rewrote the whole package (canonical comparison of the other parts). */
  repack: boolean;
  /**
   * True when the operation explicitly merged a paragraph out of a disposable block `<w:sdt>` (such as a Google Docs
   * `goog_rdk_*` wrapper) whose sole in-scope `<w:p>` was removed. Only those emptied wrappers are unwrapped in
   * `beforeXml` before checking structure and paragraph containers; every other `<w:sdt>` and paragraph stays guarded.
   */
  allowDropEmptiedSdts?: boolean;
}

interface Paragraph {
  /** The paragraph's XML without w14:paraId / w14:textId: equal raw forms need no canonical comparison. */
  raw: string;
  canon: string;
  paraId?: string;
  text: string;
  /** Where the paragraph stands: the body, or table/row/cell, text box, content control (by their order). */
  place: string;
}

const documentPart = 'word/document.xml';

const DCTERMS = 'http://purl.org/dc/terms/';

/**
 * R7a-B1: the core-properties part with the TEXT of dcterms:modified blanked, as bytes. Only an element whose namespace URI
 * is http://purl.org/dc/terms/ and whose local name is "modified", directly under the root, qualifies (the prefix is
 * whatever the file binds); a lookalike in CDATA, in another namespace or deeper in the tree is ordinary content. Everything
 * else, down to the attributes of that element, is compared as before. A part that does not parse is returned as it is.
 */
function withoutModifiedTime(bytes: Uint8Array): Uint8Array {
  const xml = decodeXmlBytes(bytes, false);
  const ranges: Array<[number, number]> = [];
  const parser = new SaxesParser({ xmlns: true, position: true });
  let depth = 0;
  let open: { start: number; clean: boolean } | undefined;
  parser.on('opentag', (tag) => {
    if (open) open.clean = false;
    else if (depth === 1 && tag.uri === DCTERMS && tag.local === 'modified' && !tag.isSelfClosing) open = { start: parser.position, clean: true };
    depth += 1;
  });
  parser.on('closetag', () => {
    depth -= 1;
    if (open && depth === 1) {
      if (open.clean) ranges.push([open.start, xml.lastIndexOf('</', parser.position - 1)]);
      open = undefined;
    }
  });
  try {
    parser.write(xml).close();
  } catch {
    return bytes;
  }
  if (ranges.length === 0) return bytes;
  // R7a-C1: only the text nodes of the element (plain text, entities, CDATA) are blanked; an XML comment or a processing
  // instruction inside it is not text and stays in what is compared.
  let next = '';
  let from = 0;
  for (const [start, end] of ranges) {
    next += xml.slice(from, start);
    next += xml.slice(start, end).replace(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>|[^<]+/g, (node) => (node.startsWith('<!--') || node.startsWith('<?') ? node : ''));
    from = end;
  }
  return new TextEncoder().encode(next + xml.slice(from));
}

/**
 * Text of every element of a part, in order: canonicalizeXml keeps the text of w:t only, and in core.xml the text is the
 * content. R7a-C1: whitespace between the child elements of an element is layout (indentation), not text.
 */
function textsOf(bytes: Uint8Array): string[] {
  const texts: string[] = [];
  const visit = (element: XmlElement): void => {
    texts.push(element.children.length > 0 && element.text.trim() === '' ? '' : element.text);
    element.children.forEach(visit);
  };
  visit(parseXml(decodeXmlBytes(bytes, false)));
  return texts;
}

async function readParts(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
  const pkg = await readZipPackage(bytes);
  const parts = new Map<string, Uint8Array>();
  for (const name of pkg.paths()) {
    const raw = await pkg.bytes(name);
    if (raw) parts.set(name, raw);
  }
  return parts;
}

const sameBytes = equalBytes;

function sameCanonically(name: string, a: Uint8Array, b: Uint8Array): boolean {
  if (sameBytes(a, b)) return true;
  if (!/\.(xml|rels)$/i.test(name)) return false;
  try {
    return canonicalizeXml(decodeXmlBytes(a, false)) === canonicalizeXml(decodeXmlBytes(b, false));
  } catch {
    return false;
  }
}

/** Every w:p of the document part (also in tables and text boxes) with its canonical form and paraId. */
function paragraphsOf(xml: string): Paragraph[] {
  const found: Paragraph[] = [];
  const header = xml.match(/<w:document\b[^>]*>/)?.[0] ?? '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">';
  const counters = new Map<string, number>();
  const visit = (element: XmlElementSpan, place: string, index: number, insideParagraph = false): void => {
    if (element.name === 'w:p') {
      const outer = xml.slice(element.start, element.end);
      const open = xml.slice(element.start, element.openEnd);
      let cached: string | undefined;
      const canonical = (): string => {
        if (cached !== undefined) return cached;
        try {
          // The wrapper only declares the namespaces. canonicalizeBlocks also glues neighbouring runs with equal properties (N5).
          cached = JSON.stringify(canonicalizeBlocks(`${header}<w:body>${outer}</w:body></w:document>`));
        } catch {
          cached = outer;
        }
        return cached;
      };
      const text = (outer.match(/<w:t(?:\s[^>]*)?>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, '')).join('');
      const prefixes = w14Prefixes(xml);
      const raw = withoutW14Ids(outer, prefixes);
      found.push({ raw, get canon() { return canonical(); }, paraId: w14ParaIdOf(open, prefixes), text, place });
    }
    let here = place;
    // Inline w:sdt inside w:p (e.g. Google Docs goog_rdk wrappers around tracked changes) is part of that paragraph,
    // not a block container; counting it would shift the container index of every block-level w:sdtContent after it.
    if (element.name === 'w:tbl' || element.name === 'w:txbxContent' || (element.name === 'w:sdtContent' && !insideParagraph)) {
      const n = counters.get(element.name) ?? 0;
      counters.set(element.name, n + 1);
      here = `${place}/${element.name}#${n}`;
    } else if (element.name === 'w:tr' || element.name === 'w:tc') {
      here = `${place}/${element.name}#${index}`;
    }
    const nextInsideParagraph = element.name === 'w:txbxContent' ? false : insideParagraph || element.name === 'w:p';
    const seen = new Map<string, number>();
    for (const child of element.children) {
      const i = seen.get(child.name) ?? 0;
      seen.set(child.name, i + 1);
      visit(child, here, i, nextInsideParagraph);
    }
  };
  indexXmlElements(xml).forEach((element) => visit(element, '', 0));
  return found;
}

/** Returns one sentence naming what the operation changed outside its scope, or null. */
export async function describeScopeViolation(before: Uint8Array, after: Uint8Array, expected: ScopeExpectation): Promise<string | null> {
  const [left, right] = await Promise.all([readParts(before), readParts(after)]);
  const allowed = new Set(expected.parts);
  const names = [...new Set([...left.keys(), ...right.keys()])].sort().filter((name) => !allowed.has(name) && name !== documentPart);
  // A part that appears or disappears is named first: [Content_Types].xml then only follows from it.
  for (const name of names) {
    const a = left.get(name);
    const b = right.get(name);
    if (!a || !b) {
      return `nie zastosowano: operacja ${a ? 'usunęłaby' : 'dodałaby'} część pakietu ${name}, której nie dotyczy (sprawdzono listę części pakietu przed i po zapisie).`;
    }
  }
  for (const name of names) {
    let a = left.get(name)!;
    let b = right.get(name)!;
    // R7a-1: folio sets dcterms:modified to the time of the save in every file that has the element (all files written by Word do).
    // That is the time of the edit, as Word itself writes it, not a change of a part the operation does not concern.
    if (name === 'docProps/core.xml') {
      a = withoutModifiedTime(a);
      b = withoutModifiedTime(b);
    }
    let same = expected.repack ? sameCanonically(name, a, b) : sameBytes(a, b);
    if (same && expected.repack && name === 'docProps/core.xml' && !sameBytes(a, b)) {
      try {
        same = JSON.stringify(textsOf(a)) === JSON.stringify(textsOf(b));
      } catch {
        same = false;
      }
    }
    if (!same) {
      return `nie zastosowano: operacja zmieniłaby część pakietu ${name}, której nie dotyczy (sprawdzono ${expected.repack ? 'kanonicznie' : 'bajt po bajcie'} wszystkie części poza dozwolonymi).`;
    }
  }
  const a = left.get(documentPart);
  const b = right.get(documentPart);
  if (!a || !b) return a || b ? `nie zastosowano: operacja zmieniłaby obecność części ${documentPart}.` : null;
  if (sameBytes(a, b)) return null;
  const rawBeforeXml = decodeXmlBytes(a, false);
  const afterXml = decodeXmlBytes(b, false);
  const beforeXml = expected.allowDropEmptiedSdts
    ? unwrapDroppedEmptiedSdts(rawBeforeXml, afterXml, expected.paragraphs)
    : rawBeforeXml;
  const structure = describeStructureChange(beforeXml, afterXml);
  if (structure) {
    return `nie zastosowano: zapis zmieniłby w word/document.xml element spoza akapitów (${structure}) (sprawdzono kanonicznie wszystko poza akapitami).`;
  }
  const offending = firstParagraphOutsideScope(paragraphsOf(beforeXml), paragraphsOf(withoutAddedReplyRanges(beforeXml, afterXml, left)), expected.paragraphs);
  if (offending?.moved) {
    const quote = offending.paragraph.text.slice(0, 40);
    return `nie zastosowano: zapis przeniósłby akapit operacji${quote ? ` („${quote}”)` : ''} w inne miejsce dokumentu (sprawdzono w word/document.xml miejsce akapitu o tym samym w14:paraId: treść główna, komórka tabeli albo pole tekstowe, i kolejność akapitów).`;
  }
  if (offending) {
    const quote = offending.paragraph.text.slice(0, 40);
    return `nie zastosowano: zapis zmieniłby akapit spoza zakresu operacji${quote ? ` („${quote}”)` : ''} (sprawdzono kanonicznie każdy akapit word/document.xml i miejsce, w którym stoi: treść główna, komórka tabeli albo pole tekstowe).`;
  }
  return null;
}

/**
 * R5b-E (E6): folio gives a reply in a Word thread (a comment of comments.xml whose paragraph has a w15:paraIdParent in
 * commentsExtended.xml) that had no marker in the text the range of its thread the first time it saves the paragraph:
 * a start, an end and a reference with the reply's w:id next to the parent's. Word writes replies so. Those markers
 * are left out of the paragraphs after the operation, only for a reply that had no marker of any kind before and
 * only where they stand right next to a marker of the same kind of its parent; anything else is compared as before.
 */
function withoutAddedReplyRanges(beforeXml: string, afterXml: string, parts: ReadonlyMap<string, Uint8Array>): string {
  const comments = parts.get('word/comments.xml');
  const extended = parts.get('word/commentsExtended.xml');
  if (!comments || !extended) return afterXml;
  const commentsXml = decodeXmlBytes(comments, false);
  const parentOf = new Map<string, string>();
  for (const match of decodeXmlBytes(extended, false).matchAll(/<w15:commentEx\b[^>]*>/g)) {
    const paraId = /\bw15:paraId="([^"]+)"/.exec(match[0])?.[1];
    const parent = /\bw15:paraIdParent="([^"]+)"/.exec(match[0])?.[1];
    if (paraId && parent) parentOf.set(paraId, parent);
  }
  if (parentOf.size === 0) return afterXml;
  // The w:id of each comment by the w14:paraId of its last paragraph (the one commentsExtended names).
  const idByParaId = new Map<string, string>();
  for (const match of commentsXml.matchAll(/<w:comment\b[^>]*\bw:id="([^"]+)"[^>]*>([\s\S]*?)<\/w:comment>/g)) {
    const paraIds = [...match[2].matchAll(/\bw14:paraId="([^"]+)"/g)];
    if (paraIds.length) idByParaId.set(paraIds[paraIds.length - 1][1], match[1]);
  }
  // R5b-F (F4): a reply's markers may stand next to its parent's or next to another reply's of the same thread (Word
  // writes the replies in a row after the parent's marker, in any order of commentsExtended.xml).
  const rootOf = (paraId: string): string => {
    let at = paraId;
    for (let step = 0; step < 64 && parentOf.has(at); step += 1) at = parentOf.get(at)!;
    return at;
  };
  const thread = new Map<string, string[]>();
  for (const [paraId, id] of idByParaId) {
    const root = rootOf(paraId);
    thread.set(root, [...(thread.get(root) ?? []), id]);
  }
  const replies: Array<{ id: string; anchors: string[] }> = [];
  for (const [paraId] of parentOf) {
    const id = idByParaId.get(paraId);
    if (!id || !idByParaId.has(parentOf.get(paraId)!)) continue;
    // R5b-F (F1): a w:id is data, never part of a pattern.
    if (new RegExp(`<w:comment(?:RangeStart|RangeEnd|Reference)\\b[^>]*\\bw:id="${escapeRegExp(id)}"`).test(beforeXml)) continue;
    replies.push({ id, anchors: (thread.get(rootOf(paraId)) ?? []).filter((other) => other !== id) });
  }
  let xml = afterXml;
  for (let changed = true; changed;) {
    changed = false;
    for (const { id, anchors } of replies) {
      for (const anchor of anchors) {
        const next = withoutReplyNextTo(xml, id, anchor);
        if (next !== xml) { xml = next; changed = true; }
      }
    }
  }
  return xml;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * The reply's start, end and reference right after the anchor's of the same kind are left out. A reference run of the
 * reply may carry no run properties but a character style (R5b-F, F1).
 */
function withoutReplyNextTo(xml: string, id: string, anchor: string): string {
  let out = xml;
  for (const kind of ['RangeStart', 'RangeEnd']) {
    const theirs = `<w:comment${kind} w:id="${anchor}"/>`;
    out = out.split(`${theirs}<w:comment${kind} w:id="${id}"/>`).join(theirs);
  }
  const theirs = `<w:commentReference w:id="${escapeRegExp(anchor)}"\\/><\\/w:r>`;
  const mine = `<w:r>(?:<w:rPr\\/>|<w:rPr>(?:<w:rStyle w:val="[^"<>]*"\\/>)?<\\/w:rPr>)?<w:commentReference w:id="${escapeRegExp(id)}"\\/><\\/w:r>`;
  return out.replace(new RegExp(`(${theirs})${mine}`, 'g'), '$1');
}

/**
 * Aligns the paragraphs before and after in document order. Equal paragraphs pair up; the operation's paragraphs
 * (paraId in scope) may be changed, inserted or removed; a paragraph without paraId may change only in the place
 * of a paragraph of the operation on the other side (folio writes the original XML back after a reject; the first
 * save adds paraIds). Returns the first paragraph that does not fit, or undefined.
 */
function firstParagraphOutsideScope(before: Paragraph[], after: Paragraph[], scope: ReadonlySet<string>): { paragraph: Paragraph; moved?: boolean } | undefined {
  const same = (x: Paragraph | undefined, y: Paragraph | undefined) =>
    Boolean(x && y && x.place === y.place && (x.raw === y.raw || x.canon === y.canon));
  const inScope = (p: Paragraph | undefined) => Boolean(p?.paraId && scope.has(p.paraId));
  // R2d (B4): the operation's paragraph may change, appear or disappear, but not move: a paraId present on both
  // sides is never paired as a removal plus an insertion, and a change in place keeps the paragraph's place.
  const beforeIds = new Set(before.flatMap((p) => (p.paraId ? [p.paraId] : [])));
  const afterIds = new Set(after.flatMap((p) => (p.paraId ? [p.paraId] : [])));
  const removable = (p: Paragraph | undefined) => inScope(p) && !afterIds.has(p!.paraId!);
  const insertable = (p: Paragraph | undefined) => inScope(p) && !beforeIds.has(p!.paraId!);
  let i = 0;
  let j = 0;
  while (i < before.length || j < after.length) {
    const a = before[i];
    const b = after[j];
    if (same(a, b)) {
      i += 1;
      j += 1;
    } else if (insertable(b) && (!a || same(a, after[j + 1]))) {
      j += 1;
    } else if (removable(a) && (!b || same(before[i + 1], b))) {
      i += 1;
    } else if (a && b && a.place === b.place && ((inScope(b) && (inScope(a) || !a.paraId)) || (inScope(a) && !b.paraId)) &&
      // R2h / D18: a paragraph whose paraId still stands on the other side must pair with that same paraId,
      // never with a newly inserted or removed neighbour (e.g. a batch that inserts a paragraph right before an edited one).
      (!b.paraId || b.paraId === a.paraId || !beforeIds.has(b.paraId)) &&
      (!a.paraId || a.paraId === b.paraId || !afterIds.has(a.paraId))) {
      i += 1;
      j += 1;
    } else if (removable(a)) {
      i += 1;
    } else if (insertable(b)) {
      j += 1;
    } else {
      if (inScope(b) && beforeIds.has(b!.paraId!)) return { paragraph: b!, moved: true };
      if (inScope(a) && afterIds.has(a!.paraId!)) return { paragraph: after.find((p) => p.paraId === a!.paraId)!, moved: true };
      return { paragraph: (b ?? a)! };
    }
  }
  return undefined;
}

/** document.xml without its paragraphs (a w:p inside a w:p, e.g. in a text box, goes with its outer paragraph). */
function skeletonOf(xml: string): string {
  const cuts: Array<[number, number]> = [];
  const visit = (element: XmlElementSpan): void => {
    if (element.name === 'w:p') {
      cuts.push([element.start, element.end]);
      return;
    }
    element.children.forEach(visit);
  };
  indexXmlElements(xml).forEach(visit);
  let out = '';
  let at = 0;
  for (const [start, end] of cuts) {
    out += xml.slice(at, start);
    at = end;
  }
  return withoutW14Ids(out + xml.slice(at), w14Prefixes(xml));
}

/** Name of the first element outside paragraphs that differs canonically (attributes of the root aside), or null. */
function describeStructureChange(beforeXml: string, afterXml: string): string | null {
  const left = skeletonOf(beforeXml);
  const right = skeletonOf(afterXml);
  if (left === right) return null;
  let a: XmlElement;
  let b: XmlElement;
  try {
    a = parseXml(left);
    b = parseXml(right);
  } catch {
    return 'word/document.xml';
  }
  const flat = (root: XmlElement): XmlElement[] => {
    const list: XmlElement[] = [];
    const walk = (el: XmlElement) => {
      list.push(el);
      el.children.forEach(walk);
    };
    root.children.forEach(walk);
    return list;
  };
  const own = (el: XmlElement) => canonicalizeElement({ ...el, children: [] });
  const name = (el: XmlElement) => /^<([^\s>]+)/.exec(canonicalizeElement({ ...el, attrs: [], children: [], text: '' }))?.[1] ?? el.tag;
  const x = flat(a).filter((el) => own(el) !== '');
  const y = flat(b).filter((el) => own(el) !== '');
  for (let k = 0; k < Math.max(x.length, y.length); k++) {
    if (!x[k] || !y[k] || own(x[k]) !== own(y[k])) return name(x[k] ?? y[k]);
  }
  return null;
}

/**
 * Unwraps ONLY disposable block-level `<w:sdt>` controls in `beforeXml` whose sole inner `<w:p>` carries a
 * `w14:paraId` in `scope` that was removed in `afterXml`. Used exclusively when `allowDropEmptiedSdts` is set, so
 * every untouched `<w:sdt>` and every untouched paragraph (including its container index) stays strictly guarded.
 */
function unwrapDroppedEmptiedSdts(beforeXml: string, afterXml: string, scope: ReadonlySet<string>): string {
  if (!beforeXml.includes('<w:sdt') || scope.size === 0) return beforeXml;
  const afterPrefixes = w14Prefixes(afterXml);
  const afterParaIds = new Set<string>();
  const collectAfter = (element: XmlElementSpan): void => {
    if (element.name === 'w:p') {
      const id = w14ParaIdOf(afterXml.slice(element.start, element.openEnd), afterPrefixes);
      if (id) afterParaIds.add(id);
    }
    element.children.forEach(collectAfter);
  };
  indexXmlElements(afterXml).forEach(collectAfter);

  const beforePrefixes = w14Prefixes(beforeXml);
  const soleRemovedParagraph = (sdt: XmlElementSpan): XmlElementSpan | undefined => {
    if (!isDisposableBlockSdt(beforeXml, sdt)) return undefined;
    const content = sdt.children.find((child) => child.name === 'w:sdtContent');
    if (!content || content.children.length !== 1) return undefined;
    const sole = content.children[0]!;
    if (
      beforeXml.slice(content.openEnd, sole.start).trim() !== '' ||
      beforeXml.slice(sole.end, content.closeStart).trim() !== ''
    ) {
      return undefined;
    }
    if (sole.name === 'w:p') {
      const id = w14ParaIdOf(beforeXml.slice(sole.start, sole.openEnd), beforePrefixes);
      return id && scope.has(id) && !afterParaIds.has(id) ? sole : undefined;
    }
    if (sole.name === 'w:sdt') return soleRemovedParagraph(sole);
    return undefined;
  };

  const replacements: Array<{ start: number; end: number; inner: string }> = [];
  const visit = (element: XmlElementSpan, insideParagraph = false): void => {
    if (element.name === 'w:sdt' && !insideParagraph) {
      const innerP = soleRemovedParagraph(element);
      if (innerP) {
        replacements.push({ start: element.start, end: element.end, inner: beforeXml.slice(innerP.start, innerP.end) });
        return;
      }
    }
    const nextInsideParagraph = element.name === 'w:txbxContent' ? false : insideParagraph || element.name === 'w:p';
    for (const child of element.children) visit(child, nextInsideParagraph);
  };
  indexXmlElements(beforeXml).forEach((el) => visit(el));
  if (replacements.length === 0) return beforeXml;

  let out = beforeXml;
  for (const rep of replacements.sort((a, b) => b.start - a.start)) {
    out = out.slice(0, rep.start) + rep.inner + out.slice(rep.end);
  }
  return out;
}
