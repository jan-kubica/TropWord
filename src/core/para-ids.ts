import JSZip from 'jszip';
import { declaredAsUtf8 } from './xml-text';
import { readZipPackage } from './zip-cache';

/**
 * R2d: every paragraph of word/document.xml gets a unique `w14:paraId` once, when the folio engine opens the
 * document, before any operation. Anchors (`p_NNN`, `tbl_…`) are then paired with folio's paragraphs by that id,
 * not by order or text. A paragraph without paraId, or with a paraId an earlier paragraph already has, gets the next
 * free id from a fixed counter, so the same bytes always get the same ids. The ids are part of the working copy.
 */
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const paragraphOpen = /<w:p(?=[\s>/])[^>]*>/g;

/** R2f: the prefixes a part binds to the given namespace URIs (a paraId is found by its namespace, not by `w14:`). */
function prefixesFor(xml: string, uris: readonly string[]): Set<string> {
  const prefixes = new Set<string>();
  for (const match of xml.matchAll(/\sxmlns:([\w.-]+)\s*=\s*["']([^"']*)["']/g)) if (uris.includes(match[2])) prefixes.add(match[1]);
  return prefixes;
}

let lastPrefixes: { xml: string; prefixes: Set<string> } | undefined;

/**
 * R2g: the prefixes a part binds to the w14 namespace URI (`w14` only when it is bound to it). Every reader of
 * `paraId` / `textId` goes through this, so an attribute of the same local name in another namespace is never read.
 */
export function w14Prefixes(xml: string): Set<string> {
  if (lastPrefixes?.xml === xml) return lastPrefixes.prefixes;
  const prefixes = prefixesFor(xml, [W14]);
  lastPrefixes = { xml, prefixes };
  return prefixes;
}

/** The w14 paraId (upper case) of an open tag, given the part's w14 prefixes. */
export function w14ParaIdOf(tag: string, prefixes: ReadonlySet<string>): string | undefined {
  return paraIdIn(tag, prefixes)?.id;
}

/** The XML without w14 paraId / textId attributes (by the part's w14 prefixes). */
export function withoutW14Ids(xml: string, prefixes: ReadonlySet<string>): string {
  return xml.replace(/\s([\w.-]+):(?:paraId|textId)\s*=\s*(?:"[^"]*"|'[^']*')/g, (whole, prefix: string) => (prefixes.has(prefix) ? '' : whole));
}

/** The paraId attribute of an open tag in one of the prefixes, with the attribute text. */
function paraIdIn(tag: string, prefixes: ReadonlySet<string>): { id: string; attribute: string } | undefined {
  for (const match of tag.matchAll(/\s([\w.-]+):paraId\s*=\s*["']([0-9A-Fa-f]+)["']/g)) {
    if (prefixes.has(match[1])) return { id: match[2].toUpperCase(), attribute: match[0] };
  }
  return undefined;
}

export function assignParaIds(xml: string, reserved: ReadonlySet<string> = new Set()): string {
  // R2e: ids used anywhere else in the package (comments, commentsExtended, headers, footers, notes) are taken too.
  const used = new Set<string>(reserved);
  const prefixes = prefixesFor(xml, [W14]);
  prefixes.add('w14');
  for (const tag of xml.match(paragraphOpen) ?? []) {
    const id = paraIdIn(tag, prefixes)?.id;
    if (id) used.add(id);
  }
  let counter = 0x10000000;
  const nextId = () => {
    let id: string;
    do {
      counter += 1;
      id = counter.toString(16).toUpperCase().padStart(8, '0');
    } while (used.has(id));
    used.add(id);
    return id;
  };
  const seen = new Set<string>();
  let changed = false;
  let out = xml.replace(paragraphOpen, (tag) => {
    const found = paraIdIn(tag, prefixes);
    if (found && !seen.has(found.id)) {
      seen.add(found.id);
      return tag;
    }
    changed = true;
    const fresh = nextId();
    seen.add(fresh);
    const bare = found ? tag.replace(found.attribute, '') : tag;
    return `<w:p w14:paraId="${fresh}"${bare.slice('<w:p'.length)}`;
  });
  if (!changed) return xml;
  out = out.replace(/<w:document\b[^>]*>/, (root) => {
    let next = root;
    if (!/\sxmlns:w14\s*=/.test(next)) next = next.replace(/>$/, ` xmlns:w14="${W14}">`);
    if (!/\sxmlns:mc\s*=/.test(next)) next = next.replace(/>$/, ` xmlns:mc="${MC}">`);
    const ignorable = /\smc:Ignorable\s*=\s*"([^"]*)"/.exec(next);
    if (!ignorable) next = next.replace(/>$/, ' mc:Ignorable="w14">');
    else if (!ignorable[1].split(/\s+/).includes('w14')) next = next.replace(ignorable[0], ` mc:Ignorable="${`${ignorable[1]} w14`.trim()}"`);
    return next;
  });
  return out;
}

/** The package with paraIds assigned in word/document.xml; the same bytes when every paragraph already has one. */
export async function withParaIds(bytes: Uint8Array): Promise<Uint8Array> {
  const pkg = await readZipPackage(bytes);
  const xml = await pkg.xmlText('word/document.xml');
  if (xml === undefined) return bytes;
  const reserved = new Set<string>();
  for (const name of pkg.paths()) {
    if (name === 'word/document.xml' || !/\.xml$/i.test(name)) continue;
    const text = await pkg.xmlText(name);
    if (text === undefined) continue;
    const bound = prefixesFor(text, [W14, W15]);
    for (const match of text.matchAll(/\s([\w.-]+):paraId\s*=\s*["']([0-9A-Fa-f]+)["']/g)) {
      if (bound.has(match[1])) reserved.add(match[2].toUpperCase());
    }
  }
  const next = assignParaIds(xml, reserved);
  if (next === xml) return bytes;
  // R3g: the entry keeps its own date and no folder entry is added (JSZip dates both with the current time), so the
  // result depends on the input only: the hub serves the same revision with the same bytes at any time.
  const zip = await JSZip.loadAsync(bytes);
  const entry = zip.file('word/document.xml');
  if (!entry) return bytes;
  zip.file('word/document.xml', declaredAsUtf8(next), { date: entry.date, createFolders: false });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** The w14:paraId of the paragraph whose open tag starts at `start`. */
export function paraIdAt(xml: string, start: number, prefixes?: ReadonlySet<string>): string | undefined {
  const open = /^<w:p(?=[\s>/])[^>]*>/.exec(xml.slice(start, start + 400))?.[0];
  // R2g: only a prefix bound to the w14 namespace URI. R5b: a caller reading many paragraphs of one part passes the
  // part's prefixes once (w14Prefixes compares the whole part with the one it read last).
  return open ? paraIdIn(open, prefixes ?? w14Prefixes(xml))?.id : undefined;
}
