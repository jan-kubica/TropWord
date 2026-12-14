/**
 * PR 6: one decode per package for the window's save guards (story-guard.ts, dirty-paragraphs.ts).
 *
 * Every save compares the outgoing package with the bytes the hub holds for the window (`savedBytes`); after an applied
 * save the outgoing `ArrayBuffer` becomes `savedBytes`, so the next save would unzip and decode it again. Here a package
 * is decoded once per `ArrayBuffer` object and its parts, comment sources and paragraph signatures are kept with it.
 *
 * Safety:
 * - the key is the `ArrayBuffer` object itself (a WeakMap: a buffer the window drops is collected with its entry);
 *   two buffers with the same bytes are decoded independently;
 * - the buffer is never mutated or transferred; on every lookup its length and a fingerprint of its bytes (taken when
 *   it was first decoded) are checked, so a buffer changed in place (or detached) is decoded again, never served stale;
 * - a rejected decode (and a rejected part read) is removed from the cache, so a transient error is never kept;
 * - values handed out are shared between callers: they must be read, never changed.
 * Browser-safe (JSZip only).
 */
import JSZip from 'jszip';
import type { CommentSources } from '../core/comment-protection';
import { w14ParaIdOf, w14Prefixes, withoutW14Ids } from '../core/para-ids';
import { indexXmlElements, type XmlElementSpan } from '../core/xml-spans';

/** A decoded package and what the guards read from it, each computed at most once. */
export interface CachedDocxPackage {
  readonly zip: JSZip;
  /** The bytes of a part (undefined when the package has no such file). */
  partBytes(name: string): Promise<Uint8Array | undefined>;
  /** The text of a part, UTF-8 without a byte order mark (undefined when the package has no such file). */
  partText(name: string): Promise<string | undefined>;
  /** As readCommentSources (src/core/comment-protection.ts): a missing part reads as ''. */
  commentSources(): Promise<CommentSources>;
  /** The paragraphs of word/document.xml as [name, signature] (dirty-paragraphs.ts); null when they cannot be named. */
  paragraphSignatures(): Promise<Array<[string, string]> | null>;
}

interface Entry {
  length: number;
  fingerprint: number;
  pkg: Promise<CachedDocxPackage>;
}

const cache = new WeakMap<ArrayBuffer, Entry>();

/** Counts the decodes (JSZip.loadAsync) done by this module; for tests. */
export const decodeStats = { loads: 0 };

export const decodeUtf8 = (bytes: Uint8Array): string => new TextDecoder('utf-8').decode(bytes).replace(/^﻿/, '');

/** FNV-1a over all bytes: not a key, only a check that the buffer did not change in place since it was decoded. */
function fingerprintOf(buffer: ArrayBuffer): number {
  const bytes = new Uint8Array(buffer);
  let hash = 0x811c9dc5;
  for (let i = 0; i < bytes.length; i++) hash = Math.imul(hash ^ bytes[i], 0x01000193);
  return hash >>> 0;
}

/** Keeps a promise in `map` under `key` until it rejects (a rejection is removed, never cached). */
function memo<K, T>(map: Map<K, Promise<T>>, key: K, compute: () => Promise<T>): Promise<T> {
  const hit = map.get(key);
  if (hit) return hit;
  const promise = compute();
  map.set(key, promise);
  promise.catch(() => {
    if (map.get(key) === promise) map.delete(key);
  });
  return promise;
}

const VOLATILE = /\s(?:w:rsid\w*|w:id|w:date|w16du:dateUtc)\s*=\s*(?:"[^"]*"|'[^']*')/g;

/**
 * R3c item 4 / R3d (moved here from dirty-paragraphs.ts): the paragraphs of a body as [name, signature]. A paragraph is
 * named by its w14:paraId (one without by the closest earlier one); its signature is its XML without attributes a
 * serializer may rewrite on its own. A nesting-aware scan: a paragraph that holds a text box keeps everything up to its
 * own end tag. null when a paragraph cannot be named.
 */
export function paragraphSignaturesOfXml(xml: string): Array<[string, string]> | null {
  const paragraphs: XmlElementSpan[] = [];
  const walk = (elements: readonly XmlElementSpan[]) => {
    for (const element of elements) {
      if (element.name === 'w:p') paragraphs.push(element);
      walk(element.children);
    }
  };
  walk(indexXmlElements(xml));
  const prefixes = w14Prefixes(xml); // paraId / textId by the w14 namespace, whatever the prefix and quotes
  const out: Array<[string, string]> = [];
  let last = '';
  for (const paragraph of paragraphs) {
    const open = xml.slice(paragraph.start, paragraph.openEnd);
    const id = w14ParaIdOf(open, prefixes);
    const name = id ?? last;
    if (!name) return null;
    if (id) last = id;
    out.push([name, withoutW14Ids(xml.slice(paragraph.start, paragraph.end).replace(VOLATILE, ''), prefixes)]);
  }
  return out;
}

function wrap(zip: JSZip): CachedDocxPackage {
  const bytes = new Map<string, Promise<Uint8Array | undefined>>();
  const texts = new Map<string, Promise<string | undefined>>();
  const derived = new Map<string, Promise<unknown>>();
  const partBytes = (name: string) => memo(bytes, name, async () => zip.file(name)?.async('uint8array'));
  const partText = (name: string) => memo(texts, name, async () => {
    const data = await partBytes(name);
    return data ? decodeUtf8(data) : undefined;
  });
  return {
    zip,
    partBytes,
    partText,
    commentSources: () => memo(derived, 'commentSources', async () => {
      const text = async (name: string) => (await partText(name)) ?? '';
      const [comments, extended, document] = await Promise.all([text('word/comments.xml'), text('word/commentsExtended.xml'), text('word/document.xml')]);
      return { comments, extended, document };
    }) as Promise<CommentSources>,
    paragraphSignatures: () => memo(derived, 'paragraphSignatures', async () => {
      // The body must be a file of the package; an empty or missing one is "cannot compute" (as before).
      const xml = await partText('word/document.xml');
      return xml === undefined ? null : paragraphSignaturesOfXml(xml);
    }) as Promise<Array<[string, string]> | null>,
  };
}

/** The decoded package of `buffer`, decoded at most once per ArrayBuffer object (see the header). Rejects as JSZip.loadAsync. */
export function docxPackage(buffer: ArrayBuffer): Promise<CachedDocxPackage> {
  let length: number;
  let fingerprint: number;
  try {
    length = buffer.byteLength;
    fingerprint = fingerprintOf(buffer);
  } catch (error) {
    return Promise.reject(error); // e.g. a detached buffer: a rejection, as JSZip.loadAsync would give
  }
  const hit = cache.get(buffer);
  if (hit && hit.length === length && hit.fingerprint === fingerprint) return hit.pkg;
  decodeStats.loads += 1;
  const pkg = JSZip.loadAsync(buffer).then(wrap);
  const entry: Entry = { length, fingerprint, pkg };
  cache.set(buffer, entry);
  pkg.catch(() => {
    if (cache.get(buffer) === entry) cache.delete(buffer);
  });
  return pkg;
}
