/**
 * Per-bytes read-only DOCX package cache backed by `@stll/docx-core/zip` (`ZipArchive`: synchronous central-directory
 * parse + native zlib lazy inflate with CRC-32) with automatic fallback to JSZip for any archive `ZipArchive` declines.
 *
 * Safety:
 * - Cache key is the input `ArrayBuffer` (or full-buffer `Uint8Array`'s backing `ArrayBuffer`, NEVER a pooled Buffer's
 *   shared backing `ArrayBuffer`) stored in a `WeakMap`, so dropped packages are GC'd automatically.
 * - Rejections (both package open and per-entry reads) are evicted from the cache so errors are never cached.
 * - Read-only: all returned `Uint8Array` buffers are shared across callers on the same package and MUST NOT be mutated.
 * - Writing paths continue to use JSZip so saved `.docx` bytes remain byte-for-byte identical.
 */
import JSZip from 'jszip';
import { ZipArchive } from '@stll/docx-core/zip';
import { decodeXmlBytes } from './xml-text';

export type ZipBytesInput = Uint8Array | ArrayBuffer | Buffer;

export interface ReadOnlyZip {
  /** File entry names (directories excluded) in archive order. */
  paths(): readonly string[];
  /** Whether a file entry named `name` exists (directories return false). */
  has(name: string): boolean;
  /** Inflated raw bytes of `name`, or undefined if absent. Cached per package; do not mutate. */
  bytes(name: string): Promise<Uint8Array | undefined>;
  /** UTF-8 decoded text of `name` (matches JSZip `.async('string')`), or undefined if absent. Cached per package. */
  text(name: string): Promise<string | undefined>;
  /** XML text of `name` decoded via `decodeXmlBytes(raw, false)`, or undefined if absent. Cached per package. */
  xmlText(name: string): Promise<string | undefined>;
  /** Per-package memoized derived computation (evicted on rejection). */
  memo<T>(key: string, compute: () => Promise<T>): Promise<T>;
}

const utf8Decoder = new TextDecoder('utf-8');

function memoPromise<K, T>(map: Map<K, Promise<T>>, key: K, compute: () => Promise<T>): Promise<T> {
  const hit = map.get(key);
  if (hit) return hit;
  const promise = compute();
  map.set(key, promise);
  promise.catch(() => {
    if (map.get(key) === promise) map.delete(key);
  });
  return promise;
}

function wrapZipArchive(archive: ZipArchive, view: Uint8Array): ReadOnlyZip {
  const pathList = Object.freeze(archive.paths());
  // ZipArchive checks CRC-32 when it inflates an entry; JSZip (which every caller used before) does not. A package
  // with a wrong CRC on one entry must read exactly as before (review of perf-1), so a failed entry read falls back
  // to JSZip for that entry instead of failing the whole operation.
  let lenient: Promise<JSZip> | undefined;
  const leniently = async (name: string): Promise<Uint8Array | undefined> => {
    lenient ??= JSZip.loadAsync(view);
    const file = (await lenient).file(name);
    return file && !file.dir ? file.async('uint8array') : undefined;
  };
  const bytesCache = new Map<string, Promise<Uint8Array | undefined>>();
  const textCache = new Map<string, Promise<string | undefined>>();
  const xmlCache = new Map<string, Promise<string | undefined>>();
  const derivedCache = new Map<string, Promise<unknown>>();

  const bytes = (name: string): Promise<Uint8Array | undefined> => {
    if (!archive.has(name)) return Promise.resolve(undefined);
    return memoPromise(bytesCache, name, async () => {
      const entry = archive.entry(name);
      if (!entry) return undefined;
      try {
        return await entry.bytes();
      } catch {
        return leniently(name);
      }
    });
  };

  const text = (name: string): Promise<string | undefined> => {
    if (!archive.has(name)) return Promise.resolve(undefined);
    return memoPromise(textCache, name, async () => {
      const raw = await bytes(name);
      return raw ? utf8Decoder.decode(raw) : undefined;
    });
  };

  const xmlText = (name: string): Promise<string | undefined> => {
    if (!archive.has(name)) return Promise.resolve(undefined);
    return memoPromise(xmlCache, name, async () => {
      const raw = await bytes(name);
      return raw ? decodeXmlBytes(raw, false) : undefined;
    });
  };

  return {
    paths: () => pathList,
    has: (name: string) => archive.has(name),
    bytes,
    text,
    xmlText,
    memo: <T>(key: string, compute: () => Promise<T>) => memoPromise(derivedCache, key, compute) as Promise<T>,
  };
}

function wrapJSZip(zip: JSZip): ReadOnlyZip {
  const fileNames: string[] = [];
  for (const entry of Object.values(zip.files)) {
    if (!entry.dir) fileNames.push(entry.name);
  }
  const pathList = Object.freeze(fileNames);
  const bytesCache = new Map<string, Promise<Uint8Array | undefined>>();
  const textCache = new Map<string, Promise<string | undefined>>();
  const xmlCache = new Map<string, Promise<string | undefined>>();
  const derivedCache = new Map<string, Promise<unknown>>();

  const fileEntry = (name: string) => {
    const entry = zip.file(name);
    return entry && !entry.dir ? entry : undefined;
  };

  const bytes = (name: string): Promise<Uint8Array | undefined> => {
    const entry = fileEntry(name);
    if (!entry) return Promise.resolve(undefined);
    return memoPromise(bytesCache, name, () => entry.async('uint8array'));
  };

  const text = (name: string): Promise<string | undefined> => {
    const entry = fileEntry(name);
    if (!entry) return Promise.resolve(undefined);
    return memoPromise(textCache, name, async () => {
      const raw = await bytes(name);
      return raw ? utf8Decoder.decode(raw) : undefined;
    });
  };

  const xmlText = (name: string): Promise<string | undefined> => {
    const entry = fileEntry(name);
    if (!entry) return Promise.resolve(undefined);
    return memoPromise(xmlCache, name, async () => {
      const raw = await bytes(name);
      return raw ? decodeXmlBytes(raw, false) : undefined;
    });
  };

  return {
    paths: () => pathList,
    has: (name: string) => Boolean(fileEntry(name)),
    bytes,
    text,
    xmlText,
    memo: <T>(key: string, compute: () => Promise<T>) => memoPromise(derivedCache, key, compute) as Promise<T>,
  };
}

interface CacheEntry {
  byteLength: number;
  pkg: Promise<ReadOnlyZip>;
}

const packageCache = new WeakMap<object, CacheEntry>();

function cacheKeyOf(input: ZipBytesInput): { key: object; view: Uint8Array } {
  if (input instanceof ArrayBuffer) {
    return { key: input, view: new Uint8Array(input) };
  }
  // Only share on the backing ArrayBuffer when this view spans the entire buffer (excludes Node's pooled Buffers).
  const key = input.byteOffset === 0 && input.byteLength === input.buffer.byteLength ? input.buffer : input;
  return { key, view: input };
}

/**
 * Returns a cached read-only view of the DOCX ZIP archive at `input`.
 * Uses `ZipArchive` (lazy native zlib inflate + CRC-32), falling back to JSZip if `ZipArchive` rejects the directory.
 */
export function readZipPackage(input: ZipBytesInput): Promise<ReadOnlyZip> {
  const { key, view } = cacheKeyOf(input);
  const hit = packageCache.get(key);
  if (hit && hit.byteLength === view.byteLength) {
    return hit.pkg;
  }
  const pkg = ZipArchive.read(view)
    .then((archive) => wrapZipArchive(archive, view))
    .catch(() => JSZip.loadAsync(view).then(wrapJSZip));
  const entry: CacheEntry = { byteLength: view.byteLength, pkg };
  packageCache.set(key, entry);
  pkg.catch(() => {
    if (packageCache.get(key) === entry) packageCache.delete(key);
  });
  return pkg;
}

export function isReadOnlyZip(zip: JSZip | ReadOnlyZip): zip is ReadOnlyZip {
  return typeof (zip as ReadOnlyZip).memo === 'function' && typeof (zip as ReadOnlyZip).paths === 'function';
}

/** Adapts either a `ReadOnlyZip` (returned as-is) or a `JSZip` (wrapped fresh, never cached across mutations). */
export function asReadOnlyZip(zip: JSZip | ReadOnlyZip): ReadOnlyZip {
  return isReadOnlyZip(zip) ? zip : wrapJSZip(zip);
}
