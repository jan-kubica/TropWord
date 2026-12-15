import crypto from 'node:crypto';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { paragraphContainerViolations } from '../core/ooxml-structure';
import { equalBytes } from '../core/bytes';
import { decodeXmlBytes } from '../core/xml-text';
import { readZipPackage } from '../core/zip-cache';

const MAX_ZIP_ENTRIES = 2000;
const MAX_XML_ENTRY_UNCOMPRESSED_BYTES = 25 * 1024 * 1024; // 25 MB per XML/rels part
const MAX_ANY_ENTRY_UNCOMPRESSED_BYTES = 50 * 1024 * 1024; // 50 MB per binary/media part
const MAX_TOTAL_UNCOMPRESSED_BYTES = 80 * 1024 * 1024; // 80 MB total archive

/**
 * QA R3 P1: defends against ZIP bombs (e.g. a 160 KB .docx expanding to 150 MB of XML spaces and spiking RSS >1.2 GB).
 * Checks declared central-directory uncompressed sizes first (zero allocation), then verifies actual inflated bytes via
 * streaming (aborting immediately if a spoofed header exceeds limits).
 */
export async function assertSafeDocxZipSize(buffer: Uint8Array): Promise<void> {
  const zip = await JSZip.loadAsync(buffer);
  const entries = Object.values(zip.files).filter((e) => !e.dir);
  if (entries.length > MAX_ZIP_ENTRIES) {
    throw new Error(`Plik .docx zawiera zbyt wiele wpisów w archiwum (${entries.length}, limit ${MAX_ZIP_ENTRIES}).`);
  }

  let declaredTotal = 0;
  for (const entry of entries) {
    const isXml = /\.(xml|rels)$/i.test(entry.name);
    const entryLimit = isXml ? MAX_XML_ENTRY_UNCOMPRESSED_BYTES : MAX_ANY_ENTRY_UNCOMPRESSED_BYTES;
    const rawData = (entry as unknown as { _data?: { uncompressedSize?: number } })._data;
    const declared = typeof rawData?.uncompressedSize === 'number' && Number.isFinite(rawData.uncompressedSize) && rawData.uncompressedSize >= 0
      ? rawData.uncompressedSize
      : 0;
    if (declared > entryLimit) {
      throw new Error(`Część ${entry.name} przekracza dozwolony rozmiar po rozpakowaniu (limit ${Math.round(entryLimit / (1024 * 1024))} MB).`);
    }
    declaredTotal += declared;
    if (declaredTotal > MAX_TOTAL_UNCOMPRESSED_BYTES) {
      throw new Error(`Plik .docx przekracza dozwolony łączny rozmiar po rozpakowaniu (limit ${Math.round(MAX_TOTAL_UNCOMPRESSED_BYTES / (1024 * 1024))} MB).`);
    }
  }

  let actualTotal = 0;
  for (const entry of entries) {
    const isXml = /\.(xml|rels)$/i.test(entry.name);
    const entryLimit = isXml ? MAX_XML_ENTRY_UNCOMPRESSED_BYTES : MAX_ANY_ENTRY_UNCOMPRESSED_BYTES;
    await new Promise<void>((resolve, reject) => {
      const stream = entry.nodeStream('nodebuffer');
      let entryBytes = 0;
      let done = false;
      const fail = (err: Error) => {
        if (done) return;
        done = true;
        const destroyable = stream as NodeJS.ReadableStream & { destroy?: () => void };
        if (typeof destroyable.destroy === 'function') destroyable.destroy();
        else stream.pause();
        reject(err);
      };
      stream.on('data', (chunk: Buffer) => {
        entryBytes += chunk.length;
        actualTotal += chunk.length;
        if (entryBytes > entryLimit) {
          fail(new Error(`Część ${entry.name} przekracza dozwolony rozmiar po rozpakowaniu (limit ${Math.round(entryLimit / (1024 * 1024))} MB).`));
        } else if (actualTotal > MAX_TOTAL_UNCOMPRESSED_BYTES) {
          fail(new Error(`Plik .docx przekracza dozwolony łączny rozmiar po rozpakowaniu (limit ${Math.round(MAX_TOTAL_UNCOMPRESSED_BYTES / (1024 * 1024))} MB).`));
        }
      });
      stream.on('error', (err: Error) => fail(err));
      stream.on('end', () => {
        if (!done) {
          done = true;
          resolve();
        }
      });
    });
  }
}

/**
 * P3000: SHA-256 of XML part bytes that already parsed as well-formed. The parse depends on the bytes only, so a part
 * seen before (an unchanged part of the next save, the same window bytes checked again before the rename) is not parsed
 * again. Bounded (oldest dropped first); a hit never skips anything but the syntax parse.
 */
const WELL_FORMED_CACHE_LIMIT = 256;
const wellFormedParts = new Set<string>();
function rememberWellFormed(key: string): void {
  wellFormedParts.add(key);
  if (wellFormedParts.size > WELL_FORMED_CACHE_LIMIT) wellFormedParts.delete(wellFormedParts.values().next().value!);
}

/**
 * Full-package hashes whose XML/rels parts have all passed well-formedness parsing. When a caller re-checks the exact
 * same bytes against themselves (`equalBytes(buffer, baseline)`), no part changed (so no paragraph-container violation
 * can be newly introduced) and syntax was already verified.
 */
const WELL_FORMED_PACKAGES_LIMIT = 64;
const wellFormedPackages = new Set<string>();
function rememberWellFormedPackage(key: string): void {
  wellFormedPackages.add(key);
  if (wellFormedPackages.size > WELL_FORMED_PACKAGES_LIMIT) wellFormedPackages.delete(wellFormedPackages.values().next().value!);
}

export async function assertWellFormedDocxXml(buffer: Uint8Array, baseline?: Uint8Array): Promise<void> {
  const pkgHash = crypto.createHash('sha256').update(buffer).digest('base64');
  if (baseline !== undefined && equalBytes(buffer, baseline) && wellFormedPackages.has(pkgHash)) {
    return;
  }
  const pkg = await readZipPackage(buffer);
  const base = baseline ? await readZipPackage(baseline).catch(() => undefined) : undefined;
  for (const name of pkg.paths()) {
    if (!/\.(xml|rels)$/i.test(name)) continue;
    let raw: Uint8Array;
    let xml: string;
    try {
      raw = (await pkg.bytes(name))!;
      xml = decodeXmlBytes(raw);
      const key = crypto.createHash('sha256').update(raw).digest('base64');
      if (!wellFormedParts.has(key)) {
        new SaxesParser({ xmlns: true }).write(xml).close();
        rememberWellFormed(key);
      }
    } catch (error) {
      throw new Error(`Część ${name} zawiera niepoprawny składniowo XML.`, { cause: error });
    }
    const previousBytes = base ? await base.bytes(name) : undefined;
    if (previousBytes !== undefined && equalBytes(raw, previousBytes)) continue;
    const previousXml = previousBytes ? decodeXmlBytes(previousBytes) : undefined;
    if (previousXml !== undefined && previousXml === xml) continue;
    const violations = paragraphContainerViolations(xml);
    const alreadyPresent = new Map<string, number>();
    for (const item of previousXml ? paragraphContainerViolations(previousXml) : []) {
      alreadyPresent.set(item, (alreadyPresent.get(item) ?? 0) + 1);
    }
    const introduced = violations.filter((item) => {
      const count = alreadyPresent.get(item) ?? 0;
      if (count > 0) {
        alreadyPresent.set(item, count - 1);
        return false;
      }
      return true;
    });
    if (introduced.length) throw new Error(`Część ${name}: ${introduced[0]}`);
  }
  rememberWellFormedPackage(pkgHash);
}
