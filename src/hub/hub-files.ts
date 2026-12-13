import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import type { PersistedSessionSidecar } from './hub-types';

export function unreadableFile(file: string, cause: unknown): Error {
  return new Error(`Pliku „${path.basename(file)}” nie udało się odczytać i nie został nadpisany.`, { cause });
}

export function readSessionSidecar(file: string): PersistedSessionSidecar | undefined {
  if (!fs.existsSync(file)) return undefined;
  try {
    const data = JSON.parse(fs.readFileSync(file, 'utf8')) as PersistedSessionSidecar;
    if (
      !data || typeof data.fileName !== 'string' || typeof data.docRevision !== 'number' ||
      (data.mode !== 'review' && data.mode !== 'draft') ||
      (data.workingSha256 !== undefined && typeof data.workingSha256 !== 'string') ||
      (data.confirmedAuthorAliases !== undefined &&
        (!Array.isArray(data.confirmedAuthorAliases) || !data.confirmedAuthorAliases.every((a) => typeof a === 'string'))) ||
      (data.approvedChangeIds !== undefined &&
        (!Array.isArray(data.approvedChangeIds) || !data.approvedChangeIds.every((a) => typeof a === 'string'))) ||
      (data.decisions !== undefined && !Array.isArray(data.decisions)) ||
      (data.log !== undefined && !Array.isArray(data.log))
    ) {
      throw new TypeError('Invalid session sidecar');
    }
    return data;
  } catch (error) {
    throw unreadableFile(file, error);
  }
}

/**
 * Atomic file write: write to temp file in same directory -> fsync -> renameSync.
 * Prevents truncated or half-written files on crash/power loss (PRD review pkt 10b).
 */
export function writeFileAtomicSync(targetPath: string, data: Uint8Array | string): void {
  const tmpPath = `${targetPath}.tmp.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2, 6)}`;
  const fd = fs.openSync(tmpPath, 'w', 0o600);
  let closed = false;
  try {
    if (typeof data === 'string') {
      fs.writeSync(fd, data, 0, 'utf8');
    } else {
      fs.writeSync(fd, data, 0, data.byteLength, 0);
    }
    fs.fsyncSync(fd);
    fs.closeSync(fd);
    closed = true;
    fs.renameSync(tmpPath, targetPath);
  } catch (err) {
    if (!closed) {
      try {
        fs.closeSync(fd);
      } catch {
        // Ignore close failure
      }
    }
    try {
      fs.unlinkSync(tmpPath);
    } catch {
      // Ignore cleanup failure
    }
    throw err;
  }
}

/**
 * Deterministic SHA-256 of the clean `.docx` package contents (sorted entry paths + uncompressed
 * bytes, ignoring volatile ZIP entry mtimes and `docProps/core.xml` `dcterms:modified`).
 */
export async function hashCleanDocxPackage(docxBytes: Uint8Array | Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(docxBytes);
  const hash = crypto.createHash('sha256');
  const names = Object.keys(zip.files)
    .filter((n) => !zip.files[n].dir)
    .sort();
  for (const name of names) {
    let bytes = await zip.file(name)!.async('nodebuffer');
    if (name === 'docProps/core.xml') {
      const normalized = bytes
        .toString('utf8')
        .replace(/<dcterms:modified\b[^>]*>[\s\S]*?<\/dcterms:modified>/g, '<dcterms:modified/>');
      bytes = Buffer.from(normalized, 'utf8');
    }
    hash.update(name, 'utf8');
    hash.update('\0');
    hash.update(String(bytes.byteLength), 'ascii');
    hash.update('\0');
    hash.update(bytes);
    hash.update('\0');
  }
  return hash.digest('hex');
}
