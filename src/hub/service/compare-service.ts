import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import type {
  CompareWorkspaceOptions,
  CompareWorkspaceResult,
  OpenChangesPerSide,
  OpenChangesPolicy,
  RedlineFileSummary,
  RedlinePreviewData,
} from '../../core/types';
import { parseDocxBuffer } from '../../core/ooxml-engine';
import { editorAdapter } from '../../core/editor-adapter';
import { withParaIds } from '../../core/para-ids';
// R6b: the compare engine (Docxodus, compare-versions) is reached only through the lazy worker in compare-runner;
// this module must never import it statically.
import { COMPARE_WORKER_SHUTDOWN_MESSAGE, runCompareInWorker } from '../compare-runner';
import { assertWellFormedDocxXml } from '../docx-validation';
import { paraIdsByAnchor } from '../editor-sync';
import { derivedArtifactEnding } from '../file-names';
import { ExportLinkGoneError, RedlinePreviewNotFoundError } from '../hub-errors';
import { unreadableFile, writeFileAtomicSync } from '../hub-files';
import type { HubHost } from './hub-host';

/**
 * PR10: R6 / R6b workspace version comparison and redline files, extracted from `LexDocxHubService`.
 * Owns the redline download registry (compareId -> generated `.redline.docx`); everything else it needs
 * (sandbox, author, closed flag) is read through the hub host on every call.
 */
export class CompareService {
  /** R6b: generated redline files registered for download by compareId. */
  private redlineDownloads = new Map<string, { outputPath: string; fileName: string; sha256: string }>();
  private latestCompareByPath = new Map<string, string>();
  private compareSequence = 0;

  constructor(private readonly host: HubHost) {}

  /**
   * R6 (additive): lists `.redline.docx` files in the workspace root for read-only preview.
   * Never includes symlinks and never mixes redlines into `listWorkspaceFiles()`.
   */
  listRedlineFiles(): RedlineFileSummary[] {
    const entries = fs.readdirSync(this.host.realWorkspaceDir, { withFileTypes: true });
    const files: RedlineFileSummary[] = [];
    for (const entry of entries) {
      if (!entry.isFile()) continue;
      const name = entry.name;
      if (!name.toLowerCase().endsWith('.redline.docx')) continue;
      const full = path.join(this.host.realWorkspaceDir, name);
      let stat: fs.Stats;
      try {
        stat = fs.lstatSync(full);
      } catch {
        continue;
      }
      if (stat.isSymbolicLink() || !stat.isFile()) continue;
      files.push({
        fileName: name,
        relativePath: name,
        sizeBytes: stat.size,
        modifiedAt: stat.mtime.toISOString(),
      });
    }
    return files.sort((a, b) => b.modifiedAt.localeCompare(a.modifiedAt) || a.fileName.localeCompare(b.fileName, 'pl'));
  }

  resolveRedlinePreviewPath(relativePath: string): { fullPath: string; fileName: string; stat: fs.Stats } {
    if (!relativePath || typeof relativePath !== 'string' || relativePath.includes('\0')) {
      throw new Error('Wskaż prawidłową nazwę pliku porównania (.redline.docx).');
    }
    if (path.isAbsolute(relativePath)) {
      throw new Error('Odmowa dostępu: ścieżka wykracza poza dozwolony katalog roboczy (sandbox).');
    }
    const candidate = path.resolve(this.host.realWorkspaceDir, relativePath);
    if (!candidate.startsWith(this.host.realWorkspaceDir + path.sep)) {
      throw new Error('Odmowa dostępu: ścieżka wykracza poza dozwolony katalog roboczy (sandbox).');
    }
    const fileName = path.basename(candidate);
    if (!fileName.toLowerCase().endsWith('.redline.docx')) {
      throw new Error('Podgląd porównania obsługuje wyłącznie pliki zakończone na „.redline.docx”.');
    }
    let lstat: fs.Stats;
    try {
      lstat = fs.lstatSync(candidate);
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') {
        throw new RedlinePreviewNotFoundError(`Nie znaleziono pliku porównania w katalogu roboczym: ${fileName}`);
      }
      throw err;
    }
    if (lstat.isSymbolicLink()) {
      throw new Error('Podgląd porównania odrzuca dowiązania symboliczne.');
    }
    if (!lstat.isFile()) {
      throw new Error('Wskazana ścieżka nie jest zwykłym plikiem.');
    }
    const real = fs.realpathSync(candidate);
    if (!real.startsWith(this.host.realWorkspaceDir + path.sep) || path.dirname(real) !== this.host.realWorkspaceDir) {
      throw new Error('Odmowa dostępu: ścieżka wykracza poza dozwolony katalog roboczy (sandbox).');
    }
    return { fullPath: real, fileName, stat: lstat };
  }

  /**
   * R6: parses a `.redline.docx` file purely in memory for read-only window preview.
   * Never creates `.asystent.docx` / `.asystent.session.json`, never registers a session, never writes to disk.
   */
  async getRedlinePreview(relativePath: string): Promise<RedlinePreviewData> {
    if (this.host.isClosed()) throw new Error('Hub TropWord jest zamknięty; podgląd porównania jest niedostępny.');
    const { fullPath, fileName, stat } = this.resolveRedlinePreviewPath(relativePath);
    const rawBytes = fs.readFileSync(fullPath);
    try {
      await assertWellFormedDocxXml(rawBytes);
    } catch (error) {
      throw unreadableFile(fullPath, error);
    }
    const bytesWithIds = await withParaIds(new Uint8Array(rawBytes));
    const model = await parseDocxBuffer(Buffer.from(bytesWithIds), {
      docId: `redline_preview:${fileName}`,
      fileName,
      originalPath: fullPath,
      workingPath: fullPath,
      sessionPath: '',
      mode: 'review',
    });
    const snapshot = await editorAdapter.getStructuredSnapshot(model, this.host.defaultAuthor);
    const paraIds = await paraIdsByAnchor(bytesWithIds);
    const versionStamp = `${Math.trunc(stat.mtimeMs)}-${stat.size}`;
    return {
      fileName,
      relativePath: fileName,
      sizeBytes: stat.size,
      modifiedAt: stat.mtime.toISOString(),
      downloadUrl: `/api/workspace/download/${encodeURIComponent(fileName)}`,
      bytesUrl: `/api/redlines/bytes?file=${encodeURIComponent(fileName)}&v=${encodeURIComponent(versionStamp)}`,
      trackedChanges: snapshot.trackedChanges,
      comments: snapshot.comments,
      paraIds,
    };
  }

  /**
   * R6: returns in-memory `.redline.docx` bytes enriched with `w14:paraId` for read-only Folio viewing.
   * Never writes to disk.
   */
  async getRedlinePreviewBytes(relativePath: string): Promise<{ fileName: string; bytes: Uint8Array }> {
    if (this.host.isClosed()) throw new Error('Hub TropWord jest zamknięty; podgląd porównania jest niedostępny.');
    const { fullPath, fileName } = this.resolveRedlinePreviewPath(relativePath);
    const rawBytes = fs.readFileSync(fullPath);
    try {
      await assertWellFormedDocxXml(rawBytes);
    } catch (error) {
      throw unreadableFile(fullPath, error);
    }
    const bytes = await withParaIds(new Uint8Array(rawBytes));
    return { fileName, bytes };
  }


  /**
   * R6b: compares two original `.docx` files in the workspace via `src/core/compare-versions.ts`
   * (run inside a lazy worker thread so Docxodus loads on the first compare only and never blocks
   * the hub's event loop) and saves `<stem of right>.redline.docx` next to the originals.
   */
  async compareWorkspaceDocuments(input: CompareWorkspaceOptions): Promise<CompareWorkspaceResult> {
    if (this.host.isClosed()) {
      return {
        ok: false,
        code: 'compare_engine_failed',
        reason: COMPARE_WORKER_SHUTDOWN_MESSAGE,
      };
    }
    if (!this.host.authorConfigured) {
      return {
        ok: false,
        code: 'invalid_author',
        reason: 'Brak skonfigurowanego nazwiska prawnika w Hubie. Uruchom Hub z nazwiskiem prawnika (--author).',
      };
    }

    const leftRaw = typeof input?.left === 'string' ? input.left.trim() : '';
    const rightRaw = typeof input?.right === 'string' ? input.right.trim() : '';
    if (!leftRaw || !rightRaw) {
      return {
        ok: false,
        code: 'invalid_selection',
        reason: 'Wybierz dwa dokumenty .docx do porównania (Wersję A i Wersję B).',
      };
    }

    const validPolicies = new Set<OpenChangesPolicy>(['refuse', 'accept', 'reject', 'preserve']);
    let openChanges: OpenChangesPolicy | OpenChangesPerSide | undefined;
    if (input.openChanges !== undefined) {
      if (typeof input.openChanges === 'string') {
        if (!validPolicies.has(input.openChanges)) {
          return {
            ok: false,
            code: 'invalid_selection',
            reason: 'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.',
          };
        }
        openChanges = input.openChanges;
      } else if (typeof input.openChanges === 'object' && input.openChanges !== null && !Array.isArray(input.openChanges)) {
        const { left: leftPol, right: rightPol } = input.openChanges;
        if (
          (leftPol !== undefined && (typeof leftPol !== 'string' || !validPolicies.has(leftPol))) ||
          (rightPol !== undefined && (typeof rightPol !== 'string' || !validPolicies.has(rightPol)))
        ) {
          return {
            ok: false,
            code: 'invalid_selection',
            reason: 'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.',
          };
        }
        openChanges = { ...(leftPol ? { left: leftPol } : {}), ...(rightPol ? { right: rightPol } : {}) };
      } else {
        return {
          ok: false,
          code: 'invalid_selection',
          reason: 'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.',
        };
      }
    }

    const resolveOriginalSide = (
      rawPath: string,
      sideLabel: 'Wersja A' | 'Wersja B',
    ): { ok: true; realPath: string; fileName: string; stat: fs.BigIntStats } | Extract<CompareWorkspaceResult, { ok: false }> => {
      let realPath: string;
      try {
        realPath = this.host.resolveSandboxPath(rawPath, false);
        // R6b-B NB2: realpathSync.native resolves canonical case and NFC/NFD normalization on case-insensitive filesystems.
        realPath = fs.realpathSync.native(realPath);
      } catch (err) {
        return {
          ok: false,
          code: 'file_not_found',
          reason: err instanceof Error ? err.message : `Nie znaleziono pliku ${sideLabel}.`,
        };
      }
      const fileName = path.basename(realPath);
      if (!fileName.toLowerCase().endsWith('.docx')) {
        return {
          ok: false,
          code: 'invalid_selection',
          reason: `${sideLabel} („${fileName}”) nie jest plikiem .docx. Można porównywać wyłącznie pliki .docx.`,
        };
      }
      const derived = derivedArtifactEnding(fileName);
      // QA R4 F4: what the lawyer sent (`.final.docx`, `.klient.docx`) may be Wersja A (procedure, variant C); it is only read.
      const sentVersion = sideLabel === 'Wersja A' && derived && /^\.(?:final|klient)\.docx$/i.test(derived.actual);
      if (derived && !sentVersion) {
        return {
          ok: false,
          code: 'derived_file',
          reason: `${sideLabel} („${fileName}”) kończy się na „${derived.actual}” (${derived.role}). Do porównania wybierz wyłącznie oryginalny plik .docx.`,
        };
      }
      const stat = fs.statSync(realPath, { bigint: true });
      if (!stat.isFile()) {
        return {
          ok: false,
          code: 'file_not_found',
          reason: `${sideLabel} („${fileName}”) nie jest zwykłym plikiem w katalogu roboczym.`,
        };
      }
      return { ok: true, realPath, fileName, stat };
    };

    const leftResolved = resolveOriginalSide(leftRaw, 'Wersja A');
    if (!leftResolved.ok) return leftResolved;
    const rightResolved = resolveOriginalSide(rightRaw, 'Wersja B');
    if (!rightResolved.ok) return rightResolved;

    const sameInode =
      leftResolved.stat.dev === rightResolved.stat.dev &&
      leftResolved.stat.ino === rightResolved.stat.ino;
    if (leftResolved.realPath === rightResolved.realPath || sameInode) {
      return {
        ok: false,
        code: 'same_file',
        reason: `Wersja A i Wersja B wskazują ten sam plik („${leftResolved.fileName}”). Wybierz dwie różne wersje dokumentu.`,
      };
    }

    const overwrite = input.overwrite === true;
    const outputPath = this.host.resolveDerivedOutputPath(rightResolved.realPath, '.redline.docx');
    const outputFileName = path.basename(outputPath);
    const preTarget = this.host.checkDerivedOutputTarget(outputPath);
    if (preTarget.refusal) {
      return {
        ok: false,
        code: 'unsafe_output_path',
        outputFileName,
        reason: preTarget.refusal,
      };
    }

    if (!overwrite && preTarget.exists) {
      return {
        ok: false,
        code: 'output_exists',
        outputFileName,
        reason: `Plik „${outputFileName}” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowe porównanie.`,
      };
    }

    let leftBytes: Uint8Array;
    let rightBytes: Uint8Array;
    try {
      leftBytes = new Uint8Array(fs.readFileSync(leftResolved.realPath));
    } catch {
      return {
        ok: false,
        code: 'invalid_input',
        reason: `Nie udało się odczytać pliku Wersji A („${leftResolved.fileName}”).`,
      };
    }
    try {
      rightBytes = new Uint8Array(fs.readFileSync(rightResolved.realPath));
    } catch {
      return {
        ok: false,
        code: 'invalid_input',
        reason: `Nie udało się odczytać pliku Wersji B („${rightResolved.fileName}”).`,
      };
    }

    const coreResult = await runCompareInWorker(leftBytes, rightBytes, {
      author: this.host.defaultAuthor,
      openChanges,
    });

    if (this.host.isClosed()) {
      return {
        ok: false,
        code: 'compare_engine_failed',
        reason: COMPARE_WORKER_SHUTDOWN_MESSAGE,
      };
    }

    if (!coreResult.ok) {
      return coreResult;
    }

    // Re-check lstat (symlink / non-regular) and collision synchronously right before atomic write.
    const writeTarget = this.host.checkDerivedOutputTarget(outputPath);
    if (writeTarget.refusal) {
      return {
        ok: false,
        code: 'unsafe_output_path',
        outputFileName,
        reason: writeTarget.refusal,
      };
    }
    if (!overwrite && writeTarget.exists) {
      return {
        ok: false,
        code: 'output_exists',
        outputFileName,
        reason: `Plik „${outputFileName}” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowe porównanie.`,
      };
    }

    writeFileAtomicSync(outputPath, coreResult.bytes);

    const compareId = this.registerRedline(outputPath, outputFileName, coreResult.bytes);

    return {
      ok: true,
      leftFileName: leftResolved.fileName,
      rightFileName: rightResolved.fileName,
      outputFileName,
      outputPath,
      sizeBytes: coreResult.bytes.byteLength,
      downloadUrl: `/api/compare/${encodeURIComponent(compareId)}/download`,
      compareId,
      report: coreResult.report,
    };
  }

  /**
   * R6b: resolves a generated `.redline.docx` download by compareId.
   * Throws ExportLinkGoneError (410) when replaced by a newer compare, or Error (404) when missing.
   */
  compareFileFor(compareId: string): { outputPath: string; fileName: string } {
    const entry = this.redlineDownloads.get(compareId);
    if (!entry) {
      throw new Error('Nie znaleziono pliku porównania. Uruchom porównanie ponownie.');
    }
    if (!fs.existsSync(entry.outputPath)) {
      throw new Error(`Plik porównania „${entry.fileName}” nie istnieje już w katalogu roboczym. Uruchom porównanie ponownie.`);
    }
    const outputPath = this.host.resolveSandboxPath(entry.outputPath, false);
    const gone = 'Ten plik porównania został zastąpiony nowszym; uruchom porównanie ponownie lub użyj nowego linku pobierania.';
    if (this.latestCompareByPath.get(outputPath) !== compareId || this.host.sha256File(outputPath) !== entry.sha256) {
      throw new ExportLinkGoneError(gone);
    }
    return { outputPath, fileName: entry.fileName };
  }


  /**
   * R6b / R-WC3: registers a `.redline.docx` just written at `outputPath` for download and returns its compareId
   * (newest compare of a path wins; the registry keeps at most 64 entries).
   */
  registerRedline(outputPath: string, outputFileName: string, bytes: Uint8Array): string {
    const fileSha = crypto.createHash('sha256').update(bytes).digest('hex');
    this.compareSequence += 1;
    const compareId = `${fileSha.slice(0, 24)}-${this.compareSequence}`;
    while (this.redlineDownloads.size >= 64) {
      const oldestKey = this.redlineDownloads.keys().next().value;
      if (oldestKey === undefined) break;
      this.redlineDownloads.delete(oldestKey);
    }
    this.redlineDownloads.set(compareId, { outputPath, fileName: outputFileName, sha256: fileSha });
    this.latestCompareByPath.set(outputPath, compareId);
    return compareId;
  }
}
