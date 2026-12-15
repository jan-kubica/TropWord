import type { DocumentBlock } from './types';
import { getNormalizedParagraphText } from './anchor-validator';
import type { StoryAnchor } from './story-anchors';

/**
 * D17: Permanent paragraph identifiers (`pid_<8 uppercase hex>`) derived from `w14:paraId`.
 *
 * Positional anchors (`p_NNN`, `tbl_N.r_R.c_C.p_P`) shift whenever paragraphs are inserted,
 * deleted, split, or merged. Stable paragraph ids follow the paragraph across edits, saves,
 * and reopens. The hub keeps a size-capped per-document ledger in `X.asystent.session.json`
 * so vanished, merged, and reissued ids (such as Folio's low ids `00000001` after reject +
 * reopen + insert) are detected and refused clearly instead of silently landing on another clause.
 */
export const STABLE_PARA_ID_PREFIX = 'pid_';
export const PARAGRAPH_ID_LEDGER_CAP = 2000;

const VALID_STABLE_ID_RE = /^pid_([0-9a-fA-F]{8})$/;
const HEX_1_TO_8_RE = /^[0-9a-fA-F]{1,8}$/;
const BARE_HEX_8_RE = /^[0-9a-fA-F]{8}$/;

export interface RemovedParagraphIdEntry {
  kind: 'removed' | 'merged';
  /** Present when `kind === 'merged'`: `stableId` of the surviving next paragraph that absorbed this one. */
  into?: string;
  /** Document revision at which this `stableId` vanished. */
  rev: number;
}

export interface ParagraphIdLedger {
  /** Monotonically incremented when the working copy is reloaded from an external change (R-WC1) or reset. */
  epoch: number;
  /** Stable ids seen in this epoch (capped to `PARAGRAPH_ID_LEDGER_CAP`). */
  issued: string[];
  /** Stable ids that vanished in this epoch (capped to `PARAGRAPH_ID_LEDGER_CAP`). */
  removed: Record<string, RemovedParagraphIdEntry>;
}

/** Lightweight summary of one body or table-cell paragraph for ledger diffing and resolution. */
export interface ParagraphLedgerEntry {
  anchorId: string;
  stableId: string;
  /** Container scope (`'body'` or `'tbl_N.r_R.c_C'`) so merges only pair adjacent siblings in the same container. */
  container: string;
  /** Normalized visible text (`getNormalizedParagraphText`). */
  text: string;
}

export type StableParaIdInputParse =
  | { kind: 'positional' }
  | { kind: 'valid'; stableId: string; hex: string }
  | { kind: 'malformed'; raw: string; missingPrefix: boolean };

/** Formats a raw `w14:paraId` hex value (1–8 hex digits) as `pid_<8 uppercase hex>`. */
export function formatStableParaId(rawHex: string | undefined): string | undefined {
  if (!rawHex || !HEX_1_TO_8_RE.test(rawHex)) return undefined;
  return `${STABLE_PARA_ID_PREFIX}${rawHex.toUpperCase().padStart(8, '0')}`;
}

/**
 * Classifies an anchor input from an MCP tool:
 * - `pid_<8 hex>` (case-insensitive hex, exact lowercase `pid_` prefix) -> `valid`
 * - bare 8-char hex (missing `pid_` prefix) or anything starting with `pid` (any case) -> `malformed`
 * - everything else (`p_001`, `tbl_0`, `tbl_0.r_0.c_0.p_0`, `header1_p_001`, `""`, etc.) -> `positional`
 */
export function parseStableParaIdInput(raw: string): StableParaIdInputParse {
  const valid = VALID_STABLE_ID_RE.exec(raw);
  if (valid) {
    const hex = valid[1]!.toUpperCase();
    return { kind: 'valid', stableId: `${STABLE_PARA_ID_PREFIX}${hex}`, hex };
  }
  const trimmed = raw.trim();
  if (BARE_HEX_8_RE.test(trimmed)) {
    return { kind: 'malformed', raw, missingPrefix: true };
  }
  if (/^pid/i.test(trimmed)) {
    return { kind: 'malformed', raw, missingPrefix: false };
  }
  return { kind: 'positional' };
}

/** Collects ordered body and table-cell paragraphs that carry a `stableId`. */
export function extractParagraphEntries(blocks: readonly DocumentBlock[]): ParagraphLedgerEntry[] {
  const entries: ParagraphLedgerEntry[] = [];
  for (const block of blocks) {
    if (block.kind === 'paragraph') {
      if (block.stableId) {
        entries.push({
          anchorId: block.anchorId,
          stableId: block.stableId,
          container: 'body',
          text: getNormalizedParagraphText(block),
        });
      }
    } else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const para of cell.paragraphs) {
            if (para.stableId) {
              entries.push({
                anchorId: para.anchorId,
                stableId: para.stableId,
                container: cell.anchorId,
                text: getNormalizedParagraphText(para),
              });
            }
          }
        }
      }
    }
  }
  return entries;
}

function capIssued(issued: readonly string[], cap = PARAGRAPH_ID_LEDGER_CAP): string[] {
  if (issued.length <= cap) return [...issued];
  return issued.slice(issued.length - cap);
}

function capRemoved(
  removed: Record<string, RemovedParagraphIdEntry>,
  cap = PARAGRAPH_ID_LEDGER_CAP,
): Record<string, RemovedParagraphIdEntry> {
  const entries = Object.entries(removed);
  if (entries.length <= cap) return { ...removed };
  // Evict oldest revisions first while preserving insertion order for ties.
  const ranked = entries.map(([pid, entry], idx) => ({ pid, entry, idx }));
  ranked.sort((a, b) => a.entry.rev - b.entry.rev || a.idx - b.idx);
  const dropCount = ranked.length - cap;
  const dropped = new Set(ranked.slice(0, dropCount).map((item) => item.pid));
  const kept: Record<string, RemovedParagraphIdEntry> = {};
  for (const [pid, entry] of entries) {
    if (!dropped.has(pid)) kept[pid] = entry;
  }
  return kept;
}

/** Creates a fresh ledger for a newly opened, reset, or externally reloaded document epoch. */
export function createInitialLedger(
  currentEntries: readonly ParagraphLedgerEntry[],
  epoch = 1,
  cap = PARAGRAPH_ID_LEDGER_CAP,
): ParagraphIdLedger {
  const seen = new Set<string>();
  const issued: string[] = [];
  for (const entry of currentEntries) {
    if (!seen.has(entry.stableId)) {
      seen.add(entry.stableId);
      issued.push(entry.stableId);
    }
  }
  return {
    epoch: Math.max(1, Math.floor(epoch)),
    issued: capIssued(issued, cap),
    removed: {},
  };
}

/**
 * Restores a persisted ledger from `X.asystent.session.json`, tolerating missing or partially
 * malformed fields (backward compatible with older sidecars). Never drops existing `removed`
 * entries even if a removed id appears in `currentEntries` (that overlap is how reissues are caught).
 */
export function sanitizeParagraphIdLedger(
  raw: unknown,
  currentEntries: readonly ParagraphLedgerEntry[],
  cap = PARAGRAPH_ID_LEDGER_CAP,
): ParagraphIdLedger {
  if (!raw || typeof raw !== 'object') {
    return createInitialLedger(currentEntries, 1, cap);
  }
  const obj = raw as Record<string, unknown>;
  const epoch = typeof obj.epoch === 'number' && Number.isInteger(obj.epoch) && obj.epoch >= 1 ? obj.epoch : 1;

  const issuedSet = new Set<string>();
  const issued: string[] = [];
  if (Array.isArray(obj.issued)) {
    for (const item of obj.issued) {
      if (typeof item !== 'string') continue;
      const parsed = parseStableParaIdInput(item);
      if (parsed.kind === 'valid' && !issuedSet.has(parsed.stableId)) {
        issuedSet.add(parsed.stableId);
        issued.push(parsed.stableId);
      }
    }
  }
  for (const entry of currentEntries) {
    if (!issuedSet.has(entry.stableId)) {
      issuedSet.add(entry.stableId);
      issued.push(entry.stableId);
    }
  }

  const removed: Record<string, RemovedParagraphIdEntry> = {};
  if (obj.removed && typeof obj.removed === 'object' && !Array.isArray(obj.removed)) {
    for (const [key, val] of Object.entries(obj.removed as Record<string, unknown>)) {
      const parsedKey = parseStableParaIdInput(key);
      if (parsedKey.kind !== 'valid' || !val || typeof val !== 'object') continue;
      const entry = val as Record<string, unknown>;
      const kind = entry.kind === 'merged' ? 'merged' : entry.kind === 'removed' ? 'removed' : null;
      if (!kind) continue;
      const rev = typeof entry.rev === 'number' && Number.isInteger(entry.rev) && entry.rev >= 0 ? entry.rev : 0;
      let into: string | undefined;
      if (kind === 'merged' && typeof entry.into === 'string') {
        const parsedInto = parseStableParaIdInput(entry.into);
        if (parsedInto.kind === 'valid') into = parsedInto.stableId;
      }
      removed[parsedKey.stableId] = into ? { kind, into, rev } : { kind, rev };
    }
  }

  return {
    epoch,
    issued: capIssued(issued, cap),
    removed: capRemoved(removed, cap),
  };
}

function normalizeWs(text: string): string {
  return text.replace(/\s+/g, ' ').trim();
}

/**
 * Folio / Word paragraph-mark join rule: when paragraph `P1` is joined with the next paragraph `P2`
 * in the same container, `P2` survives (keeping its `w14:paraId`) and `P1`'s content is prepended
 * to `P2`. Returns `true` when `survivorAfter` clearly absorbed `vanished`'s non-empty text ahead
 * of `survivorBefore`'s text.
 */
function looksMergedIntoNext(
  vanishedText: string,
  survivorBeforeText: string,
  survivorAfterText: string,
): boolean {
  const normVanished = normalizeWs(vanishedText);
  if (normVanished.length === 0) return false;
  const normBefore = normalizeWs(survivorBeforeText);
  const normAfter = normalizeWs(survivorAfterText);
  if (normAfter === normBefore) return false;
  if (normAfter.length < normBefore.length + 1) return false;
  if (normBefore.length === 0) {
    return normAfter.includes(normVanished);
  }
  const idxVanished = normAfter.indexOf(normVanished);
  if (idxVanished === -1) return false;
  const idxBefore = normAfter.lastIndexOf(normBefore);
  if (idxBefore === -1) {
    return normAfter.startsWith(normVanished);
  }
  return idxVanished + normVanished.length <= idxBefore;
}

/**
 * Diffs the committed paragraph list before and after a commit and returns the updated ledger.
 * - Any new `stableId` in `after` is appended to `issued` (never cleared from `removed`, so reissues stay detectable).
 * - Any `stableId` present in `before` and missing in `after` is recorded in `removed` as either
 *   `merged` (into the next surviving sibling in the same container, per the Folio join rule) or `removed`.
 * - Enforces `cap` on both `issued` and `removed`.
 */
export function advanceParagraphIdLedger(
  ledger: ParagraphIdLedger,
  before: readonly ParagraphLedgerEntry[],
  after: readonly ParagraphLedgerEntry[],
  newRevision: number,
  cap = PARAGRAPH_ID_LEDGER_CAP,
): ParagraphIdLedger {
  const afterByPid = new Map<string, ParagraphLedgerEntry>();
  for (const entry of after) {
    if (!afterByPid.has(entry.stableId)) afterByPid.set(entry.stableId, entry);
  }

  const issuedSet = new Set(ledger.issued);
  const issued = [...ledger.issued];
  for (const entry of after) {
    if (!issuedSet.has(entry.stableId)) {
      issuedSet.add(entry.stableId);
      issued.push(entry.stableId);
    }
  }

  const removed: Record<string, RemovedParagraphIdEntry> = { ...ledger.removed };
  for (let i = 0; i < before.length; i += 1) {
    const prev = before[i]!;
    if (afterByPid.has(prev.stableId)) continue;

    // Find the first subsequent surviving paragraph in the same container (Word/Folio paragraphMarkJoin rule).
    let mergedInto: string | undefined;
    for (let k = i + 1; k < before.length; k += 1) {
      const candidate = before[k]!;
      if (candidate.container !== prev.container) break;
      const survivorAfter = afterByPid.get(candidate.stableId);
      if (!survivorAfter) continue;
      if (looksMergedIntoNext(prev.text, candidate.text, survivorAfter.text)) {
        mergedInto = candidate.stableId;
      }
      break;
    }

    removed[prev.stableId] = mergedInto
      ? { kind: 'merged', into: mergedInto, rev: newRevision }
      : { kind: 'removed', rev: newRevision };
  }

  return {
    epoch: ledger.epoch,
    issued: capIssued(issued, cap),
    removed: capRemoved(removed, cap),
  };
}

/** Follows a chain of `merged` entries to the latest surviving target (guarded against cycles). */
function resolveMergeSurvivor(
  ledger: ParagraphIdLedger,
  initialInto: string,
): string {
  let current = initialInto;
  const visited = new Set<string>([current]);
  for (let hop = 0; hop < 32; hop += 1) {
    const next = ledger.removed[current];
    if (!next || next.kind !== 'merged' || !next.into) break;
    if (visited.has(next.into)) break;
    visited.add(next.into);
    current = next.into;
  }
  return current;
}

export function malformedStableIdMessage(raw: string, missingPrefix: boolean): string {
  if (missingPrefix) {
    const suggested = `${STABLE_PARA_ID_PREFIX}${raw.trim().toUpperCase()}`;
    return `nie zastosowano: nieprawidłowy format stałego identyfikatora akapitu „${raw}” — wymagany jest prefiks „pid_” i 8 znaków szesnastkowych, np. ${suggested} (sprawdzono składnię identyfikatora); odczytaj dokument ponownie (inspect_document).`;
  }
  return `nie zastosowano: nieprawidłowy format stałego identyfikatora akapitu „${raw}” — oczekiwano formatu pid_<8 znaków hex>, np. pid_1A000001 (sprawdzono składnię identyfikatora); odczytaj dokument ponownie (inspect_document).`;
}

export function storyStableIdRefusal(
  stableId: string,
  story: StoryAnchor,
  tool: 'propose_edit' | 'propose_insert_paragraph' | 'propose_comment',
): string {
  const where = `${story.locationLabel} (część ${story.partName})`;
  const ref = `${stableId} (${story.anchorId})`;
  if (tool === 'propose_comment') {
    return story.kind === 'header' || story.kind === 'footer'
      ? `nie zastosowano: identyfikator ${ref} leży w części ${where}. Word nie przyjmuje komentarzy w nagłówkach i stopkach (sprawdzono w14:paraId części nagłówków, stopek i przypisów); skomentuj treść główną i wskaż w komentarzu, że chodzi o ${story.locationLabel}. Dokument się nie zmienił; odczytaj dokument ponownie (inspect_document).`
      : `nie zastosowano: identyfikator ${ref} leży w części ${where}. Silnik folio nie wstawia komentarzy do przypisów (sprawdzono w14:paraId części nagłówków, stopek i przypisów); skomentuj treść główną i wskaż w komentarzu ${story.locationLabel}. Dokument się nie zmienił; odczytaj dokument ponownie (inspect_document).`;
  }
  return `nie zastosowano: identyfikator ${ref} leży w części ${where}. Silnik folio czyta tekst tej części (inspect_document, pole storyAnchors), ale nie zapisuje w niej zmian (sprawdzono w14:paraId części nagłówków, stopek i przypisów); zaproponuj zmianę w komentarzu do treści głównej albo wprowadź ją ręcznie w pliku. Dokument się nie zmienił; odczytaj dokument ponownie (inspect_document).`;
}

export type StableIdResolution =
  | { ok: true; anchorId: string; stableId: string }
  | { ok: false; code: 'malformed' | 'not_found' | 'removed' | 'merged' | 'ambiguous' | 'story'; reason: string };

/**
 * Resolves a validated `pid_<8 hex>` stable id against the current document paragraphs and ledger.
 * Caller handles story-part lookup via `storyMatch` when the id is not in the body/tables.
 */
export function resolveStableId(params: {
  stableId: string;
  entries: readonly ParagraphLedgerEntry[];
  ledger: ParagraphIdLedger;
  docRevision: number;
  tool: 'propose_edit' | 'propose_insert_paragraph' | 'propose_comment';
  storyMatch?: StoryAnchor | null;
}): StableIdResolution {
  const { stableId, entries, ledger, docRevision, tool, storyMatch } = params;
  const matches = entries.filter((entry) => entry.stableId === stableId);

  if (matches.length > 1) {
    const anchors = matches.map((m) => m.anchorId).join(', ');
    return {
      ok: false,
      code: 'ambiguous',
      reason: `nie zastosowano: identyfikator ${stableId} jest niejednoznaczny — występuje w więcej niż jednym akapicie dokumentu (${anchors}) (sprawdzono w14:paraId akapitów w word/document.xml); odczytaj dokument ponownie (inspect_document) i wskaż jednoznaczną kotwicę pozycyjną.`,
    };
  }

  const removedEntry = ledger.removed[stableId];

  if (matches.length === 1) {
    const current = matches[0]!;
    if (removedEntry) {
      return {
        ok: false,
        code: 'ambiguous',
        reason: `nie zastosowano: identyfikator ${stableId} jest niejednoznaczny — został wcześniej usunięty w wersji rev.${removedEntry.rev}, a następnie ponownie przydzielony innemu akapitowi (${current.anchorId}) (sprawdzono dziennik usuniętych identyfikatorów sesji oraz aktualne akapity dokumentu); odczytaj dokument ponownie (inspect_document) i dla tego akapitu użyj kotwicy pozycyjnej ${current.anchorId} z parametrem expectedDocRevision.`,
      };
    }
    return { ok: true, anchorId: current.anchorId, stableId };
  }

  // Not found in current body/table paragraphs.
  if (storyMatch) {
    return {
      ok: false,
      code: 'story',
      reason: storyStableIdRefusal(stableId, storyMatch, tool),
    };
  }

  if (removedEntry) {
    if (removedEntry.kind === 'merged' && removedEntry.into) {
      const survivorPid = resolveMergeSurvivor(ledger, removedEntry.into);
      const survivorMatch = entries.find((entry) => entry.stableId === survivorPid);
      if (survivorMatch && !ledger.removed[survivorPid]) {
        return {
          ok: false,
          code: 'merged',
          reason: `nie zastosowano: akapit o identyfikatorze ${stableId} został połączony z następnym akapitem w wersji rev.${removedEntry.rev} — jego treść znajduje się teraz w akapicie ${survivorPid} (${survivorMatch.anchorId}) (sprawdzono dziennik identyfikatorów akapitów w sesji oraz aktualne akapity dokumentu); odczytaj dokument ponownie (inspect_document).`,
        };
      }
      return {
        ok: false,
        code: 'merged',
        reason: `nie zastosowano: akapit o identyfikatorze ${stableId} został połączony z akapitem ${survivorPid} w wersji rev.${removedEntry.rev}, a tamten akapit nie istnieje już w aktualnej wersji dokumentu rev.${docRevision} (sprawdzono dziennik identyfikatorów akapitów w sesji oraz aktualne akapity dokumentu); odczytaj dokument ponownie (inspect_document).`,
      };
    }
    return {
      ok: false,
      code: 'removed',
      reason: `nie zastosowano: akapit o identyfikatorze ${stableId} został usunięty w wersji rev.${removedEntry.rev} i nie istnieje w aktualnej wersji dokumentu rev.${docRevision} (sprawdzono aktualne akapity dokumentu oraz dziennik usuniętych identyfikatorów); odczytaj dokument ponownie (inspect_document).`,
    };
  }

  return {
    ok: false,
    code: 'not_found',
    reason: `nie zastosowano: nie znaleziono akapitu o identyfikatorze ${stableId} w aktualnej wersji dokumentu rev.${docRevision} (sprawdzono wszystkie akapity treści głównej, tabel, nagłówków, stopek i przypisów oraz dziennik identyfikatorów sesji); odczytaj dokument ponownie (inspect_document).`,
  };
}
