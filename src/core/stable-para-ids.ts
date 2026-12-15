import crypto from 'node:crypto';
import type { DocumentBlock } from './types';
import { getNormalizedParagraphText } from './anchor-validator';
import type { StoryAnchor } from './story-anchors';

/**
 * D17: Permanent paragraph identifiers (`pid_<8 uppercase hex>`) derived from `w14:paraId`.
 *
 * Positional anchors (`p_NNN`, `tbl_N.r_R.c_C.p_P`) shift whenever paragraphs are inserted,
 * deleted, split, or merged. Stable paragraph ids follow the paragraph across edits, saves,
 * and reopens. The hub keeps a per-document ledger in `X.asystent.session.json` so vanished,
 * merged, externally altered/shifted, and reissued ids (such as Folio's low ids `00000001`
 * after reject/reset/reload + insert, or Google Docs renumbering from `00000001`) are detected
 * and refused clearly instead of silently landing on another clause.
 *
 * Capacity note (F3 / m6): ids present in the current document are NEVER evicted from `issued`
 * or `removed`, even in documents with >2000 paragraphs. Only historical (no longer present)
 * entries are capped at `PARAGRAPH_ID_LEDGER_CAP` (2000); historical ids evicted beyond that
 * cap are no longer remembered and could theoretically be reissued without detection.
 */
export const STABLE_PARA_ID_PREFIX = 'pid_';
export const PARAGRAPH_ID_LEDGER_CAP = 2000;

const VALID_STABLE_ID_RE = /^pid_([0-9a-fA-F]{8})$/;
const HEX_1_TO_8_RE = /^[0-9a-fA-F]{1,8}$/;
const BARE_HEX_8_RE = /^[0-9a-fA-F]{8}$/;
const SHORT_HASH_RE = /^[0-9a-f]{12}$/;

export interface RemovedParagraphIdEntry {
  kind: 'removed' | 'merged';
  /** Present when `kind === 'merged'`: `stableId` of the surviving next paragraph that absorbed this one. */
  into?: string;
  /** Document revision at which this `stableId` vanished or was invalidated. */
  rev: number;
}

export interface ParagraphIdLedger {
  /** Monotonically incremented on external reload (R-WC1), reset, or missing/stale ledger recovery. */
  epoch: number;
  /** Document revision of the last commit that updated this ledger (detects stale/downgraded sidecars). */
  rev?: number;
  /**
   * Stable ids issued in this session mapped to a 12-hex SHA-256 context fingerprint
   * `hash(container | textHash | sameTextOrdinal | prevNeighbor | nextNeighbor)`.
   * Carried forward across epoch bumps so missing, rewritten, or renumbered/shifted ids
   * (including duplicate clauses, empty paragraphs, and repeated `"—"` table cells) are moved
   * into `removed`. Active document ids are never evicted; historical ids are capped at
   * `PARAGRAPH_ID_LEDGER_CAP` (evicted historical ids can be reissued without detection).
   */
  issued: Record<string, string>;
  /**
   * Stable ids that vanished or were invalidated by an external change/reset.
   * Active (currently present, awaiting `inspect_document` acknowledgement) entries are never
   * evicted; historical entries are capped at `PARAGRAPH_ID_LEDGER_CAP` (evicted historical ids
   * can be reissued without detection).
   */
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

/**
 * Formats a raw `w14:paraId` hex value (1–8 hex digits) as `pid_<8 uppercase hex>`.
 * Per OOXML Word 2010 (`ST_LongHexNumber`) and Folio's binding contract (m4), values `0x00000000`
 * and `>= 0x80000000` are invalid / cannot be bound by Folio and return `undefined` so `stableId` is omitted.
 */
export function formatStableParaId(rawHex: string | undefined): string | undefined {
  if (!rawHex || !HEX_1_TO_8_RE.test(rawHex)) return undefined;
  const value = Number.parseInt(rawHex, 16);
  if (!Number.isFinite(value) || value <= 0 || value >= 0x80000000) return undefined;
  return `${STABLE_PARA_ID_PREFIX}${rawHex.toUpperCase().padStart(8, '0')}`;
}

/** Formats any 1–8 hex `w14:paraId` (including >= 0x80000000) for story-part refusal matching. */
export function normalizeStoryParaIdHex(rawHex: string | undefined): string | undefined {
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

function normalizeWs(text: string): string {
  return text.replace(/\s+/g, ' ').trim();
}

/** Compact 12-hex SHA-256 hash of normalized visible paragraph text (no contract text stored). */
export function hashParagraphText(text: string): string {
  return crypto.createHash('sha256').update(normalizeWs(text), 'utf8').digest('hex').slice(0, 12);
}

/**
 * F1: computes a 12-hex context fingerprint per `stableId` in a single document snapshot:
 * `sha256(container | textHash | sameTextOrdinal | prevContainer:prevTextHash | nextContainer:nextTextHash).slice(0, 12)`.
 * Catches external renumbering even when an id shifts onto another paragraph with identical text
 * (duplicate clauses like `"nie dotyczy"`, runs of empty paragraphs, or repeated `"—"` table cells).
 */
export function computeContextFingerprints(
  entries: readonly ParagraphLedgerEntry[],
): Map<string, string> {
  const textHashes = entries.map((entry) => hashParagraphText(entry.text));
  const sameTextOrdinals = new Map<string, number>();
  const out = new Map<string, string>();

  for (let i = 0; i < entries.length; i += 1) {
    const entry = entries[i]!;
    const textHash = textHashes[i]!;
    const ord = sameTextOrdinals.get(textHash) ?? 0;
    sameTextOrdinals.set(textHash, ord + 1);
    if (out.has(entry.stableId)) continue;
    const prev = i > 0 ? `${entries[i - 1]!.container}:${textHashes[i - 1]!}` : '^';
    const next = i + 1 < entries.length ? `${entries[i + 1]!.container}:${textHashes[i + 1]!}` : '$';
    const fingerprint = crypto
      .createHash('sha256')
      .update(`${entry.container}|${textHash}|${ord}|${prev}|${next}`, 'utf8')
      .digest('hex')
      .slice(0, 12);
    out.set(entry.stableId, fingerprint);
  }
  return out;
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

/**
 * F3 / m6: never evicts ids currently present in the document (`activePids`); caps only historical
 * (no longer present) entries to `cap` most recently added/updated. Historical ids evicted beyond
 * `cap` can theoretically be reissued without detection.
 */
function capIssued(
  issued: Record<string, string>,
  activePids: ReadonlySet<string>,
  cap = PARAGRAPH_ID_LEDGER_CAP,
): Record<string, string> {
  const historical: Array<[string, string]> = [];
  const active: Array<[string, string]> = [];
  for (const pair of Object.entries(issued)) {
    if (activePids.has(pair[0])) active.push(pair);
    else historical.push(pair);
  }
  const keptHistorical = historical.length <= cap ? historical : historical.slice(historical.length - cap);
  return Object.fromEntries([...keptHistorical, ...active]);
}

/**
 * F3 / m6: never evicts entries for ids currently present in the document (`activePids`, awaiting
 * `inspect_document` acknowledgement); caps only historical (vanished) entries to `cap` by evicting
 * lowest revision numbers first. Historical ids evicted beyond `cap` can be reissued without detection.
 */
function capRemoved(
  removed: Record<string, RemovedParagraphIdEntry>,
  activePids: ReadonlySet<string>,
  cap = PARAGRAPH_ID_LEDGER_CAP,
): Record<string, RemovedParagraphIdEntry> {
  const entries = Object.entries(removed);
  const historical = entries.filter(([pid]) => !activePids.has(pid));
  if (historical.length <= cap) return { ...removed };
  const ranked = historical.map(([pid, entry], idx) => ({ pid, entry, idx }));
  ranked.sort((a, b) => a.entry.rev - b.entry.rev || a.idx - b.idx);
  const dropCount = ranked.length - cap;
  const dropped = new Set(ranked.slice(0, dropCount).map((item) => item.pid));
  const kept: Record<string, RemovedParagraphIdEntry> = {};
  for (const [pid, entry] of entries) {
    if (!dropped.has(pid)) kept[pid] = entry;
  }
  return kept;
}

/** Creates a fresh ledger for a newly opened document with no prior history. */
export function createInitialLedger(
  currentEntries: readonly ParagraphLedgerEntry[],
  epoch = 1,
  rev = 1,
  cap = PARAGRAPH_ID_LEDGER_CAP,
): ParagraphIdLedger {
  const fingerprints = computeContextFingerprints(currentEntries);
  const issued: Record<string, string> = {};
  for (const [pid, fp] of fingerprints) issued[pid] = fp;
  const activePids = new Set(fingerprints.keys());
  return {
    epoch: Math.max(1, Math.floor(epoch)),
    rev: Math.max(0, Math.floor(rev)),
    issued: capIssued(issued, activePids, cap),
    removed: {},
  };
}

/** Parses raw persisted `paragraphIds` without mutating or truncating prior history before diffing; returns undefined when absent/invalid. */
export function parsePersistedLedger(
  raw: unknown,
): ParagraphIdLedger | undefined {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return undefined;
  const obj = raw as Record<string, unknown>;
  const epoch = typeof obj.epoch === 'number' && Number.isInteger(obj.epoch) && obj.epoch >= 1 ? obj.epoch : 1;
  const rev = typeof obj.rev === 'number' && Number.isInteger(obj.rev) && obj.rev >= 0 ? obj.rev : undefined;

  const issued: Record<string, string> = {};
  if (Array.isArray(obj.issued)) {
    // Backward compatibility with array-form `issued` (unknown fingerprint until refreshed).
    for (const item of obj.issued) {
      if (typeof item !== 'string') continue;
      const parsed = parseStableParaIdInput(item);
      if (parsed.kind === 'valid' && !(parsed.stableId in issued)) {
        issued[parsed.stableId] = '';
      }
    }
  } else if (obj.issued && typeof obj.issued === 'object') {
    for (const [key, val] of Object.entries(obj.issued as Record<string, unknown>)) {
      const parsed = parseStableParaIdInput(key);
      if (parsed.kind !== 'valid') continue;
      const hash = typeof val === 'string' && (val === '' || SHORT_HASH_RE.test(val)) ? val : '';
      issued[parsed.stableId] = hash;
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
      const entryRev = typeof entry.rev === 'number' && Number.isInteger(entry.rev) && entry.rev >= 0 ? entry.rev : 0;
      let into: string | undefined;
      if (kind === 'merged' && typeof entry.into === 'string') {
        const parsedInto = parseStableParaIdInput(entry.into);
        if (parsedInto.kind === 'valid') into = parsedInto.stableId;
      }
      removed[parsedKey.stableId] = into ? { kind, into, rev: entryRev } : { kind, rev: entryRev };
    }
  }

  return {
    epoch,
    ...(rev !== undefined ? { rev } : {}),
    issued,
    removed,
  };
}

/** Merges two ledgers (e.g. persisted sidecar + in-memory session) without truncating before diffing. */
export function mergeParagraphIdLedgers(
  base: ParagraphIdLedger | undefined,
  overlay: ParagraphIdLedger | undefined,
): ParagraphIdLedger | undefined {
  if (!base) return overlay;
  if (!overlay) return base;
  const issued: Record<string, string> = { ...base.issued };
  for (const [pid, hash] of Object.entries(overlay.issued)) {
    if (hash || !(pid in issued)) {
      delete issued[pid];
      issued[pid] = hash;
    }
  }
  const removed: Record<string, RemovedParagraphIdEntry> = { ...base.removed, ...overlay.removed };
  const rev =
    base.rev !== undefined && overlay.rev !== undefined
      ? Math.max(base.rev, overlay.rev)
      : (overlay.rev ?? base.rev);
  return {
    epoch: Math.max(base.epoch, overlay.epoch),
    ...(rev !== undefined ? { rev } : {}),
    issued,
    removed,
  };
}

/**
 * Restores a persisted ledger from `X.asystent.session.json` on a normal (non-external) reopen.
 * Never drops existing `removed` entries even if a removed id appears in `currentEntries`.
 */
export function sanitizeParagraphIdLedger(
  raw: unknown,
  currentEntries: readonly ParagraphLedgerEntry[],
  currentRevision = 1,
  cap = PARAGRAPH_ID_LEDGER_CAP,
): ParagraphIdLedger {
  const fingerprints = computeContextFingerprints(currentEntries);
  const activePids = new Set(fingerprints.keys());
  const parsed = parsePersistedLedger(raw);
  if (!parsed) {
    return createInitialLedger(currentEntries, 1, currentRevision, cap);
  }
  const issued: Record<string, string> = { ...parsed.issued };
  for (const [pid, fp] of fingerprints) {
    // Refresh unknown/legacy hash or append newly seen current entry without touching `removed`.
    if (!(pid in issued) || issued[pid] === '') {
      delete issued[pid];
      issued[pid] = fp;
    }
  }
  return {
    epoch: parsed.epoch,
    rev: parsed.rev ?? currentRevision,
    issued: capIssued(issued, activePids, cap),
    removed: capRemoved(parsed.removed, activePids, cap),
  };
}

/**
 * M1 / F1 / m3 / F3: carries the ledger forward across an epoch bump (reset, external reload,
 * externally edited working copy, or reopen with a missing/stale ledger) instead of clearing
 * `removed` and `issued`:
 *  (a) every id in `previousLedger.issued ∪ previousSnapshots` missing from `nextEntries` is marked `removed`;
 *  (b) when `markChangedTextRemoved` is true, every id whose context fingerprint
 *      (`container + textHash + ordinal + prevNeighbor + nextNeighbor`) changed is also marked `removed`
 *      (catches Google Docs renumbering even across duplicate clauses, empty paragraphs, and repeated table cells);
 *  (c) all prior `removed` entries are preserved so any later reissue is refused as ambiguous until re-read.
 *  (d) active ids in `nextEntries` are never evicted from `issued` or `removed`; only historical entries are capped.
 */
export function carryForwardLedgerOnEpochBump(params: {
  previousLedger?: ParagraphIdLedger;
  /** Earlier document snapshots in chronological order (each fingerprinted independently, later snapshots override earlier ones). */
  previousSnapshots?: ReadonlyArray<readonly ParagraphLedgerEntry[]>;
  /** Convenience single previous snapshot (appended after `previousSnapshots` if both given). */
  previousEntries?: readonly ParagraphLedgerEntry[];
  nextEntries: readonly ParagraphLedgerEntry[];
  nextRevision: number;
  markChangedTextRemoved: boolean;
  cap?: number;
}): ParagraphIdLedger {
  const cap = params.cap ?? PARAGRAPH_ID_LEDGER_CAP;
  const nextEpoch = (params.previousLedger?.epoch ?? 0) + 1;
  const removed: Record<string, RemovedParagraphIdEntry> = { ...(params.previousLedger?.removed ?? {}) };

  const oldKnown = new Map<string, string>();
  if (params.previousLedger) {
    for (const [pid, hash] of Object.entries(params.previousLedger.issued)) {
      oldKnown.set(pid, hash);
    }
  }
  const snapshots: Array<readonly ParagraphLedgerEntry[]> = [];
  if (params.previousSnapshots) snapshots.push(...params.previousSnapshots);
  if (params.previousEntries) snapshots.push(params.previousEntries);
  for (const snapshot of snapshots) {
    for (const [pid, fp] of computeContextFingerprints(snapshot)) {
      oldKnown.set(pid, fp);
    }
  }

  const nextFingerprints = computeContextFingerprints(params.nextEntries);
  const activePids = new Set(nextFingerprints.keys());

  for (const [pid, oldFp] of oldKnown) {
    const nextFp = nextFingerprints.get(pid);
    if (nextFp === undefined) {
      if (!removed[pid]) {
        removed[pid] = { kind: 'removed', rev: params.nextRevision };
      }
    } else if (params.markChangedTextRemoved && oldFp.length > 0 && nextFp !== oldFp) {
      if (!removed[pid]) {
        removed[pid] = { kind: 'removed', rev: params.nextRevision };
      }
    }
  }

  const issued: Record<string, string> = {};
  for (const [pid, fp] of oldKnown) {
    issued[pid] = fp;
  }
  for (const [pid, fp] of nextFingerprints) {
    delete issued[pid];
    issued[pid] = fp;
  }

  return {
    epoch: nextEpoch,
    rev: Math.max(0, Math.floor(params.nextRevision)),
    issued: capIssued(issued, activePids, cap),
    removed: capRemoved(removed, activePids, cap),
  };
}

/**
 * F2: once `inspect_document` returns a paragraph carrying a `stableId` that was previously in
 * `removed` (and that `stableId` is unique in the current document), drop it from `removed` and
 * record its current context fingerprint in `issued` so the agent is not trapped in a permanent
 * dead end after `resetToOriginal`, external reload, or pre-D17 sidecar reopen.
 * Vanished ids (not returned by `inspect_document`) stay in `removed`.
 */
export function acknowledgeInspectedStableIds(
  ledger: ParagraphIdLedger,
  allCurrentEntries: readonly ParagraphLedgerEntry[],
  returnedStableIds: readonly string[],
  cap = PARAGRAPH_ID_LEDGER_CAP,
): { ledger: ParagraphIdLedger; changed: boolean } {
  if (returnedStableIds.length === 0) return { ledger, changed: false };
  const candidates = new Set<string>();
  for (const pid of returnedStableIds) {
    if (pid && Object.prototype.hasOwnProperty.call(ledger.removed, pid)) {
      candidates.add(pid);
    }
  }
  if (candidates.size === 0) return { ledger, changed: false };

  const counts = new Map<string, number>();
  for (const entry of allCurrentEntries) {
    counts.set(entry.stableId, (counts.get(entry.stableId) ?? 0) + 1);
  }
  const currentFingerprints = computeContextFingerprints(allCurrentEntries);
  const activePids = new Set(currentFingerprints.keys());

  const removed: Record<string, RemovedParagraphIdEntry> = { ...ledger.removed };
  const issued: Record<string, string> = { ...ledger.issued };
  let changed = false;

  for (const pid of candidates) {
    if (counts.get(pid) !== 1) continue;
    const fp = currentFingerprints.get(pid);
    if (!fp) continue;
    delete removed[pid];
    delete issued[pid];
    issued[pid] = fp;
    changed = true;
  }

  if (!changed) return { ledger, changed: false };
  return {
    changed: true,
    ledger: {
      epoch: ledger.epoch,
      ...(ledger.rev !== undefined ? { rev: ledger.rev } : {}),
      issued: capIssued(issued, activePids, cap),
      removed: capRemoved(removed, activePids, cap),
    },
  };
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
 * Diffs the committed paragraph list before and after an in-session commit and returns the updated ledger.
 * - Every active `stableId` in `after` has its context fingerprint updated in `issued` (never cleared from
 *   `removed`, so reissues stay detectable until `inspect_document`).
 * - Any `stableId` present in `before` and missing in `after` is recorded in `removed` as either
 *   `merged` (into the next surviving sibling in the same container, per the Folio join rule) or `removed`.
 * - Active ids in `after` are never evicted; historical entries are capped at `cap`.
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
  const afterFingerprints = computeContextFingerprints(after);
  const activePids = new Set(afterFingerprints.keys());

  const issued: Record<string, string> = { ...ledger.issued };
  for (const [pid, fp] of afterFingerprints) {
    if (issued[pid] !== fp) {
      delete issued[pid];
      issued[pid] = fp;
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
    rev: newRevision,
    issued: capIssued(issued, activePids, cap),
    removed: capRemoved(removed, activePids, cap),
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
        reason: `nie zastosowano: identyfikator ${stableId} jest niejednoznaczny — został wcześniej usunięty lub zmieniony poza sesją w wersji ${removedEntry.rev}, a obecnie wskazuje na akapit (${current.anchorId}) (sprawdzono dziennik usuniętych identyfikatorów sesji oraz aktualne akapity dokumentu); odczytaj dokument ponownie (inspect_document), aby potwierdzić aktualny identyfikator albo użyj kotwicy pozycyjnej ${current.anchorId} z parametrem expectedDocRevision.`,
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
          reason: `nie zastosowano: akapit o identyfikatorze ${stableId} został połączony z następnym akapitem w wersji ${removedEntry.rev} — jego treść znajduje się teraz w akapicie ${survivorPid} (${survivorMatch.anchorId}) (sprawdzono dziennik identyfikatorów akapitów w sesji oraz aktualne akapity dokumentu); odczytaj dokument ponownie (inspect_document).`,
        };
      }
      return {
        ok: false,
        code: 'merged',
        reason: `nie zastosowano: akapit o identyfikatorze ${stableId} został połączony z akapitem ${survivorPid} w wersji ${removedEntry.rev}, a tamten akapit nie istnieje już w aktualnej wersji ${docRevision} dokumentu (sprawdzono dziennik identyfikatorów akapitów w sesji oraz aktualne akapity dokumentu); odczytaj dokument ponownie (inspect_document).`,
      };
    }
    return {
      ok: false,
      code: 'removed',
      reason: `nie zastosowano: akapit o identyfikatorze ${stableId} został usunięty w wersji ${removedEntry.rev} i nie istnieje w aktualnej wersji ${docRevision} dokumentu (sprawdzono aktualne akapity dokumentu oraz dziennik usuniętych identyfikatorów); odczytaj dokument ponownie (inspect_document).`,
    };
  }

  return {
    ok: false,
    code: 'not_found',
    reason: `nie zastosowano: nie znaleziono akapitu o identyfikatorze ${stableId} w aktualnej wersji ${docRevision} dokumentu (sprawdzono akapity treści głównej, komórek tabel, nagłówków, stopek i przypisów oraz dziennik identyfikatorów sesji); odczytaj dokument ponownie (inspect_document).`,
  };
}
