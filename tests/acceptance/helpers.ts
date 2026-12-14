/**
 * Wspolne narzedzia testow akceptacyjnych (R1). Testy chodza przez API huba (LexDocxHubService: narzedzia MCP,
 * decyzje, zapis, eksport) i porownuja pakiety ZIP, wiec nie zalezą od silnika. Parametr silnika:
 * `ENGINES`: jedyny silnik to folio (D16: silnik ooxml usuniety); lista zostaje, zeby petle testow zostaly bez zmian.
 * Dane wylacznie syntetyczne (fikstury z tests/fixtures/edytor).
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { ENGINES, type EngineKind } from '../helpers/engines';
import { LexDocxHubService } from '../../src/hub/hub-service';
import { decodeXmlBytes } from '../../src/core/xml-text';
import type { PackageParts } from '../../src/core/canon-xml';

export const LAWYER = 'r.pr. Jan Kowalski';

export { ENGINES };

const fixturesDir = path.join(import.meta.dirname, '..', 'fixtures', 'edytor');

export function fixtureBytes(name: string): Buffer {
  return fs.readFileSync(path.join(fixturesDir, `${name}.docx`));
}

export async function loadParts(bytes: Uint8Array): Promise<PackageParts> {
  const zip = await JSZip.loadAsync(bytes);
  const parts: PackageParts = new Map();
  for (const [name, entry] of Object.entries(zip.files)) if (!entry.dir) parts.set(name, await entry.async('uint8array'));
  return parts;
}

export const partText = (parts: PackageParts, name: string): string => {
  const bytes = parts.get(name);
  return bytes ? decodeXmlBytes(bytes, false) : '';
};

export interface Case {
  engine: EngineKind;
  hub: LexDocxHubService;
  dir: string;
  fileName: string;
  docId: string;
  /** Bytes of the original fixture (the file X.docx is never written by the hub). */
  original: Buffer;
  workingPath: string;
  cleanup(): void;
}

/** Opens a fixture copied into a fresh workspace through the hub of the given engine. */
export async function openCase(engine: EngineKind, fixture: string, author = LAWYER, bytes?: Buffer): Promise<Case> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), `lex-acceptance-${engine}-`));
  const fileName = `${fixture}.docx`;
  const original = bytes ?? fixtureBytes(fixture);
  fs.writeFileSync(path.join(dir, fileName), original);
  const hub = new LexDocxHubService(dir, author);
  const opened = await hub.openDocument(fileName, 'review');
  return {
    engine,
    hub,
    dir,
    fileName,
    docId: opened.docId,
    original,
    workingPath: opened.model.workingPath,
    cleanup: () => fs.rmSync(dir, { recursive: true, force: true }),
  };
}

/** A new hub over the same workspace: opens again from the working copy on disk, as after a restart. */
export async function reopenCase(source: Case, author = LAWYER): Promise<Case> {
  const hub = new LexDocxHubService(source.dir, author);
  const opened = await hub.openDocument(source.fileName, 'review');
  return { ...source, hub, docId: opened.docId, cleanup: source.cleanup };
}

export async function workingParts(c: Case): Promise<PackageParts> {
  return loadParts(fs.readFileSync(c.workingPath));
}

export interface InspectedAnchor {
  anchorId: string;
  kind: string;
  visibleText: string;
  hasTrackedChanges: boolean;
  hasAutoNumbering?: boolean;
}

export interface InspectedChange {
  changeId: string;
  anchorId: string;
  author: string;
  oldText: string;
  newText: string;
  kind: string;
}

export async function inspect(c: Case): Promise<{
  docRevision: number;
  anchors: InspectedAnchor[];
  trackedChanges: InspectedChange[];
  comments: Array<{ id: string; author: string }>;
}> {
  return await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as never;
}

export interface McpAnswer {
  status: 'applied' | 'rejected';
  reason?: string;
  changeId?: string;
  commentId?: string;
  anchorId?: string;
  docRevision?: number;
}

/** Calls a tool and returns its answer or, when the hub throws, a rejected answer that carries the message. */
export async function call(c: Case, tool: string, args: Record<string, unknown>): Promise<McpAnswer & { threw?: boolean }> {
  try {
    return await c.hub.executeMcpTool(tool, { docId: c.docId, ...args }) as McpAnswer;
  } catch (error) {
    return { status: 'rejected', reason: error instanceof Error ? error.message : String(error), threw: true };
  }
}

/** The part of an anchor's text that is unique enough for propose_edit: the n-th occurrence of `text`. */
export function occurrenceOf(visibleText: string, start: number, length: number): { oldText: string; occurrence: number } {
  const oldText = visibleText.slice(start, start + length);
  let occurrence = 1;
  for (let at = visibleText.indexOf(oldText); at !== -1 && at < start; at = visibleText.indexOf(oldText, at + 1)) occurrence += 1;
  return { oldText, occurrence };
}

/** Small deterministic generator, so a failing range can be reproduced from the seed. */
export function seeded(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
