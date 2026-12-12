import crypto from 'node:crypto';
import fs from 'node:fs';
import { isIPv4 } from 'node:net';
import path from 'node:path';
import type express from 'express';
import type { DocumentModel, DocumentSnapshot } from '../core/types';

export type UiKind = 'sheet' | 'folio';

/** `LEXDOCX_UI` picks the window (`folio` by default since R5; `sheet` stays selectable by the flag). */
export function uiFromEnvironment(value: string | undefined = process.env.LEXDOCX_UI): UiKind {
  const wanted = value?.trim();
  if (!wanted) return 'folio';
  if (wanted === 'sheet' || wanted === 'folio') return wanted;
  throw new Error(`Nieznany interfejs „${wanted}” w LEXDOCX_UI. Dostępne: sheet, folio.`);
}

export function safeTimingEqual(a: string, b: string): boolean {
  const ba = Buffer.from(a);
  const bb = Buffer.from(b);
  if (ba.length !== bb.length) return false;
  return crypto.timingSafeEqual(ba, bb);
}

/** realpath of the nearest existing ancestor plus the not-yet-existing rest. */
export function resolveReal(target: string): string {
  let head = path.resolve(target);
  const rest: string[] = [];
  while (!fs.existsSync(head)) {
    const parent = path.dirname(head);
    if (parent === head) break;
    rest.unshift(path.basename(head));
    head = parent;
  }
  let real = head;
  try {
    real = fs.realpathSync(head);
  } catch {
    // Keep the lexical path.
  }
  return path.join(real, ...rest);
}

export const pathsOverlap = (a: string, b: string) =>
  a === b || a.startsWith(b + path.sep) || b.startsWith(a + path.sep);

export function isIpv4Loopback(address: string): boolean {
  return address.startsWith('127.') && isIPv4(address);
}

export function isLoopbackPeer(address: string | undefined): boolean {
  return address === '::1' || isIpv4Loopback((address ?? '').replace(/^::ffff:/i, ''));
}

/**
 * Refuses overlapping directories BEFORE the hub creates anything (BEZ-02): what the UI/Vite can serve
 * must never include case files or the token.
 */
export function assertUiDirectoriesSafe(options: {
  serveUi: boolean; dev: boolean; packageRoot: string; workspaceDir: string; uiDir: string; stateDir: string;
}): void {
  const { serveUi, dev, packageRoot, workspaceDir, uiDir, stateDir } = options;
  if (serveUi && dev) {
    const root = resolveReal(packageRoot);
    const workspaceReal = resolveReal(workspaceDir);
    if (root === workspaceReal || root.startsWith(workspaceReal + path.sep) || pathsOverlap(workspaceReal, path.join(root, 'public'))) {
      throw new Error(
        `Odmowa startu w trybie --dev: katalog roboczy „${workspaceReal}” nakłada się na katalog pakietu „${root}” ` +
        'lub jego katalog public/ (sprawdzono po realpath); Vite mógłby wydać pliki spraw.'
      );
    }
  } else if (serveUi) {
    const ui = resolveReal(uiDir);
    for (const [other, what, risk] of [
      [resolveReal(workspaceDir), 'katalog roboczy', 'pliki spraw'],
      [resolveReal(stateDir), 'katalog stanu huba', 'token i pliki odnajdywania'],
    ] as const) {
      if (pathsOverlap(ui, other)) {
        throw new Error(
          `Odmowa startu: katalog interfejsu „${ui}” i ${what} „${other}” nakładają się (jeden zawiera drugi, sprawdzono po realpath); ${risk} mogłyby zostać wydane przez HTTP.`
        );
      }
    }
  }
}

/**
 * PR5: the Folio window renders the document from the .docx bytes and the snapshot, never from `model.blocks` or
 * `model.comments` (only the legacy `sheet` view does), so it may ask for a model without them (~75% of the payload).
 * Returns a shallow copy: the hub's live model is never mutated.
 */
export function slimModelForFolio(model: DocumentModel): DocumentModel {
  return { ...model, blocks: [], comments: [], blocksOmitted: true };
}

export const isDocumentModel = (value: unknown): value is DocumentModel =>
  !!value && typeof value === 'object' && Array.isArray((value as { blocks?: unknown }).blocks) && typeof (value as { docId?: unknown }).docId === 'string';

/**
 * P3000: the Folio window never reads `snapshot.anchors` (one entry per paragraph, ~90% of a large snapshot) nor
 * `storyAnchors`; those serve agents (inspect_document) and the `sheet` view. A window that asks for a slim snapshot
 * gets a shallow copy with `anchors: []`, no `storyAnchors` and `anchorsOmitted: true`; everything else (tracked
 * changes, comments, export lists, warnings, docRevision) is kept as is. The hub's snapshot is never mutated.
 */
export function slimSnapshotForFolio<T extends Pick<DocumentSnapshot, 'anchors'>>(snapshot: T): T {
  const { storyAnchors: _storyAnchors, ...rest } = snapshot as T & { storyAnchors?: unknown };
  // QA R4: the ids alone, in document order (~10 B a paragraph), give the cards the paragraph's real place.
  const anchorOrder = (snapshot.anchors as Array<{ anchorId: string }>).map((anchor) => anchor.anchorId);
  return { ...rest, anchors: [], anchorsOmitted: true, anchorOrder } as unknown as T;
}

export const isDocumentSnapshot = (value: unknown): value is DocumentSnapshot =>
  !!value && typeof value === 'object' && Array.isArray((value as { anchors?: unknown }).anchors)
  && Array.isArray((value as { trackedChanges?: unknown }).trackedChanges) && typeof (value as { docId?: unknown }).docId === 'string';

export interface SlimOptions {
  /** PR5: `model` without blocks/comments. */
  model: boolean;
  /** P3000: `snapshot` without anchors/storyAnchors. */
  snapshot: boolean;
}

const slimHolder = (holder: Record<string, unknown>, options: SlimOptions): Record<string, unknown> => {
  let out = holder;
  if (options.model && isDocumentModel(holder.model)) out = { ...out, model: slimModelForFolio(holder.model) };
  if (options.snapshot && isDocumentSnapshot(holder.snapshot)) out = { ...out, snapshot: slimSnapshotForFolio(holder.snapshot) };
  return out;
};

/**
 * PR5: copy of an HTTP answer with its `model` (top-level or `active.model`) slimmed; P3000: with `snapshot`
 * (top-level or `active.snapshot`) slimmed as well when asked. Anything else is returned as is.
 */
export function slimResponseBody(body: unknown, options: SlimOptions = { model: true, snapshot: false }): unknown {
  if (!body || typeof body !== 'object' || Array.isArray(body)) return body;
  let out = slimHolder(body as Record<string, unknown>, options);
  const active = out.active as Record<string, unknown> | null | undefined;
  if (active && typeof active === 'object' && !Array.isArray(active)) {
    const slimActive = slimHolder(active, options);
    if (slimActive !== active) out = { ...out, active: slimActive };
  }
  return out;
}

export interface HostOriginGuards {
  isAllowedHost: (value: string | undefined) => boolean;
  isAllowedOrigin: (value: string | undefined) => boolean;
}

export function createHostOriginGuards(listenAddress: string, getPort: () => number): HostOriginGuards {
  const allowedHosts = new Set(['localhost', listenAddress === '::1' ? '[::1]' : listenAddress]);
  const isAllowedHost = (value: string | undefined) =>
    [...allowedHosts].some((hostname) => value === `${hostname}:${getPort()}`);
  const isAllowedOrigin = (value: string | undefined) =>
    value?.startsWith('http://') === true && isAllowedHost(value.slice('http://'.length));
  return { isAllowedHost, isAllowedOrigin };
}

/** Installs the Host check, the `/api` Origin check (+ slim-model answers) and the loopback-only auth endpoints guard. */
export function installApiGuards(app: express.Express, guards: HostOriginGuards): void {
  app.use((req, res, next) => {
    if (!guards.isAllowedHost(req.headers.host)) {
      res.status(403).json({ error: 'Nagłówek Host nie wskazuje lokalnego Huba.' });
      return;
    }
    next();
  });
  app.use('/api', (req, res, next) => {
    if (req.path === '/auth/bootstrap') res.setHeader('Cache-Control', 'no-store');
    if (req.headers.origin !== undefined && !guards.isAllowedOrigin(req.headers.origin)) {
      res.status(403).json({ error: 'Nagłówek Origin nie wskazuje lokalnego Huba.' });
      return;
    }
    // PR5: a Folio window asks (`X-Trop-Model: slim`) for answers whose `model` carries no blocks/comments;
    // P3000: and (`X-Trop-Snapshot: slim`) whose `snapshot` carries no anchors.
    const options: SlimOptions = { model: req.headers['x-trop-model'] === 'slim', snapshot: req.headers['x-trop-snapshot'] === 'slim' };
    if (options.model || options.snapshot) {
      const json = res.json.bind(res);
      res.json = (body?: unknown) => json(slimResponseBody(body, options));
    }
    next();
  });
}

export function installAuthLoopbackGuard(app: express.Express): void {
  app.use(['/api/auth/bootstrap', '/api/auth/exchange'], (req, res, next) => {
    if (!isLoopbackPeer(req.socket.remoteAddress)) {
      res.status(403).json({ error: 'Uwierzytelnianie wymaga połączenia z adresu lokalnego (loopback).' });
      return;
    }
    next();
  });
}
