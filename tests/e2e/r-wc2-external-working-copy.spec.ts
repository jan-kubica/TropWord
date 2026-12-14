/**
 * R-WC2 (Chromium): Opening a document whose `X.asystent.docx` was modified and renumbered
 * externally between hub sessions (like WordCraft saving it) surfaces the Polish warning banner
 * in the window (`external-working-copy-warning`), keeps `verifications` and `reason` attached
 * to the right change by content fingerprint, and never moves them onto a plain change.
 */
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from '../../src/hub/hub-service';
import type { CitationVerification } from '../../src/core/types';
import { startHub, type RunningHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');

const VERIFIED_ART_471: CitationVerification = {
  citation: { kind: 'act', text: 'art. 471 k.c.' },
  checks: [
    { check: 'register', registry: 'ELI', status: 'found' },
    { check: 'in_force', status: 'in_force' },
  ],
  words: 'art. 471 k.c. — obowiązuje (ELI).',
};

async function renumberRevisionIdsLikeWordCraft(docxBytes: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(docxBytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  let seq = 0;
  const nextXml = xml.replace(
    /(<w:(?:ins|del|moveFrom|moveTo)\b[^>]*?\bw:id=")([^"]+)(")/g,
    (_m, prefix: string, _oldId: string, suffix: string) => `${prefix}${++seq}${suffix}`,
  );
  zip.file('word/document.xml', nextXml);
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('R-WC2 window displays Polish warning banner on externally edited X.asystent.docx and keeps verifications on the right change', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rwc2-e2e-'));
  const origBytes = fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'recenzja-lo.docx'));
  fs.writeFileSync(path.join(workspace, 'recenzja-lo.docx'), origBytes);

  // Session 1: create X.asystent.docx + X.asystent.session.json with 3 Assistant changes (one carrying verifications).
  const firstHub = new LexDocxHubService(workspace, 'r.pr. Jan Kowalski');
  const opened = await firstHub.openDocument('recenzja-lo.docx', 'review');
  const target = opened.snapshot.anchors.find((a) => !a.hasTrackedChanges && a.visibleText.trim().length > 10)!;
  const firstWord = target.visibleText.trim().split(/\s+/)[0];

  const editReason = 'Podstawa odszkodowania z art. 471 k.c.';
  const plainReason = 'Klauzula porządkowa bez cytowań.';

  await firstHub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: target.anchorId,
    oldText: firstWord,
    occurrence: 1,
    newText: `${firstWord} zmodyfikowane`,
    reason: editReason,
    legalBasis: ['art. 471 k.c.'],
    verifications: [VERIFIED_ART_471],
  });
  const inserted = (await firstHub.executeMcpTool('propose_insert_paragraph', {
    docId: opened.docId,
    afterAnchorId: target.anchorId,
    text: 'Klauzula porządkowa numer jeden bez cytowań.',
    reason: plainReason,
  })) as { anchorId?: string };
  await firstHub.executeMcpTool('propose_insert_paragraph', {
    docId: opened.docId,
    afterAnchorId: inserted.anchorId ?? target.anchorId,
    text: 'Klauzula porządkowa numer dwa bez cytowań.',
    reason: 'Druga klauzula porządkowa.',
  });
  await firstHub.close();

  // Simulate WordCraft saving X.asystent.docx between hub sessions (sequential w:id renumbering 1..N).
  const workingPath = path.join(workspace, 'recenzja-lo.asystent.docx');
  fs.writeFileSync(workingPath, await renumberRevisionIdsLikeWordCraft(fs.readFileSync(workingPath)));

  // Session 2: launch a fresh Hub on a non-3000 port and open the window.
  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    const warningBanner = page.getByTestId('external-working-copy-warning');
    await expect(warningBanner).toBeVisible({ timeout: 15_000 });
    await expect(warningBanner).toContainText('recenzja-lo.asystent.docx');
    await expect(warningBanner).toContainText('workingSha256');
    await expect(warningBanner).toContainText('jednoznacznie dopasowano 3');

    // Verify the right panel shows edit #1's reason + verification on the right card, NOT on the plain clause card.
    const editCard = page.locator('[data-change-id]').filter({ hasText: 'zmodyfikowane' }).first();
    await expect(editCard).toBeVisible();
    await expect(editCard).toContainText(editReason);
    await expect(editCard).toContainText('art. 471 k.c. — obowiązuje (ELI).');

    const plainCard = page.locator('[data-change-id]').filter({ hasText: 'numer jeden bez cytowań' }).first();
    await expect(plainCard).toBeVisible();
    await expect(plainCard).toContainText(plainReason);
    await expect(plainCard).not.toContainText('art. 471 k.c.');
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});
