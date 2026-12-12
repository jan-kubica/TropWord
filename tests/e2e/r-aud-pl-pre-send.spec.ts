/**
 * R-AUD-PL browser E2E test (synthetic fixtures only):
 * - Opens a synthetic Polish contract with leftover placeholders, confusable legal term pairs,
 *   Polish typography issues, broken/inactive hyperlinks, and plain-text URLs.
 * - Verifies the "Audyt prawniczy" tab shows the "Przed wysłaniem" category filter chip,
 *   renders Polish findings with "Dlaczego:" explanations, jumps to the paragraph on click,
 *   and keeps single-letter orphan NBSP checks off by default until opted in.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { test, expect } from '@playwright/test';
import { api, startHub } from './hub';
import { buildPreSendAuditDocx } from '../helpers/r-aud-pl-fixtures';

test('R-AUD-PL: Audyt prawniczy shows Przed wysłaniem filter, Polish why, clickable anchors, and opt-in orphan spaces toggle', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-e2e-audpl-'));
  fs.writeFileSync(path.join(workspace, 'presend-e2e.docx'), await buildPreSendAuditDocx());

  const hub = await startHub([], { workspace });
  try {
    await api(hub, 'POST', '/api/documents/open', { filePath: 'presend-e2e.docx' });
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.getByText('UMOWA SYNTETYCZNA PRZED WYSŁANIEM').first()).toBeVisible({ timeout: 30_000 });

    // Switch to Audyt prawniczy tab
    await page.getByRole('tab', { name: /Audyt prawniczy/ }).click();

    // Category filter chip "Przed wysłaniem" is visible with positive count
    const preSendChip = page.getByTestId('audit-filter-pre_send');
    await expect(preSendChip).toBeVisible();
    await expect(preSendChip).toContainText(/Przed wysłaniem \(\d+\)/);

    // Click "Przed wysłaniem" filter
    await preSendChip.click();

    // All displayed findings belong to pre_send and include Polish "Dlaczego:" explanation
    const cards = page.locator('[data-audit-finding-id]');
    const initialCount = await cards.count();
    expect(initialCount).toBeGreaterThanOrEqual(10);
    await expect(cards.first()).toContainText('Dlaczego:');

    // Orphan spaces toggle is OFF by default and no orphan findings are shown
    const orphanToggle = page.getByTestId('audit-orphan-spaces-toggle');
    await expect(orphanToggle).not.toBeChecked();
    await expect(page.getByText('Brak twardych spacji po jednoliterowych wyrazach')).toHaveCount(0);

    // Clicking a pre-send finding keeps the UI responsive and triggers jump-to-anchor without error
    await expect(cards.first()).not.toContainText(/\bp_\d+/);
    await cards.first().click();
    // The jump highlights the target paragraph on the page for ~2 s (class on layout DOM only).
    await expect(page.locator('.layout-page .tw-para-jump').first()).toBeVisible({ timeout: 5_000 });

    // Opt in to orphan NBSP check -> re-runs audit and surfaces grouped orphan-space findings
    await orphanToggle.check();
    await expect(orphanToggle).toBeChecked();
    await expect(page.getByText(/Brak twardych spacji po jednoliterowych wyrazach/).first()).toBeVisible({ timeout: 15_000 });
    const countWithOrphans = await cards.count();
    expect(countWithOrphans).toBeGreaterThan(initialCount);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});
