/**
 * R-UX4 (Chromium): Stage 3 Polish (#1a, #1b, #3, #4).
 *
 * Verifies:
 * 1. #1a Active Change Highlight on A4 canvas (`active-revision-style`), updates on J/K without stealing focus to `.ProseMirror`.
 * 2. #1b Clicking a tracked change on the A4 page selects its matching card in InspectorPanel (switching scope to Wszystkie for foreign changes),
 *    shows `editor-focus-hint`, keeps `A` guarded while `.ProseMirror` has focus, and blurs `.ProseMirror` on `Escape` so `A` accepts cleanly.
 * 3. #3 After resolving all Assistant changes, `review-handoff-card` appears with exact Audit count and working Audit / Export hand-off buttons.
 * 4. #4 `ExportClientModal` starts with `export-comment-threads-details` collapsed (`0 z N — pozostają wewnętrzne`), auto-expands when
 *    "Dołącz komentarze Asystenta" is checked, and shows "Wysyłasz N z N komentarzy".
 */
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub } from './hub';

async function openAndWait(page: Page, url: string) {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto(url);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({ timeout: 20_000 });
}

test('Stage 3 Polish (#1a, #1b, #3, #4): active canvas highlight, click-to-select + Escape-to-review, calm hand-off card, and ExportClientModal comments <details>', async ({ page }) => {
  const hub = await startHub(['recenzja-lo']);
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'recenzja-lo.docx' });
    const docId = opened.docId;
    const snap = await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId });

    // Create 2 Assistant edits + 2 Assistant comments so every Stage 3 flow is exercised end-to-end
    const pay = snap.anchors.find((a) => a.visibleText.includes('14 dni'));
    expect(pay).toBeTruthy();
    const edit1 = await mcp<{ status: string; changeId?: string; reason?: string }>(hub, 'propose_edit', {
      docId,
      anchorId: pay!.anchorId,
      oldText: '14 dni',
      newText: '21 dni',
      reason: 'Wydłużenie terminu płatności.',
    });
    expect(edit1.status, edit1.reason).toBe('applied');

    const copy = snap.anchors.find((a) => a.visibleText.includes('dwóch'));
    expect(copy).toBeTruthy();
    const edit2 = await mcp<{ status: string; changeId?: string; reason?: string }>(hub, 'propose_edit', {
      docId,
      anchorId: copy!.anchorId,
      oldText: 'dwóch',
      newText: 'trzech',
      reason: 'Dodatkowy egzemplarz dla archiwum.',
    });
    expect(edit2.status, edit2.reason).toBe('applied');

    const defect = snap.anchors.find((a) => a.visibleText.includes('usunięcia wad'));
    expect(defect).toBeTruthy();
    await mcp(hub, 'propose_comment', {
      docId,
      anchorId: defect!.anchorId,
      quote: 'usunięcia wad',
      body: 'Notatka wewnętrzna 1: zweryfikować termin usunięcia wad.',
      category: 'risk',
    });
    await mcp(hub, 'propose_comment', {
      docId,
      anchorId: pay!.anchorId,
      quote: 'dni',
      body: 'Notatka wewnętrzna 2: uzgodnić termin z działem finansowym.',
      category: 'question',
    });

    const fullSnap = await mcp<{
      trackedChanges: Array<{ changeId: string; author: string; revisionIds?: number[] }>;
    }>(hub, 'inspect_document', { docId });
    const assistantChanges = fullSnap.trackedChanges.filter((c) => c.author === 'Asystent');
    expect(assistantChanges).toHaveLength(2);
    expect(assistantChanges[0]!.revisionIds?.length).toBeGreaterThanOrEqual(1);
    expect(assistantChanges[1]!.revisionIds?.length).toBeGreaterThanOrEqual(1);

    const revIds1 = assistantChanges[0]!.revisionIds!;
    const revIds2 = assistantChanges[1]!.revisionIds!;

    await openAndWait(page, hub.launchUrl);
    const cards = page.locator('[data-change-id]');
    await expect(cards).toHaveCount(2, { timeout: 15_000 });

    // --- #1a: Active card injects active-revision-style targeting the change's data-revision-id on the A4 page ---
    const styleEl = page.getByTestId('active-revision-style');
    await expect(styleEl).toHaveCount(1);
    const css1 = await styleEl.textContent();
    expect(css1).toContain(`[data-revision-id="${revIds1[0]}"]`);
    expect(css1).toContain('outline: 1.5px solid var(--s-chk)');

    // Verify the target element on the A4 canvas actually receives the solid outline
    // (Chromium snaps 1.5px outlines to 1px on 1x DPR displays and keeps 1.5px on Retina/2x).
    const outlineStyle1 = await page
      .locator(`.lexdocx-folio .layout-page .layout-page-content [data-revision-id="${revIds1[0]}"]`)
      .first()
      .evaluate((el) => {
        const cs = getComputedStyle(el);
        return { style: cs.outlineStyle, width: Number.parseFloat(cs.outlineWidth) };
      });
    expect(outlineStyle1.style).toBe('solid');
    expect(outlineStyle1.width).toBeGreaterThanOrEqual(1);
    expect(outlineStyle1.width).toBeLessThanOrEqual(2);

    // Pressing J moves selection to change 2, updates active-revision-style, and NEVER steals focus to .ProseMirror
    await page.keyboard.press('j');
    await expect(page.getByTestId('active-change-counter')).toHaveText('2 / 2');
    await expect
      .poll(async () => (await styleEl.textContent()) ?? '')
      .toContain(`[data-revision-id="${revIds2[0]}"]`);
    await page.waitForTimeout(250);
    const inPmAfterJ = await page.evaluate(() => Boolean(document.activeElement?.closest?.('.ProseMirror')));
    expect(inPmAfterJ).toBe(false);

    // Pressing K returns to change 1 cleanly
    await page.keyboard.press('k');
    await expect(page.getByTestId('active-change-counter')).toHaveText('1 / 2');
    await expect
      .poll(async () => (await styleEl.textContent()) ?? '')
      .toContain(`[data-revision-id="${revIds1[0]}"]`);

    // --- #1b: Clicking a tracked change on the A4 page selects its matching card in InspectorPanel ---
    const secondRevOnPage = page
      .locator(`.lexdocx-folio .layout-page .layout-page-content [data-revision-id="${revIds2[0]}"]`)
      .first();
    await expect(secondRevOnPage).toBeVisible();
    await secondRevOnPage.click();

    await expect(page.locator(`[data-change-id="${assistantChanges[1]!.changeId}"]`)).toHaveAttribute(
      'data-selected',
      'true',
    );
    await expect(page.getByTestId('active-change-counter')).toHaveText('2 / 2');

    // Focusing the editor via page click displays the calm editor-focus-hint on the active card
    await expect(page.getByTestId('editor-focus-hint')).toBeVisible();
    await expect(page.getByTestId('editor-focus-hint')).toContainText('Esc');

    // Pressing 'a' while focus is inside .ProseMirror stays guarded (change count stays 2)
    await page.keyboard.press('a');
    await page.waitForTimeout(250);
    await expect(cards).toHaveCount(2);

    // Pressing Escape blurs .ProseMirror and hides editor-focus-hint
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('editor-focus-hint')).toHaveCount(0);
    const inPmAfterEsc = await page.evaluate(() => Boolean(document.activeElement?.closest?.('.ProseMirror')));
    expect(inPmAfterEsc).toBe(false);

    // Now pressing 'A' accepts the selected change cleanly!
    await page.keyboard.press('A');
    await expect(cards).toHaveCount(1, { timeout: 15_000 });

    // Accept the remaining Assistant change -> #3 Hand-off Card appears!
    await page.keyboard.press('A');
    await expect(cards).toHaveCount(0, { timeout: 15_000 });

    // --- #3: Calm Trop "Gotowe -> Audyt -> Eksport" Hand-Off Card ---
    const handoffCard = page.getByTestId('review-handoff-card');
    await expect(handoffCard).toBeVisible();

    // Exact actionable audit count matches the Audyt tab badge
    const auditTabLabel = (await page.getByRole('tab', { name: /Audyt prawniczy/ }).getAttribute('aria-label')) ?? '';
    const auditCountMatch = /\((\d+)\)/.exec(auditTabLabel);
    expect(auditCountMatch).toBeTruthy();
    const expectedAuditCount = Number(auditCountMatch![1]);
    if (expectedAuditCount > 0) {
      await expect(handoffCard).toContainText(`Do sprawdzenia w audycie: ${expectedAuditCount}`);
    } else {
      await expect(handoffCard).toContainText('Brak błędów i uwag do oceny');
    }

    // "Otwórz audyt" button switches to the Audyt tab
    await handoffCard.getByRole('button', { name: 'Otwórz audyt' }).click();
    await expect(page.getByRole('tab', { name: /Audyt prawniczy/ })).toHaveAttribute('aria-selected', 'true');

    // Switch back to Zmiany and click "Eksportuj dla klienta" directly from the hand-off card
    await page.getByRole('tab', { name: /Zmiany/ }).click();
    await expect(handoffCard).toBeVisible();
    const handoffExportBtn = handoffCard.getByTestId('handoff-export-btn');
    await expect(handoffExportBtn).toHaveText('Eksportuj dla klienta');
    await handoffExportBtn.click();

    // --- #4: ExportClientModal de-densified comments <details> ---
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();

    const details = dialog.getByTestId('export-comment-threads-details');
    await expect(details).toBeVisible({ timeout: 15_000 });
    await expect(details).not.toHaveAttribute('open', '');
    await expect(details.locator('summary')).toContainText('0 z 2 — pozostają wewnętrzne');

    // Checking "Dołącz komentarze Asystenta" auto-expands <details> and updates summary to "Wysyłasz 2 z 2 komentarzy"
    await dialog.locator('#include-assistant-comments').check();
    await expect(details).toHaveAttribute('open', '');
    await expect(details.locator('summary')).toContainText('Wysyłasz 2 z 2 komentarzy');
  } finally {
    await hub.stop();
  }
});
