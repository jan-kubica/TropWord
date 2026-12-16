/**
 * R-UX1 browser e2e tests (synthetic fixtures only):
 * - Auto-advance and keyboard shortcuts (J/K navigation, A accept -> advances to next, R reject -> advances to next, ? help modal, empty state when done);
 * - Shortcut guard: typing inside ProseMirror document text or search input never triggers review shortcuts;
 * - Search, author filter, "Do sprawdzenia" filter (Assistant proposals + unhandled audit findings), and auto-advance localStorage persistence.
 */
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub } from './hub';

async function openAndWait(page: Page, launchUrl: string) {
  await page.goto(launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
}

test('R-UX1: pressing A accepts the selected Assistant change and auto-advances to the next; shortcuts are guarded in document text', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' });
    const docId = opened.docId;
    const snap = await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId });

    const targets = [
      ['14 dni', '14 dni', '21 dni', 'Zmiana 1: dłuższy termin płatności.'],
      ['każdy dzień', 'każdy dzień', 'każdy rozpoczęty dzień', 'Zmiana 2: doprecyzowanie kary umownej.'],
      ['dwóch', 'dwóch', 'trzech', 'Zmiana 3: dodatkowy egzemplarz umowy.'],
    ] as const;

    for (const [needle, oldText, newText, reason] of targets) {
      const anchor = snap.anchors.find((a) => a.visibleText.includes(needle));
      expect(anchor, `anchor for ${needle}`).toBeTruthy();
      const res = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', {
        docId,
        anchorId: anchor!.anchorId,
        oldText,
        newText,
        reason,
      });
      expect(res.status, res.reason).toBe('applied');
    }

    await openAndWait(page, hub.launchUrl);

    const cards = page.locator('[data-change-id]');
    await expect(cards).toHaveCount(3, { timeout: 15_000 });

    // Auto-advance checkbox is checked by default (inside Inspector ⋯ menu)
    await page.getByTestId('inspector-more-btn').click();
    await expect(page.getByTestId('auto-advance-toggle')).toBeChecked();
    await page.keyboard.press('Escape');

    // First change is initially selected
    const firstId = await cards.nth(0).getAttribute('data-change-id');
    const secondId = await cards.nth(1).getAttribute('data-change-id');
    const thirdId = await cards.nth(2).getAttribute('data-change-id');
    expect(firstId).toBeTruthy();
    expect(secondId).toBeTruthy();
    expect(thirdId).toBeTruthy();

    await expect(page.locator(`[data-change-id="${firstId}"]`)).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('active-change-counter')).toHaveText('1 / 3');

    // Guard check: while focus is inside the document editor (.ProseMirror), pressing 'a' must NOT accept any change
    await page.evaluate(() => {
      const pm = document.querySelector('.ProseMirror') as HTMLElement | null;
      pm?.focus();
    });
    await page.keyboard.press('a');
    await page.waitForTimeout(300);
    await expect(cards).toHaveCount(3);
    await expect(page.locator(`[data-change-id="${firstId}"]`)).toHaveAttribute('data-selected', 'true');

    // Move focus back to the inspector panel (non-input button)
    await page.getByRole('tab', { name: /Zmiany/ }).focus();

    // '?' opens shortcuts help modal and Escape closes it
    await page.keyboard.press('?');
    await expect(page.getByTestId('shortcuts-help-modal')).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('shortcuts-help-modal')).toBeHidden();

    // J / K navigation moves selection between cards
    await page.keyboard.press('j');
    await expect(page.locator(`[data-change-id="${secondId}"]`)).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('active-change-counter')).toHaveText('2 / 3');
    await page.keyboard.press('k');
    await expect(page.locator(`[data-change-id="${firstId}"]`)).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('active-change-counter')).toHaveText('1 / 3');

    // Press A -> accepts change 1 and auto-advances selection to change 2
    await page.keyboard.press('A');
    await expect(cards).toHaveCount(2, { timeout: 15_000 });
    await expect(page.locator(`[data-change-id="${secondId}"]`)).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('active-change-counter')).toHaveText('1 / 2');

    // Press R -> rejects change 2 and auto-advances selection to change 3
    await page.keyboard.press('R');
    await expect(cards).toHaveCount(1, { timeout: 15_000 });
    await expect(page.locator(`[data-change-id="${thirdId}"]`)).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('active-change-counter')).toHaveText('1 / 1');

    // Press A -> accepts the last change -> existing empty state is shown
    await page.keyboard.press('A');
    await expect(cards).toHaveCount(0, { timeout: 15_000 });
    // QA R4 P0: accepted (approved) changes stay tracked for the client, so the panel says no open Assistant changes are left.
    await expect(page.getByText(/Brak otwartych (propozycji zmian|zmian Asystenta)/)).toBeVisible();
  } finally {
    await hub.stop();
  }
});

test('R-UX1: search, author filter, Do sprawdzenia scope, and auto-advance persistence', async ({ page }) => {
  const hub = await startHub(['recenzja-lo']);
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'recenzja-lo.docx' });
    const docId = opened.docId;
    const snap = await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId });

    const pay = snap.anchors.find((a) => a.visibleText.includes('14 dni'));
    expect(pay).toBeTruthy();
    await mcp(hub, 'propose_edit', {
      docId,
      anchorId: pay!.anchorId,
      oldText: '14 dni',
      newText: '21 dni',
      reason: 'Wydłużenie terminu płatności.',
      legalBasis: ['art. 488 § 1 k.c.'],
    });

    const copy = snap.anchors.find((a) => a.visibleText.includes('dwóch'));
    expect(copy).toBeTruthy();
    await mcp(hub, 'propose_edit', {
      docId,
      anchorId: copy!.anchorId,
      oldText: 'dwóch',
      newText: 'trzech',
      reason: 'Dodatkowy egzemplarz dla archiwum.',
    });

    const defect = snap.anchors.find((a) => a.visibleText.includes('usunięcia wad'));
    expect(defect).toBeTruthy();
    await mcp(hub, 'propose_comment', {
      docId,
      anchorId: defect!.anchorId,
      quote: 'usunięcia wad',
      body: 'Doprecyzować procedurę odbioru poprawek.',
      category: 'risk',
    });

    await openAndWait(page, hub.launchUrl);
    await expect(page.locator('[data-change-id]')).toHaveCount(2, { timeout: 15_000 });
    const commentCards = page.getByTestId('inspector-comment-card');
    // Under Asystent scope, only Assistant comments appear (counterparty comment does not leak into Asystent).
    await expect(commentCards).toHaveCount(1);
    await expect(page.getByText('Doprecyzować procedurę odbioru poprawek.')).toBeVisible();

    // Open filter drawer via 🔍 toggle; typing letters including a/r/j/k into search input filters without triggering shortcuts
    await page.getByTestId('inspector-filter-toggle').click();
    const searchInput = page.getByTestId('review-search-input');
    await searchInput.fill('archiwum');
    await expect(searchInput).toHaveValue('archiwum');
    await expect(page.locator('[data-change-id]')).toHaveCount(1);
    await expect(page.getByText('Dodatkowy egzemplarz dla archiwum.')).toBeVisible();
    await expect(commentCards).toHaveCount(0);

    // Search over comments
    await searchInput.fill('odbioru');
    await expect(commentCards).toHaveCount(1);
    await expect(page.getByText('Doprecyzować procedurę odbioru poprawek.')).toBeVisible();
    await searchInput.fill('');

    // Author filter narrows comments & changes to the chosen author
    await page.getByTestId('review-author-filter').click();
    await page.getByRole('menuitemradio', { name: 'Recenzent Testowy' }).click();
    await expect(commentCards).toHaveCount(1);
    await expect(page.getByText('Czy 10% to właściwa wysokość kary?')).toBeVisible();

    // "Do sprawdzenia" (Uwaga) shows strictly flagged/blocked changes & comments — ZERO audit rows leaking into Zmiany
    await page.getByTestId('filter-needs-attention').click();
    await expect(page.getByTestId('attention-audit-section')).toHaveCount(0);
    await expect(page.locator('[data-change-id]')).toHaveCount(1);
    await expect(page.getByText('Wydłużenie terminu płatności.')).toBeVisible();

    // Uncheck auto-advance (inside Inspector ⋯ menu) and verify it is remembered across reload
    await page.getByTestId('inspector-more-btn').click();
    const toggle = page.getByTestId('auto-advance-toggle');
    await expect(toggle).toBeChecked();
    await toggle.uncheck();
    await expect(toggle).not.toBeChecked();
    await page.reload();
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await page.getByTestId('inspector-more-btn').click();
    await expect(page.getByTestId('auto-advance-toggle')).not.toBeChecked();
  } finally {
    await hub.stop();
  }
});
