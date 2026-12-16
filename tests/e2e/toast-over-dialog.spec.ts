/**
 * An info toast shown while a dialog is open must be seen: the toast is fixed to the window above the modals (it used
 * to sit inside the isolated workbench and painted below the dialog scrim, so after a bulk decision made in
 * "Eksportuj dla klienta" the lawyer could not see the result). Synthetic fixture only.
 */
import { test, expect } from '@playwright/test';
import { startHub } from './hub';
import { open } from './window-open';

test('a toast shown while the export dialog is open is visible above the dialog and clickable', async ({ page }) => {
  // The lawyer is Anna Nowak, so the fixture's three tracked changes by Jan Kowalski are the other side's.
  const hub = await startHub(['recenzja-lo'], { author: 'Anna Nowak' });
  try {
    await open(page, hub, 'recenzja-lo.docx', 'Termin płatności');
    await page.getByRole('button', { name: /Eksportuj dla klienta/ }).click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();

    // The clean version lists the other side's changes with a bulk decision per author; it ends in an info toast.
    await dialog.getByRole('radio', { name: /Wersja czysta/ }).check();
    await dialog.getByRole('button', { name: 'Przyjmij zmiany autora Jan Kowalski' }).click({ timeout: 15_000 });
    const toast = page.getByTestId('info-toast');
    await expect(toast).toBeVisible({ timeout: 30_000 });
    await expect(toast).toContainText(/Liczba przyjętych zmian: \d+ z \d+/);
    await expect(dialog).toBeVisible();

    // Not covered: the topmost element at the toast's centre belongs to the toast (not to the dialog's scrim), and a
    // trial click (which fails when another element would receive it) reaches the close button.
    const box = (await toast.boundingBox())!;
    expect(await page.evaluate(({ x, y }) => !!document.elementFromPoint(x, y)?.closest('[data-testid="info-toast"]'), { x: box.x + box.width / 2, y: box.y + box.height / 2 })).toBe(true);
    await toast.getByRole('button', { name: 'Zamknij komunikat' }).click({ trial: true });

    // Bottom-left of the window (QA-Grok P2-3: stays clear of centered modals and contract clauses).
    const viewport = page.viewportSize()!;
    expect(box.x).toBeLessThan(32);
    expect(box.y + box.height).toBeGreaterThan(viewport.height * 0.8);

    await toast.getByRole('button', { name: 'Zamknij komunikat' }).click();
    await expect(toast).toBeHidden();
    await expect(dialog).toBeVisible();
  } finally {
    await hub.stop();
  }
});
