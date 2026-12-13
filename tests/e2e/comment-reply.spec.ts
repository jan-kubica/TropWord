/**
 * The right-hand comment card takes a lawyer's reply. Synthetic fixture only.
 * Opens the window with the helper from tests/e2e/qa-r4-window.spec.ts (tests/e2e/window-open.ts).
 */
import { test, expect } from '@playwright/test';
import { startHub } from './hub';
import { open } from './window-open';

const REPLY = 'Dopisek z panelu: kara bez zmian.';

test('the lawyer types a reply on the comment card', async ({ page }) => {
  const hub = await startHub(['recenzja-lo']);
  try {
    await open(page, hub, 'recenzja-lo.docx', 'Termin płatności');
    const card = page.getByTestId('inspector-comment-card').filter({ hasText: 'Recenzent Testowy' });
    await expect(card).toBeVisible({ timeout: 15_000 });
    const input = card.getByTestId('comment-reply-input');
    await input.scrollIntoViewIfNeeded();
    await input.fill(REPLY);
    await input.press('Enter');
    await expect(card.getByTestId('comment-reply').filter({ hasText: REPLY })).toBeVisible({ timeout: 15_000 });
    await expect(card.getByText('r.pr. Jan Kowalski').last()).toBeVisible();
    await expect(card.getByText('Czy 10% to właściwa wysokość kary?')).toBeVisible();
  } finally {
    await hub.stop();
  }
});
