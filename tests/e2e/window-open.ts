/** Opens a workspace file in the Folio window. Shared by the window specs (first used in qa-r4-window.spec.ts). */
import { expect, type Page } from '@playwright/test';
import { api, type RunningHub } from './hub';

export async function open(page: Page, hub: RunningHub, file: string, marker: string): Promise<string> {
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: file })).docId;
  await expect(page.locator('.ProseMirror').getByText(marker).first()).toBeAttached({ timeout: 30_000 });
  return docId;
}
