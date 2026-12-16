import { test, expect } from '@playwright/test';
import path from 'node:path';
import { startHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');

test('Empty workspace shows onboarding actions, handles broken upload cleanly, and creates a new document', async ({ page }) => {
  const hub = await startHub([]);
  try {
    await page.goto(hub.launchUrl);

    // Must land on empty-workspace welcome screen, NOT a dead-end session error.
    await expect(page.getByTestId('empty-workspace-screen')).toBeVisible();
    await expect(page.getByRole('heading', { name: 'Katalog roboczy jest pusty' })).toBeVisible();
    await expect(page.getByTestId('empty-new-doc-btn')).toBeVisible();
    await expect(page.getByTestId('empty-upload-doc-btn')).toBeVisible();

    // Uploading a corrupted .docx shows a clean Polish inline error without leaving the screen.
    await page.getByTestId('empty-upload-input').setInputFiles({
      name: 'Uszkodzony.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from('to nie jest plik zip'),
    });
    await expect(page.getByTestId('empty-workspace-error')).toContainText('nie został zapisany');

    // Creating a new document from a Legal Design v0 template opens the editor directly.
    await page.getByTestId('empty-new-doc-btn').click();
    await expect(page.getByTestId('new-document-modal')).toBeVisible();
    await page.getByTestId('new-doc-submit').click();

    await expect(page.getByTestId('new-document-modal')).toHaveCount(0);
    await expect(page.getByTestId('empty-workspace-screen')).toHaveCount(0);
    await expect(page.getByRole('textbox', { name: 'Document content' })).toBeVisible({ timeout: 20_000 });
  } finally {
    await hub.stop();
  }
});

test('Empty workspace allows uploading a valid .docx directly into the editor', async ({ page }) => {
  const hub = await startHub([]);
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('empty-workspace-screen')).toBeVisible();

    const sampleFixture = path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx');
    await page.getByTestId('empty-upload-input').setInputFiles(sampleFixture);

    await expect(page.getByTestId('empty-workspace-screen')).toHaveCount(0);
    await expect(page.getByRole('textbox', { name: 'Document content' })).toBeVisible({ timeout: 20_000 });
  } finally {
    await hub.stop();
  }
});
