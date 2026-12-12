/**
 * QA P1-2 / P1-1 (synthetic fixtures only): the hub restarts on the same port while the folio window stays open.
 * The new hub process opens another document by itself and has no session of the one the window shows. The window
 * (no unsaved edits) reopens the same file, which restores the checkpoint .asystent.docx, says so, shows the
 * Assistant's paragraph made before the restart on the page and saves the next typed word without a raw
 * "Nie znaleziono otwartego dokumentu o ID …".
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub, type RunningHub } from './hub';

const FIXTURE = path.resolve(import.meta.dirname, '..', 'fixtures', 'edytor', 'umowa-lo.docx');
const savedStatus = (page: Page) => page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');

/** Types `word` at the end of the body paragraph that holds `anchorText` (caret set as in r3h-window.spec.ts). */
async function typeAfter(page: Page, anchorText: string, word: string) {
  const found = await page.evaluate((needle) => {
    const body = [...document.querySelectorAll('.ProseMirror')].sort((x, y) => y.querySelectorAll('p').length - x.querySelectorAll('p').length)[0];
    const p = [...body.querySelectorAll('p[data-para-id]')].find((el) => (el.textContent ?? '').includes(needle));
    if (!p) return false;
    (body as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    const range = document.createRange();
    range.setStart(last!, last!.length);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return true;
  }, anchorText);
  expect(found, `paragraph "${anchorText}"`).toBe(true);
  await page.keyboard.type(word);
}

function setup() {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-e2e-p12-'));
  fs.copyFileSync(FIXTURE, path.join(workspace, 'umowa-lo.docx'));
  // Sorts first: a starting hub opens it by itself, so the restarted hub has another document active.
  fs.copyFileSync(FIXTURE, path.join(workspace, 'aneks.docx'));
  const stateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-e2e-p12-state-'));
  return { workspace, stateDir };
}

test('QA P1-2: after a hub restart on the same port the window restores the document session by itself', async ({ page }) => {
  const { workspace, stateDir } = setup();
  let hub: RunningHub | null = await startHub([], { workspace, stateDir });
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx', mode: 'review' });
    await page.goto(hub.launchUrl);
    const view = page.getByTestId('folio-view');
    await expect(view).toHaveAttribute('data-doc-id', opened.docId, { timeout: 30_000 });

    const added = 'Akapit Asystenta sprzed restartu Huba.';
    const insert = await mcp<{ status: string; reason?: string }>(hub, 'propose_insert_paragraph', { docId: opened.docId, afterAnchorId: 'p_003', text: added, reason: 'Test QA P1-2.' });
    expect(insert.status, insert.reason).toBe('applied');
    await expect(view).toContainText(added, { timeout: 30_000 });

    const port = hub.port;
    await hub.stop();
    hub = await startHub([], { workspace, port, stateDir });
    const active = await api<{ active: { docId: string } | null; hubEpoch?: string }>(hub, 'GET', `/api/documents/active`);
    expect(active.active?.docId).not.toBe(opened.docId);
    expect(typeof active.hubEpoch).toBe('string');

    await expect(page.getByText('Połączono ponownie po restarcie Huba i przywrócono sesję dokumentu.')).toBeVisible({ timeout: 60_000 });
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-doc-id', opened.docId);
    await expect(page.getByTestId('folio-view')).toContainText(added, { timeout: 30_000 });
    await expect(page.getByTestId('hub-session-lost-banner')).toHaveCount(0);
    await expect(page.getByText(/Nie znaleziono otwartego dokumentu o ID/)).toHaveCount(0);

    // The next word typed by the lawyer is saved by the restarted hub (no 400/404, no 409).
    await typeAfter(page, 'Termin płatności', ' poporestarcie');
    await page.waitForTimeout(1500);
    await expect(savedStatus(page)).toBeVisible({ timeout: 30_000 });
    await expect(page.getByTestId('folio-conflict')).toHaveCount(0);
  } finally {
    await hub?.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
    fs.rmSync(stateDir, { recursive: true, force: true });
  }
});

test('QA P1-2: text typed while the hub was down is never overwritten after the restart: a clear banner instead', async ({ page }) => {
  const { workspace, stateDir } = setup();
  let hub: RunningHub | null = await startHub([], { workspace, stateDir });
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx', mode: 'review' });
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-doc-id', opened.docId, { timeout: 30_000 });
    await expect(savedStatus(page)).toBeVisible({ timeout: 30_000 });

    const port = hub.port;
    await hub.stop();
    hub = null;
    await typeAfter(page, 'Termin płatności', ' wpisanepodczasprzerwy');
    await page.waitForTimeout(2500); // the autosave fails: the hub is down
    hub = await startHub([], { workspace, port, stateDir });

    const banner = page.getByTestId('hub-session-lost-banner');
    await expect(banner).toBeVisible({ timeout: 60_000 });
    await expect(banner).toContainText('nie ma już otwartej sesji tego dokumentu');
    await expect(page.getByText(/Nie znaleziono (otwartego )?dokumentu/)).toHaveCount(0);
    await expect(page.getByTestId('folio-view')).toContainText('wpisanepodczasprzerwy');
    await expect(banner.getByRole('button', { name: 'Pobierz moją wersję z okna (.docx)' })).toBeVisible();
    // QA R2 NEW-1 / NEW-3: no duplicate download button or dead "Wczytaj wersję z Hubu" under hub-session-lost-banner,
    // and TopBar shows "Brak sesji w Hubie" instead of green "Zapisano".
    await expect(page.getByTestId('folio-conflict')).toHaveCount(0);
    await expect(page.getByTestId('folio-save-status')).toContainText('Brak sesji w Hubie');

    // QA R3 P1: "Pobierz moją wersję z okna (.docx)" MUST download the unsaved window copy even when the hub stopped
    // before the lawyer's very first edit (dynamic save modules preloaded while hub was reachable).
    const downloadPromise = page.waitForEvent('download', { timeout: 15_000 });
    await banner.getByRole('button', { name: 'Pobierz moją wersję z okna (.docx)' }).click();
    const download = await downloadPromise;
    const savedCopy = path.join(workspace, 'downloaded-r3.docx');
    await download.saveAs(savedCopy);
    expect(fs.statSync(savedCopy).size).toBeGreaterThan(1000);
    await expect(page.getByText(/Okno nie ma wersji do pobrania/)).toHaveCount(0);

    // An explicit reopen asks first (the window's text would be lost) and then restores the session.
    let asked = '';
    page.once('dialog', (dialog) => { asked = dialog.message(); void dialog.accept(); });
    await banner.getByRole('button', { name: 'Otwórz dokument ponownie' }).click();
    await expect(page.getByText('Połączono ponownie po restarcie Huba i przywrócono sesję dokumentu.')).toBeVisible({ timeout: 60_000 });
    expect(asked).toContain('Niezapisane poprawki z tego okna zostaną utracone');
    await expect(banner).toHaveCount(0);
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-doc-id', opened.docId);
  } finally {
    await hub?.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
    fs.rmSync(stateDir, { recursive: true, force: true });
  }
});

test('QA R2 NEW-3: file removed on disk before hub restart shows honest banner and "Brak sesji w Hubie" (never green Zapisano)', async ({ page }) => {
  const { workspace, stateDir } = setup();
  let hub: RunningHub | null = await startHub([], { workspace, stateDir });
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx', mode: 'review' });
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-doc-id', opened.docId, { timeout: 30_000 });
    await expect(savedStatus(page)).toBeVisible({ timeout: 30_000 });

    const port = hub.port;
    await hub.stop();
    hub = null;
    fs.rmSync(path.join(workspace, 'umowa-lo.docx'));
    hub = await startHub([], { workspace, port, stateDir });

    const banner = page.getByTestId('hub-session-lost-banner');
    await expect(banner).toBeVisible({ timeout: 60_000 });
    await expect(banner).toContainText('W tym oknie nie ma niezapisanych poprawek');
    await expect(banner).not.toContainText('Twoje poprawki z okna nie zostały zapisane');
    await expect(page.getByTestId('folio-save-status')).toContainText('Brak sesji w Hubie');
    await expect(savedStatus(page)).toHaveCount(0);
    await expect(page.getByTestId('folio-conflict')).toHaveCount(0);
  } finally {
    await hub?.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
    fs.rmSync(stateDir, { recursive: true, force: true });
  }
});
