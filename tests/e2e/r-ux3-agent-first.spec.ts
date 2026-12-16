/**
 * R-UX3 (Chromium): Agent-First UX & Visual Redesign (Steps 1 + 2 + 3).
 *
 * Verifies:
 * 1. Slim 48px single-line TopBar, unified `folio-save-status` in TopBar, Outline & Formatting collapsed by default,
 *    on-demand reveal via buttons and shortcuts (`Ctrl+\`, `Ctrl+Alt+R`), and `Własny projekt` auto-opening Formatting.
 * 2. 2-row non-wrapping Inspector header, collapsible `🔍` filter drawer (`/` shortcut + active dot), `⋯` panel menu,
 *    sticky bottom `bulk-accept-footer`, active vs inactive card actions, and zero-CLS floating `info-toast`.
 * 3. Floating Canvas Micro-Pill (`💬 N` comments proxy while toolbar collapsed, `👁` markup view toggle, `100%` zoom presets).
 * 4. `⌘K` / `Ctrl+K` Command Palette search & execution, and `⌘S` / `Ctrl+S` working-copy save shortcut.
 */
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub } from './hub';

async function openAndWait(page: Page, url: string) {
  await page.setViewportSize({ width: 1280, height: 800 });
  await page.goto(url);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({ timeout: 20_000 });
}

test('R-UX3: calm default layout, progressive disclosure, Canvas Micro-Pill, Command Palette, and zero-CLS info toast', async ({ page }) => {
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

    await openAndWait(page, hub.launchUrl);

    // 1. Slim 48px single-line TopBar, TropWord brand wordmark & unified status slot
    const headerBox = await page.locator('header').boundingBox();
    expect(headerBox).toBeTruthy();
    expect(Math.round(headerBox!.height)).toBe(48);
    await expect(page.locator('header').getByTestId('folio-save-status')).toBeVisible();

    const visibleLogo = page.locator('header img[alt="TropWord"]:visible');
    await expect(visibleLogo).toHaveCount(1);
    const logoNaturalWidth = await visibleLogo.evaluate((img) => (img as HTMLImageElement).naturalWidth);
    expect(logoNaturalWidth).toBeGreaterThan(0);

    // Zero horizontal overflow in TopBar even at 1024px, and at 830×900 narrow split-screen the inspector stays to the right of the A4 page (QA-Grok P1-2)
    await page.setViewportSize({ width: 1024, height: 800 });
    const headerOverflow1024 = await page.locator('header').evaluate(
      (el) => el.scrollWidth > el.clientWidth,
    );
    expect(headerOverflow1024).toBe(false);

    await page.setViewportSize({ width: 830, height: 900 });
    const folioBox830 = await page.getByTestId('folio-view').boundingBox();
    const inspectorBox830 = await page.getByTestId('inspector-panel').boundingBox();
    expect(folioBox830 && inspectorBox830).toBeTruthy();
    expect(inspectorBox830!.x).toBeGreaterThanOrEqual(folioBox830!.x + folioBox830!.width - 2);
    expect(Math.abs(inspectorBox830!.y - folioBox830!.y)).toBeLessThan(4);
    await page.setViewportSize({ width: 1280, height: 800 });

    // 2. Outline & Formatting toolbar are collapsed by default (0px toolbar height, bullet hint hidden)
    const outlineBtn = page.getByTestId('toggle-outline-btn');
    const formatBtn = page.getByTestId('toggle-formatting-btn');
    await expect(outlineBtn).toHaveAttribute('aria-pressed', 'false');
    await expect(formatBtn).toHaveAttribute('aria-pressed', 'false');
    await expect(page.getByTestId('folio-bullet-hint')).toHaveCount(0);

    const collapsedToolbarHeight = await page.locator('[data-folio-toolbar="true"]').evaluate(
      (el) => el.getBoundingClientRect().height,
    );
    expect(collapsedToolbarHeight).toBe(0);

    // Toggle Outline on/off via button and shortcut
    await outlineBtn.click();
    await expect(outlineBtn).toHaveAttribute('aria-pressed', 'true');
    await page.keyboard.press('Control+\\');
    await expect(outlineBtn).toHaveAttribute('aria-pressed', 'false');

    // Toggle Formatting toolbar open via button -> bullet hint & Pogrubienie appear, Canvas Micro-Pill hides (no duplicate zoom/comments)
    await formatBtn.click();
    await expect(formatBtn).toHaveAttribute('aria-pressed', 'true');
    await expect(page.getByTestId('folio-bullet-hint')).toBeVisible();
    await expect(page.getByTestId('folio-view').getByRole('button', { name: 'Pogrubienie' })).toBeVisible();
    await expect(page.getByTestId('canvas-micro-pill')).toHaveCount(0);

    // Collapse Formatting back via Ctrl+Alt+R -> Micro-Pill returns
    await page.keyboard.press('Control+Alt+r');
    await expect(formatBtn).toHaveAttribute('aria-pressed', 'false');
    await expect(page.getByTestId('folio-bullet-hint')).toHaveCount(0);
    await expect(page.getByTestId('canvas-micro-pill')).toBeVisible();

    // 3. Right Inspector: non-wrapping scope pill + stepper on one row, sticky bulk accept footer, active vs inactive cards
    const scopeGroup = page.getByRole('group', { name: 'Zakres przeglądu' });
    const scopeButtons = scopeGroup.getByRole('button');
    const firstBtnBox = await scopeButtons.nth(0).boundingBox();
    const lastBtnBox = await scopeButtons.nth(2).boundingBox();
    expect(firstBtnBox && lastBtnBox).toBeTruthy();
    expect(Math.abs(firstBtnBox!.y - lastBtnBox!.y)).toBeLessThan(3);

    await expect(page.getByTestId('bulk-accept-footer')).toBeVisible();
    await expect(page.getByTestId('bulk-accept-footer')).toContainText('Przyjmij zmiany Asystenta (2)');

    // Active card + inactive card both keep Przyjmij visible
    const cards = page.locator('[data-change-id]');
    await expect(cards).toHaveCount(2);
    await expect(cards.nth(0)).toHaveAttribute('data-selected', 'true');
    await expect(cards.nth(0).getByRole('button', { name: /Przyjmij/ })).toBeVisible();
    await expect(cards.nth(1)).toHaveAttribute('data-selected', 'false');
    await expect(cards.nth(1).getByRole('button', { name: /Przyjmij/ })).toBeVisible();

    // 4. `/` shortcut opens filter drawer and focuses search input; typing shows active filter dot; clicking 🔍 collapses drawer while keeping filter & dot
    await page.getByRole('tab', { name: /Zmiany/ }).focus();
    await page.keyboard.press('/');
    const searchInput = page.getByTestId('review-search-input');
    await expect(searchInput).toBeFocused();
    await searchInput.fill('archiwum');
    await expect(page.getByTestId('inspector-filter-active-dot')).toBeVisible();
    await expect(cards).toHaveCount(1);
    await page.getByTestId('inspector-filter-toggle').click();
    await expect(page.getByTestId('inspector-filter-drawer')).toHaveCount(0);
    await expect(page.getByTestId('inspector-filter-active-dot')).toBeVisible();
    await expect(cards).toHaveCount(1);
    await page.getByTestId('inspector-filter-toggle').click();
    await page.getByTestId('review-search-input').fill('');
    await expect(cards).toHaveCount(2);

    // 5. Floating Canvas Micro-Pill works while Formatting Toolbar is collapsed!
    const microPill = page.getByTestId('canvas-micro-pill');
    await expect(microPill).toBeVisible();

    // Comments proxy button opens Folio's margin comments sidebar even though formatting toolbar is closed
    const commentsBtn = page.getByTestId('canvas-comments-btn');
    await expect(commentsBtn).toHaveAttribute('aria-pressed', 'false');
    await commentsBtn.click();
    await expect(page.locator('.docx-comments-sidebar')).toBeVisible({ timeout: 10_000 });
    await expect(commentsBtn).toHaveAttribute('aria-pressed', 'true');
    await commentsBtn.click();
    await expect(page.locator('.docx-comments-sidebar')).toHaveCount(0, { timeout: 10_000 });

    // Markup View toggle switches between Wszystkie and Bez znaczników
    const markupBtn = page.getByTestId('canvas-markup-toggle');
    await expect(markupBtn).toContainText('Wszystkie');
    await markupBtn.click();
    await expect(markupBtn).toHaveAttribute('aria-pressed', 'true');
    await expect(markupBtn).toContainText('Bez znaczników');
    await markupBtn.click();
    await expect(markupBtn).toHaveAttribute('aria-pressed', 'false');

    // Zoom preset selector changes zoom cleanly
    const zoomBtn = page.getByTestId('canvas-zoom-btn');
    await expect(zoomBtn).toHaveText('100%');
    await zoomBtn.click();
    await page.getByRole('menuitemradio', { name: '115%' }).click();
    await expect(zoomBtn).toHaveText('115%');

    // 6. Ctrl+K Command Palette search & execute + Ctrl+S save working copy -> floating bottom-center toast with zero layout shift
    const folioTopBefore = (await page.getByTestId('folio-view').boundingBox())!.y;

    await page.keyboard.press('Control+k');
    const palette = page.getByTestId('command-palette-modal');
    await expect(palette).toBeVisible();
    const paletteInput = page.getByTestId('command-palette-input');
    await expect(paletteInput).toBeFocused();
    await paletteInput.fill('konspekt');
    await page.keyboard.press('Enter');
    await expect(palette).toBeHidden();
    await expect(outlineBtn).toHaveAttribute('aria-pressed', 'true');

    // Ctrl+S triggers save_working_copy and displays floating bottom-center info toast without shifting canvas or overlapping Micro-Pill
    await page.keyboard.press('Control+s');
    const toast = page.getByTestId('info-toast');
    await expect(toast).toBeVisible({ timeout: 15_000 });
    await expect(toast).toContainText('Zapisano kopię roboczą');
    const folioTopDuringToast = (await page.getByTestId('folio-view').boundingBox())!.y;
    expect(folioTopDuringToast).toBe(folioTopBefore);
    const toastBox = (await toast.boundingBox())!;
    const pillBox = (await microPill.boundingBox())!;
    const overlapX = Math.max(0, Math.min(toastBox.x + toastBox.width, pillBox.x + pillBox.width) - Math.max(toastBox.x, pillBox.x));
    const overlapY = Math.max(0, Math.min(toastBox.y + toastBox.height, pillBox.y + pillBox.height) - Math.max(toastBox.y, pillBox.y));
    expect(overlapX * overlapY).toBe(0);

    // 7. Switching to Własny projekt via Work Mode pill automatically opens Formatting toolbar, AND switching back while toolbar is open works cleanly
    await expect(formatBtn).toHaveAttribute('aria-pressed', 'false');
    await page.getByTestId('work-mode-pill').click();
    await page.getByRole('menuitemradio', { name: /Własny projekt/ }).click();
    await expect(page.getByTestId('work-mode-pill')).toContainText('Własny projekt');
    await expect(formatBtn).toHaveAttribute('aria-pressed', 'true');

    await page.getByTestId('work-mode-pill').click();
    const reviewItem = page.getByRole('menuitemradio', { name: /Recenzja umowy/ });
    await expect(reviewItem).toBeVisible();
    // Exact center hit-test: TopBar menu must paint cleanly above Folio's internal z-50 formatting toolbar
    const reviewBox = (await reviewItem.boundingBox())!;
    const hitInsideMenu = await page.evaluate(
      ({ x, y }) => {
        const hit = document.elementFromPoint(x, y);
        return Boolean(hit?.closest('[role="menuitemradio"]'));
      },
      { x: reviewBox.x + reviewBox.width / 2, y: reviewBox.y + reviewBox.height / 2 },
    );
    expect(hitInsideMenu).toBe(true);
    await reviewItem.click();
    await expect(page.getByTestId('work-mode-pill')).toContainText('Recenzja');

    // 8. Theme toggle (Trop animated Sun/Moon): switches data-theme dark <-> light, persists across reload,
    //    and keeps .layout-page authentic white paper (#ffffff) in dark mode!
    const themeBtn = page.getByTestId('theme-toggle-btn');
    await expect(themeBtn).toBeVisible();
    await themeBtn.click();
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
    await expect(themeBtn).toHaveAttribute('aria-label', 'Przełącz na jasny wygląd');

    const pageBgDark = await page.locator('.lexdocx-folio .layout-page').first().evaluate(
      (el) => getComputedStyle(el).backgroundColor,
    );
    expect(pageBgDark).toBe('rgb(255, 255, 255)');

    // Persist across reload
    await page.reload();
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
    const pageBgAfterReload = await page.locator('.lexdocx-folio .layout-page').first().evaluate(
      (el) => getComputedStyle(el).backgroundColor,
    );
    expect(pageBgAfterReload).toBe('rgb(255, 255, 255)');

    // Switch back to light
    await page.getByTestId('theme-toggle-btn').click();
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'light');
    await expect(page.getByTestId('theme-toggle-btn')).toHaveAttribute('aria-label', 'Przełącz na ciemny wygląd');

    // 9. Resizable right inspector splitter: keyboard ArrowLeft/ArrowRight + pointer drag + double-click reset
    const resizeHandle = page.getByTestId('inspector-resize-handle');
    const inspector = page.getByTestId('inspector-panel');
    await expect(resizeHandle).toBeVisible();
    const initialWidth = Math.round((await inspector.boundingBox())!.width);
    expect(initialWidth).toBe(344);

    // Keyboard resize (ArrowLeft widens right panel by 16px)
    await resizeHandle.focus();
    await page.keyboard.press('ArrowLeft');
    await expect(resizeHandle).toHaveAttribute('aria-valuenow', '360');
    expect(Math.round((await inspector.boundingBox())!.width)).toBe(360);

    // Pointer drag left by 40px widens panel further to ~400px
    const handleBox = (await resizeHandle.boundingBox())!;
    const cx = handleBox.x + handleBox.width / 2;
    const cy = handleBox.y + handleBox.height / 2;
    await page.mouse.move(cx, cy);
    await page.mouse.down();
    await page.mouse.move(cx - 40, cy, { steps: 5 });
    await page.mouse.up();
    const draggedWidth = Math.round((await inspector.boundingBox())!.width);
    expect(draggedWidth).toBeGreaterThanOrEqual(395);

    // Double-click resets width to default 344px
    await resizeHandle.dblclick();
    await expect(resizeHandle).toHaveAttribute('aria-valuenow', '344');
    expect(Math.round((await inspector.boundingBox())!.width)).toBe(344);
  } finally {
    await hub.stop();
  }
});
