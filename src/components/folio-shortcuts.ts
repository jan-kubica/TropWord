/**
 * Pure shortcut predicate shared by Folio's input choke point and unit tests.
 * Shortcuts belonging to TropWord are never treated as typed document edits.
 * Includes `⌘⇧.` / `Ctrl+Shift+.` (`code === 'Period'`) for "Zleć Asystentowi". Never binds `⌘⇧L`.
 */
export function isFolioAppShortcut(
  event: Pick<KeyboardEvent, 'metaKey' | 'ctrlKey' | 'altKey' | 'shiftKey' | 'key' | 'code'>,
): boolean {
  if (!event.metaKey && !event.ctrlKey) return false;
  const lower = event.key.toLowerCase();
  return (
    lower === 'c'
    || lower === 'k'
    || lower === 's'
    || event.key === '\\'
    || event.code === 'Backslash'
    || (event.altKey && (lower === 'r' || event.code === 'KeyR'))
    || (event.shiftKey && !event.altKey && (event.code === 'Period' || event.key === '.' || event.key === '>'))
  );
}

/**
 * Returns true when `⌘⇧.` ("Zleć Asystentowi") must stay idle because focus sits in a form field
 * (e.g. Inspector search input, comment reply box) or a contenteditable outside the Folio body editor.
 */
export function shouldIgnoreAssignShortcutElement(
  el: { tagName?: string; isContentEditable?: boolean } | null,
  insideEditor: boolean,
): boolean {
  if (!el) return false;
  const tag = (el.tagName ?? '').toUpperCase();
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return true;
  if (el.isContentEditable && !insideEditor) return true;
  return false;
}
