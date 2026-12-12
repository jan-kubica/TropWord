/** Temporary jump highlight of a paragraph on the page: a CSS class on the layout DOM, never a ProseMirror transaction. */
export const PARA_JUMP_CLASS = 'tw-para-jump';
export const PARA_JUMP_MS = 2000;

const esc = (id: string) => id.replace(/["\\]/g, '\\$&');

/**
 * Finds `[data-para-id]` under `root` (retrying a few frames while the scroll mounts the page) and flashes it.
 * Returns a cancel function. Pure DOM; does not touch the editor state, so the document stays clean.
 */
export function flashParagraph(root: ParentNode | null, paraId: string, opts: { win?: Window; attempts?: number } = {}): () => void {
  const win = opts.win ?? (typeof window !== 'undefined' ? window : undefined);
  if (!root || !paraId || !win) return () => undefined;
  let cancelled = false;
  let timer: number | undefined;
  let left = opts.attempts ?? 20;
  const find = () => {
    const all = Array.from(root.querySelectorAll<HTMLElement>(`[data-para-id="${esc(paraId)}"]`));
    return all.find((el) => !!el.closest('.layout-page-content')) ?? all[0] ?? null;
  };
  const tryOnce = () => {
    if (cancelled) return;
    const el = find();
    if (!el) {
      if (--left > 0) win.requestAnimationFrame(tryOnce);
      return;
    }
    el.classList.remove(PARA_JUMP_CLASS);
    void el.offsetWidth; // restart the animation on repeated jumps
    el.classList.add(PARA_JUMP_CLASS);
    timer = win.setTimeout(() => el.classList.remove(PARA_JUMP_CLASS), PARA_JUMP_MS);
  };
  win.requestAnimationFrame(tryOnce);
  return () => {
    cancelled = true;
    if (timer !== undefined) win.clearTimeout(timer);
  };
}
