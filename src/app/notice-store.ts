// External store for the transient toast/banner. Lives outside React state so that `notify(...)` never re-renders
// `App`, `FolioDocumentView` or `InspectorPanel`; only `NoticeHost` subscribes to it.

export interface NoticeAction {
  label: string;
  onClick: () => void;
}

export interface NoticeBanner {
  id: number;
  kind: 'info' | 'error';
  message: string;
  action?: NoticeAction;
}

let current: NoticeBanner | null = null;
let nextNoticeId = 0;
const listeners = new Set<() => void>();

function emit(): void {
  for (const listener of Array.from(listeners)) listener();
}

function set(next: NoticeBanner | null): void {
  if (next === current) return;
  current = next;
  emit();
}

export function subscribeNotice(listener: () => void): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}

export function getNoticeSnapshot(): NoticeBanner | null {
  return current;
}

export function pushNotice(message: string, kind: 'info' | 'error' = 'info', action?: NoticeAction): number {
  nextNoticeId = Math.max(nextNoticeId + 1, Date.now());
  const id = nextNoticeId;
  set({ id, kind, message, ...(action ? { action } : {}) });
  setTimeout(() => {
    if (current?.id === id) set(null);
  }, kind === 'error' ? 7000 : action ? 6000 : 3500);
  return id;
}

export function dismissNotice(): void {
  set(null);
}

/** Keeps the current notice unless `shouldDismiss` says to drop it (the functional-update form of the old setNotice). */
export function dismissNoticeIf(shouldDismiss: (notice: NoticeBanner) => boolean): void {
  if (current && shouldDismiss(current)) set(null);
}

/** Test helper: forget the current notice and all subscribers. */
export function resetNoticeStoreForTests(): void {
  current = null;
  listeners.clear();
}
