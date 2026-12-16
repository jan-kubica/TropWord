import { useCallback, useEffect, useRef, useState } from 'react';

const INSPECTOR_WIDTH_KEY = 'tropword:inspector-width';
export const INSPECTOR_WIDTH_DEFAULT = 344;
export const INSPECTOR_WIDTH_MIN = 320;
export const INSPECTOR_WIDTH_MAX = 560;
export const INSPECTOR_WIDTH_STEP = 16;

function clampInspectorWidth(value: number): number {
  const rounded = Math.round(value);
  if (!Number.isFinite(rounded)) return INSPECTOR_WIDTH_DEFAULT;
  return Math.min(INSPECTOR_WIDTH_MAX, Math.max(INSPECTOR_WIDTH_MIN, rounded));
}

function readInspectorWidth(): number {
  if (typeof window === 'undefined') return INSPECTOR_WIDTH_DEFAULT;
  try {
    const raw = window.localStorage.getItem(INSPECTOR_WIDTH_KEY);
    if (!raw) return INSPECTOR_WIDTH_DEFAULT;
    const parsed = Number(raw);
    return Number.isFinite(parsed) ? clampInspectorWidth(parsed) : INSPECTOR_WIDTH_DEFAULT;
  } catch {
    return INSPECTOR_WIDTH_DEFAULT;
  }
}

function saveInspectorWidth(width: number): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(INSPECTOR_WIDTH_KEY, String(width));
  } catch {
    // Ignore storage errors in private/restricted contexts.
  }
}

/** Right inspector (open state, width + drag resize), outline and formatting-bar toggles. */
export function useInspectorLayout() {
  const [sidebarOpen, setSidebarOpen] = useState<boolean>(() =>
    typeof window === 'undefined' ? true : window.innerWidth >= 768,
  );
  const [inspectorWidth, setInspectorWidth] = useState<number>(() => readInspectorWidth());
  const [isResizingInspector, setIsResizingInspector] = useState(false);
  const inspectorDragRef = useRef<{ startX: number; startWidth: number } | null>(null);
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [formattingOpen, setFormattingOpen] = useState(false);
  const sidebarOpenRef = useRef(sidebarOpen);
  sidebarOpenRef.current = sidebarOpen;

  const updateInspectorWidth = useCallback((nextWidth: number) => {
    const clamped = clampInspectorWidth(nextWidth);
    setInspectorWidth(clamped);
    saveInspectorWidth(clamped);
  }, []);

  const beginInspectorResize = useCallback((startX: number) => {
    inspectorDragRef.current = { startX, startWidth: inspectorWidth };
    setIsResizingInspector(true);
  }, [inspectorWidth]);

  useEffect(() => {
    if (!isResizingInspector) return;
    const prevUserSelect = document.body.style.userSelect;
    const prevCursor = document.body.style.cursor;
    document.body.style.userSelect = 'none';
    document.body.style.cursor = 'col-resize';

    const onPointerMove = (e: PointerEvent) => {
      const drag = inspectorDragRef.current;
      if (!drag) return;
      const delta = drag.startX - e.clientX;
      updateInspectorWidth(drag.startWidth + delta);
    };

    const finishDrag = () => {
      inspectorDragRef.current = null;
      setIsResizingInspector(false);
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', finishDrag);
    window.addEventListener('pointercancel', finishDrag);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', finishDrag);
      window.removeEventListener('pointercancel', finishDrag);
      document.body.style.userSelect = prevUserSelect;
      document.body.style.cursor = prevCursor;
    };
  }, [isResizingInspector, updateInspectorWidth]);

  return {
    sidebarOpen,
    setSidebarOpen,
    sidebarOpenRef,
    inspectorWidth,
    isResizingInspector,
    beginInspectorResize,
    updateInspectorWidth,
    outlineOpen,
    setOutlineOpen,
    formattingOpen,
    setFormattingOpen,
  };
}
