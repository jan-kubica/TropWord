/**
 * Pure CSS builder for right-margin violet task badges (`#1`, `#2`, stacked `1·2`) on Folio's A4 canvas.
 *
 * Strictly paint-only (`::after`, `position: absolute`, `pointer-events: none`):
 * - NEVER uses `::before` (Folio owns left-margin review bar `::before`).
 * - NEVER changes paragraph box metrics or mutates ProseMirror DOM.
 * - Excludes headers/footers/footnotes (`FOLIO_NON_BODY_SELECTOR`) and hides in `@media print`.
 */
import type { LawyerInstructionView } from '../core/types';
import { FOLIO_NON_BODY_SELECTOR } from './active-revision-style';

const PARA_HEX_RE = /^[0-9A-F]{8}$/i;

function extractHex(stableId: string): string | null {
  const hex = stableId.trim().replace(/^pid_/i, '').toUpperCase();
  return PARA_HEX_RE.test(hex) ? hex : null;
}

function formatBadgeLabel(seqs: readonly number[]): string {
  if (seqs.length === 1) return `#${seqs[0]}`;
  const shown = seqs.slice(0, 3).join('·');
  return seqs.length > 3 ? `${shown}…` : shown;
}

export function buildTaskMarkerCss(
  tasks?: readonly Pick<LawyerInstructionView, 'seq' | 'status' | 'stableIds' | 'mergedIntoStableId'>[],
): string {
  if (!tasks || tasks.length === 0) return '';

  const active = tasks.filter((task) => task.status === 'open' || task.status === 'proposed');
  if (active.length === 0) return '';

  const primaryByHex = new Map<string, number[]>();
  const secondaryHexes = new Set<string>();

  for (const task of active) {
    if (!Number.isInteger(task.seq) || task.seq <= 0) continue;
    const rawIds = task.mergedIntoStableId ? [task.mergedIntoStableId] : task.stableIds;
    const hexes = rawIds.map(extractHex).filter((hex): hex is string => Boolean(hex));
    if (hexes.length === 0) continue;
    const first = hexes[0]!;
    const list = primaryByHex.get(first) ?? [];
    if (!list.includes(task.seq)) list.push(task.seq);
    primaryByHex.set(first, list);
    for (let i = 1; i < hexes.length; i += 1) {
      secondaryHexes.add(hexes[i]!);
    }
  }

  if (primaryByHex.size === 0 && secondaryHexes.size === 0) return '';

  const rules: string[] = [];

  for (const [hex, seqs] of primaryByHex) {
    const label = formatBadgeLabel([...seqs].sort((a, b) => a - b));
    rules.push(
      [
        `.lexdocx-folio .layout-page .layout-page-content .layout-paragraph[data-para-id="${hex}" i]::after {`,
        `  content: "${label}";`,
        '  position: absolute;',
        '  top: 0;',
        '  right: -22px;',
        '  min-width: 18px;',
        '  height: 16px;',
        '  padding: 0 4px;',
        '  border-radius: 9999px;',
        '  background: var(--tw-task);',
        '  color: var(--tw-on-task, #ffffff);',
        '  font-family: var(--mono, ui-monospace, monospace);',
        '  font-size: 9px;',
        '  font-weight: 600;',
        '  line-height: 16px;',
        '  text-align: center;',
        '  white-space: nowrap;',
        '  pointer-events: none;',
        '  z-index: 2;',
        '}',
      ].join('\n'),
    );
  }

  const secondaryOnly = [...secondaryHexes].filter((hex) => !primaryByHex.has(hex));
  if (secondaryOnly.length > 0) {
    const selectors = secondaryOnly.map(
      (hex) => `.lexdocx-folio .layout-page .layout-page-content .layout-paragraph[data-para-id="${hex}" i]::after`,
    );
    rules.push(
      [
        `${selectors.join(',\n')} {`,
        '  content: "";',
        '  position: absolute;',
        '  top: 2px;',
        '  bottom: 2px;',
        '  right: -16px;',
        '  width: 2px;',
        '  border-radius: 1px;',
        '  background: var(--tw-task);',
        '  opacity: 0.65;',
        '  pointer-events: none;',
        '  z-index: 2;',
        '}',
      ].join('\n'),
    );
  }

  rules.push(
    `.lexdocx-folio .layout-page :is(${FOLIO_NON_BODY_SELECTOR}) .layout-paragraph[data-para-id]::after {\n  content: none !important;\n}`,
  );
  rules.push(
    `@media print {\n  .lexdocx-folio .layout-page .layout-paragraph[data-para-id]::after {\n    content: none !important;\n  }\n}`,
  );

  return rules.join('\n');
}
