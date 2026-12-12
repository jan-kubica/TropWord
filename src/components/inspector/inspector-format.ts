import { polishCount } from '../../core/polish';
import type { DocumentSnapshot, LegalAuditReport, VerificationCheck } from '../../core/types';

/**
 * The audit report with the opt-in orphan-space (twarde spacje) findings hidden unless the check is on,
 * so the checkbox, the list and every counter always agree.
 */
export function withOrphanSpaceVisibility(audit: LegalAuditReport, includeOrphanSpaces: boolean): LegalAuditReport {
  if (includeOrphanSpaces) return audit;
  const hidden = audit.findings.filter((f) => f.ruleId === 'typography_orphans').length;
  if (hidden === 0) return audit;
  return {
    ...audit,
    findings: audit.findings.filter((f) => f.ruleId !== 'typography_orphans'),
    summary: {
      ...audit.summary,
      total: Math.max(0, audit.summary.total - hidden),
      ...(audit.summary.preSend !== undefined ? { preSend: Math.max(0, audit.summary.preSend - hidden) } : {}),
    },
  };
}

/** Who the open changes that block the clean export belong to. */
export type CleanExportBlockKind = 'foreign' | 'own' | 'mixed';

export function cleanExportBlockedLabel(kind: CleanExportBlockKind): string {
  if (kind === 'own') return 'Eksport czysty zablokowany (nierozstrzygnięte zmiany własne)';
  if (kind === 'mixed') return 'Eksport czysty zablokowany (zmiany innych autorów i nierozstrzygnięte zmiany własne)';
  return 'Eksport czysty zablokowany (zmiany innych autorów)';
}

export function formatCheckBadge(check: VerificationCheck): string {
  if (check.check === 'register') return `${check.registry}: ${check.status}`;
  if (check.check === 'quotation') return `cytat: ${check.status}`;
  if (check.check === 'in_force') return `obowiązywanie: ${check.status}`;
  return 'Nierozpoznany rodzaj sprawdzenia.';
}

export interface ReviewHandoffExportInfo {
  ready: boolean;
  clientExportBlockers?: readonly string[];
  cleanExportBlockers?: readonly string[];
  openVerificationFlags: number;
  hiddenText?: DocumentSnapshot['hiddenText'];
  missingFonts?: DocumentSnapshot['missingFonts'];
}

/** Notices shown in the "Eksport" step of the calm review hand-off card. */
export function buildHandoffExportNotices(
  exportInfo: ReviewHandoffExportInfo | undefined,
  auditOpenVerificationFlags: number | undefined,
  cleanBlockedByChange: boolean | CleanExportBlockKind,
): string[] {
  const notices: string[] = [];
  const clientBlockers = exportInfo?.clientExportBlockers ?? [];
  const cleanBlockers = exportInfo?.cleanExportBlockers ?? [];
  const openFlags = exportInfo?.openVerificationFlags ?? auditOpenVerificationFlags ?? 0;
  const hiddenMsg = exportInfo?.hiddenText?.message;
  const nonHiddenClientBlockers = hiddenMsg
    ? clientBlockers.filter((msg) => msg !== hiddenMsg)
    : clientBlockers;
  if (nonHiddenClientBlockers.length > 0) {
    notices.push('Eksport dla drugiej strony zablokowany');
  }
  if (cleanBlockedByChange) {
    notices.push(cleanExportBlockedLabel(cleanBlockedByChange === true ? 'foreign' : cleanBlockedByChange));
  } else if (cleanBlockers.length > 0 && (!hiddenMsg || cleanBlockers.some((msg) => msg !== hiddenMsg))) {
    notices.push('Eksport czysty zablokowany');
  }
  if (openFlags > 0) {
    notices.push(`Wymaga potwierdzenia: do sprawdzenia (${openFlags})`);
  }
  if (exportInfo?.hiddenText) {
    notices.push(`Ukryty tekst w dokumencie (${exportInfo.hiddenText.places})`);
  }
  if ((exportInfo?.missingFonts?.length ?? 0) > 0) {
    notices.push(`Czcionki spoza zestawu PDF (${exportInfo!.missingFonts!.length})`);
  }
  return notices;
}

/**
 * Honest wording for the changes that remain after the Assistant's were resolved: the lawyer's own changes
 * are never called "changes of other authors".
 */
export function describeRemainingChanges(counts: { own: number; foreign: number }): { summary: string; hint: string } {
  const { own, foreign } = counts;
  const foreignText = polishCount(foreign, 'zmiana innego autora', 'zmiany innych autorów', 'zmian innych autorów');
  const ownText = polishCount(own, 'własna zmiana', 'własne zmiany', 'własnych zmian');
  if (own > 0 && foreign > 0) {
    return {
      summary: `${foreignText} i ${ownText}`,
      hint: 'Wybierz „Wszystkie”, aby zobaczyć zmiany pozostałych autorów i własne.',
    };
  }
  if (own > 0) {
    return { summary: ownText, hint: 'Wybierz „Wszystkie”, aby zobaczyć własne zmiany.' };
  }
  return { summary: foreignText, hint: 'Wybierz „Wszystkie”, aby zobaczyć zmiany pozostałych autorów.' };
}
