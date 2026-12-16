import { humanLocationLabel, useAnchorLabeler } from '../para-label';
import { ArrowUpRight, Scale } from 'lucide-react';
import type { AuditCheckType, LegalAuditFinding, LegalAuditOptions, LegalAuditReport } from '../../core/types';
import { formatCheckBadge } from './inspector-format';

interface AuditTabProps {
  audit: LegalAuditReport | null;
  allAuditFindings: LegalAuditFinding[];
  visibleFindings: LegalAuditFinding[];
  attentionAuditCount: number;
  auditFilter: 'all' | AuditCheckType;
  onChangeAuditFilter: (filter: 'all' | AuditCheckType) => void;
  auditOnlyNeedsAttention: boolean;
  onChangeAuditOnlyNeedsAttention: (value: boolean) => void;
  auditIncludeOrphanSpaces: boolean;
  onChangeAuditIncludeOrphanSpaces: (value: boolean) => void;
  onRunAudit: (options?: LegalAuditOptions) => void;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
}

/** Audit tab body: category pills, options, findings list. */
export function AuditTab({
  audit,
  allAuditFindings,
  visibleFindings,
  attentionAuditCount,
  auditFilter,
  onChangeAuditFilter,
  auditOnlyNeedsAttention,
  onChangeAuditOnlyNeedsAttention,
  auditIncludeOrphanSpaces,
  onChangeAuditIncludeOrphanSpaces,
  onRunAudit,
  onJumpToAnchor,
}: AuditTabProps) {
  const anchorLabel = useAnchorLabeler();
  return (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          {/* Slim Row 2: All 5 category pills always visible (clean 2-row wrap, zero off-screen clipping) + inline options */}
          <div className="shrink-0 px-3 py-2 bg-bar border-b border-rule space-y-1.5">
            <div className="flex flex-wrap items-center gap-1.5">
              {[
                { key: 'all', label: 'Wszystkie', count: audit?.summary.total ?? 0 },
                { key: 'definitions', label: 'Definicje', count: audit?.summary.definitions ?? 0 },
                { key: 'cross_refs', label: 'Odesłania', count: audit?.summary.crossRefs ?? 0 },
                { key: 'citations', label: 'Cytowania', count: audit?.summary.citations ?? 0 },
                {
                  key: 'pre_send',
                  label: 'Przed wysłaniem',
                  count:
                    audit?.summary.preSend ??
                    allAuditFindings.filter((f) => f.category === 'pre_send').length,
                },
              ].map((tab) => (
                <button
                  key={tab.key}
                  type="button"
                  data-testid={`audit-filter-${tab.key}`}
                  onClick={() => onChangeAuditFilter(tab.key as 'all' | AuditCheckType)}
                  className={`px-2 py-0.5 text-[11px] leading-4 font-medium rounded-full border transition-colors tabular-nums whitespace-nowrap focus-visible:outline-[1.5px] focus-visible:outline-offset-1 ${
                    auditFilter === tab.key
                      ? 'bg-primary text-on-primary border-primary'
                      : 'bg-paper text-muted border-rule hover:bg-surface hover:text-ink'
                  }`}
                >
                  {tab.label} ({tab.count})
                </button>
              ))}
            </div>

            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] text-muted">
              <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={auditOnlyNeedsAttention}
                  onChange={(e) => onChangeAuditOnlyNeedsAttention(e.target.checked)}
                  data-testid="audit-needs-attention-toggle"
                  className="w-3.5 h-3.5 rounded-ui accent-[var(--primary)] shrink-0"
                />
                <span>Tylko do sprawdzenia ({attentionAuditCount})</span>
              </label>

              <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={auditIncludeOrphanSpaces}
                  onChange={(e) => {
                    const next = e.target.checked;
                    onChangeAuditIncludeOrphanSpaces(next);
                    onRunAudit({ includeOrphanSpaces: next });
                  }}
                  data-testid="audit-orphan-spaces-toggle"
                  className="w-3.5 h-3.5 rounded-ui accent-[var(--primary)] shrink-0"
                />
                <span>Sprawdzaj spójniki (twarde spacje)</span>
              </label>
            </div>
          </div>

          <div className="flex-1 overflow-y-auto px-2.5 py-2 space-y-2">
            {/* ADR-043 factual cross-reference coverage sentence */}
            {audit?.crossRefSummary &&
              (auditFilter === 'all' || auditFilter === 'cross_refs') && (
                <div className="px-3 py-2 bg-surface border border-rule rounded-ui text-meta text-ink leading-relaxed">
                  <span className="font-medium text-heading">Odesłania: </span>
                  <span>{audit.crossRefSummary.summarySentence}</span>
                </div>
              )}

            {visibleFindings.length === 0 ? (
              <div className="px-4 py-10 text-center space-y-2">
                <Scale className="w-6 h-6 text-confirm mx-auto" aria-hidden="true" />
                <p className="text-ui font-medium text-heading">Brak wykrytych uwag</p>
                <p className="text-label text-muted">
                  W wybranej kategorii nie znaleziono niespójności w aktualnej rewizji dokumentu.
                </p>
              </div>
            ) : (
              visibleFindings.map((finding) => {
                // Trop status mapping: audit problem -> unc, gap/missing -> gap, check -> chk, neutral -> cli
                const isGap = Boolean(finding.isAutoNumberedUnchecked) || finding.id.startsWith('def_undef_');
                const isProblem = !isGap && finding.severity === 'error';
                const isCheck = !isGap && !isProblem && finding.severity === 'warning';

                const severityLabel = finding.isAutoNumberedUnchecked
                  ? 'Niesprawdzone · numeracja automatyczna'
                  : finding.severity === 'error'
                    ? 'Błąd'
                    : finding.severity === 'warning'
                      ? 'Ostrzeżenie'
                      : 'Informacja';

                const severityClass = isGap
                  ? 'text-gap'
                  : isProblem
                    ? 'text-danger'
                    : isCheck
                      ? 'text-check'
                      : 'text-neutral';

                const dotClass = isGap
                  ? 'bg-gap-dot'
                  : isProblem
                    ? 'bg-danger-dot'
                    : isCheck
                      ? 'bg-check-dot'
                      : 'bg-neutral-dot';

                return (
                  <button
                    key={finding.id}
                    type="button"
                    data-audit-finding-id={finding.id}
                    data-audit-category={finding.category}
                    onClick={() => onJumpToAnchor(finding.anchorId)}
                    className="w-full text-left px-3 py-2.5 border border-rule rounded-ui bg-paper hover:bg-surface transition-colors block"
                  >
                    <div className="flex items-center justify-between gap-2 text-meta">
                      <div className="flex items-center gap-1.5 min-w-0">
                        <span className={`trop-dot ${dotClass}`} aria-hidden="true" />
                        <span className={`font-medium shrink-0 ${severityClass}`}>
                          {severityLabel}
                        </span>
                        <span className="text-control" aria-hidden="true">
                          ·
                        </span>
                        <span className="font-mono text-muted truncate" title={humanLocationLabel(finding.locationLabel, finding.anchorId, anchorLabel)} data-anchor-id={finding.anchorId}>
                          {humanLocationLabel(finding.locationLabel, finding.anchorId, anchorLabel)}
                        </span>
                      </div>
                      <ArrowUpRight className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                    </div>

                    <p className="mt-1 text-label font-medium text-heading leading-snug">
                      {finding.title}
                    </p>
                    <p className="mt-0.5 text-meta text-muted leading-relaxed whitespace-break-spaces">
                      {finding.description}
                    </p>
                    {finding.why && (
                      <p className="mt-1 text-meta text-muted leading-relaxed">
                        <span className="font-medium text-ink">Dlaczego: </span>
                        {finding.why}
                      </p>
                    )}
                    {finding.excerpt && (
                      <p className="mt-1 text-meta text-muted doc-prose italic line-clamp-2">
                        {finding.excerpt}
                      </p>
                    )}
                    {finding.verification && finding.verification.checks.length > 0 && (
                      <p className="mt-1 font-mono text-meta text-muted">
                        {finding.verification.checks.map(formatCheckBadge).join(' · ')}
                      </p>
                    )}
                    {!finding.verification && finding.needsVerification && (
                      <p className="mt-1 inline-flex items-center gap-1.5 text-meta text-gap font-medium">
                        <span className="trop-dot bg-gap-dot" aria-hidden="true" />
                        <span>do sprawdzenia: nic nie sprawdzono</span>
                      </p>
                    )}
                  </button>
                );
              })
            )}
          </div>
        </div>
  );
}
