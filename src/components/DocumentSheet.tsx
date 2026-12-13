import { useEffect, useState } from 'react';
import { formatLocalDateTime } from './format-local-date';
import {
  Check,
  Eye,
  EyeOff,
  MessageSquare,
  Pencil,
  Plus,
  Send,
  Type,
  X,
} from 'lucide-react';
import type {
  CommentThread,
  DocumentBlock,
  DocumentModel,
  ParagraphBlock,
  ParagraphStyle,
  TextSegment,
} from '../core/types';
import { getNormalizedParagraphText } from '../core/anchor-validator';
import { inlineRevisionBlockMessage } from '../core/revision-authors';

interface DocumentSheetProps {
  model: DocumentModel;
  lawyerAuthor: string;
  highlightedAnchorId: string | null;
  activeChangeId: string | null;
  onSelectChange: (changeId: string | null) => void;
  onAcceptChange: (changeId: string) => void;
  onRejectChange: (changeId: string) => void;
  onManualEdit: (anchorId: string, newText: string) => Promise<boolean>;
  onInsertClause: (afterAnchorId: string, text: string, style: ParagraphStyle) => Promise<void>;
  onReplyComment: (commentId: string, body: string) => Promise<void | boolean>;
  onAddComment: (anchorId: string, quote: string, body: string) => Promise<void>;
  onResolveComment: (commentId: string, resolved: boolean) => Promise<void>;
  onApplyTypography: (scope: 'new_changes_only' | 'full_clean_no_track_changes') => Promise<void>;
}

export function DocumentSheet({
  model,
  lawyerAuthor,
  highlightedAnchorId,
  activeChangeId,
  onSelectChange,
  onAcceptChange,
  onRejectChange,
  onManualEdit,
  onInsertClause,
  onReplyComment,
  onAddComment,
  onResolveComment,
  onApplyTypography,
}: DocumentSheetProps) {
  const [showRedline, setShowRedline] = useState(true);
  const [editingAnchorId, setEditingAnchorId] = useState<string | null>(null);
  const [draftText, setDraftText] = useState('');
  const [savingEdit, setSavingEdit] = useState(false);

  const [expandedCommentAnchor, setExpandedCommentAnchor] = useState<string | null>(null);
  const [replyDrafts, setReplyDrafts] = useState<Record<string, string>>({});

  // Quick composer for adding a new clause or comment manually
  const [composerMode, setComposerMode] = useState<'none' | 'clause' | 'comment'>('none');
  const [composerAnchor, setComposerAnchor] = useState('');
  const [composerQuote, setComposerQuote] = useState('');
  const [composerText, setComposerText] = useState('');
  const [composerStyle, setComposerStyle] = useState<ParagraphStyle>('ListParagraph');
  const [composerBusy, setComposerBusy] = useState(false);

  // Scroll into view when highlightedAnchorId changes
  useEffect(() => {
    if (!highlightedAnchorId) return;
    const el = document.querySelector(`[data-anchor-id="${CSS.escape(highlightedAnchorId)}"]`);
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }, [highlightedAnchorId]);

  const startManualEdit = (para: ParagraphBlock) => {
    setEditingAnchorId(para.anchorId);
    setDraftText(getNormalizedParagraphText(para));
  };

  const commitManualEdit = async () => {
    if (!editingAnchorId) return;
    setSavingEdit(true);
    try {
      if (await onManualEdit(editingAnchorId, draftText)) setEditingAnchorId(null);
    } finally {
      setSavingEdit(false);
    }
  };

  const commentsByAnchor = new Map<string, CommentThread[]>();
  for (const c of model.comments) {
    const list = commentsByAnchor.get(c.anchorId) ?? [];
    list.push(c);
    commentsByAnchor.set(c.anchorId, list);
  }

  const topLevelParagraphs = model.blocks.filter(
    (b): b is ParagraphBlock => b.kind === 'paragraph'
  );

  const openClauseComposer = () => {
    const lastPara = topLevelParagraphs[topLevelParagraphs.length - 1];
    setComposerAnchor(lastPara?.anchorId || 'p_001');
    setComposerText('');
    setComposerStyle('ListParagraph');
    setComposerMode('clause');
  };

  const openCommentComposer = (anchorId?: string, defaultQuote?: string) => {
    const first = topLevelParagraphs[0];
    setComposerAnchor(anchorId || first?.anchorId || 'p_001');
    setComposerQuote(defaultQuote || '');
    setComposerText('');
    setComposerMode('comment');
  };

  const handleSubmitComposer = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!composerText.trim() || !composerAnchor) return;
    setComposerBusy(true);
    try {
      if (composerMode === 'clause') {
        await onInsertClause(composerAnchor, composerText.trim(), composerStyle);
      } else if (composerMode === 'comment') {
        await onAddComment(composerAnchor, composerQuote.trim(), composerText.trim());
      }
      setComposerMode('none');
      setComposerText('');
      setComposerQuote('');
    } finally {
      setComposerBusy(false);
    }
  };

  const renderSegments = (para: ParagraphBlock) => {
    return para.segments.map((seg: TextSegment) => {
      if (seg.type === 'text') {
        return <span key={seg.id}>{seg.text}</span>;
      }

      if (!showRedline) {
        if (seg.type === 'del') return null;
        return <span key={seg.id}>{seg.text}</span>;
      }

      const changeId = seg.changeId || seg.id;
      const isAssistant = seg.author === 'Asystent';
      const isSelected = activeChangeId === changeId;

      if (seg.type === 'del') {
        return (
          <del
            key={seg.id}
            onClick={(e) => {
              e.stopPropagation();
              onSelectChange(isSelected ? null : changeId);
            }}
            title={`Usunięcie (${seg.author || 'Asystent'})${seg.reason ? ` — ${seg.reason}` : ''}`}
            className={`cursor-pointer rounded-ui px-0.5 text-danger line-through decoration-danger transition-colors ${
              isSelected
                ? 'bg-danger-strong ring-1 ring-danger'
                : 'bg-danger-soft hover:bg-danger-strong'
            }`}
          >
            {seg.text}
          </del>
        );
      }

      return (
        <ins
          key={seg.id}
          onClick={(e) => {
            e.stopPropagation();
            onSelectChange(isSelected ? null : changeId);
          }}
          title={`Dodano (${seg.author || 'Asystent'})${seg.reason ? ` — ${seg.reason}` : ''}`}
          className={`cursor-pointer rounded-ui px-0.5 text-confirm underline decoration-confirm underline-offset-3 transition-colors ${
            isAssistant
              ? isSelected
                ? 'bg-confirm-strong ring-1 ring-confirm'
                : 'bg-confirm-soft hover:bg-confirm-strong'
              : isSelected
                ? 'bg-check-strong ring-1 ring-check'
                : 'bg-check-soft hover:bg-check-strong'
          }`}
        >
          {seg.text}
        </ins>
      );
    });
  };

  const renderParagraphInlineChangeBar = (para: ParagraphBlock) => {
    if (!activeChangeId) return null;
    const changes = para.segments.filter((s) => s.type !== 'text' && (s.changeId || s.id) === activeChangeId);
    const [match] = changes;
    if (!match) return null;
    const resolutionMessage = changes.map((change) => inlineRevisionBlockMessage(change, para.anchorId, lawyerAuthor)).find(Boolean);

    return (
      <div className="mt-2 mb-1 px-3 py-2 bg-surface border border-rule rounded-ui flex flex-wrap items-center justify-between gap-2 text-label font-sans">
        <div className="min-w-0 flex-1">
          <div className="flex items-center gap-2 text-muted">
            <span className="font-medium text-ink">{match.author || 'Asystent'}</span>
            <span aria-hidden="true">·</span>
            <span className="font-mono text-meta">{para.anchorId}</span>
            {match.needsVerification && (
              <>
                <span aria-hidden="true">·</span>
                <span className="text-check font-medium">do sprawdzenia</span>
              </>
            )}
          </div>
          {match.reason && <p className="text-muted mt-0.5 leading-snug">{match.reason}</p>}
        </div>
        {resolutionMessage ? (
          <p className="max-w-sm text-danger">{resolutionMessage}</p>
        ) : (
          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => onAcceptChange(activeChangeId)}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-label font-medium text-confirm bg-confirm-soft hover:bg-confirm-strong border border-confirm-strong rounded-ui transition-colors"
            >
              <Check className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Przyjmij</span>
            </button>
            <button
              type="button"
              onClick={() => onRejectChange(activeChangeId)}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-label font-medium text-danger bg-danger-soft hover:bg-danger-strong border border-danger-strong rounded-ui transition-colors"
            >
              <X className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Odrzuć</span>
            </button>
          </div>
        )}
      </div>
    );
  };

  const renderCommentThreads = (anchorId: string) => {
    const threads = commentsByAnchor.get(anchorId);
    if (!threads || threads.length === 0 || expandedCommentAnchor !== anchorId) return null;

    return (
      <div className="mt-2 mb-3 p-3 bg-surface border border-rule rounded-ui space-y-3 font-sans text-label">
        {threads.map((thread) => (
          <div key={thread.id} className="space-y-2">
            <div className="flex items-start justify-between gap-2">
              <div className="text-muted">
                <span className="font-medium text-ink">{thread.author}</span>
                <span className="mx-1.5 text-control" aria-hidden="true">
                  ·
                </span>
                <span>
                  {thread.category === 'risk'
                    ? 'Ryzyko'
                    : thread.category === 'question'
                      ? 'Pytanie'
                      : 'Redakcja'}
                </span>
                {thread.needsVerification && (
                  <>
                    <span className="mx-1.5 text-control" aria-hidden="true">
                      ·
                    </span>
                    <span className="text-check font-medium">do sprawdzenia</span>
                  </>
                )}
              </div>
              <button
                type="button"
                onClick={() => onResolveComment(thread.id, !thread.resolved)}
                className="text-meta font-medium text-muted hover:text-ink underline underline-offset-2"
              >
                {thread.resolved ? 'Wznów wątek' : 'Oznacz jako rozwiązany'}
              </button>
            </div>
            {thread.quote && (
              <p className="text-meta text-muted italic">„{thread.quote}”</p>
            )}
            <p className={`text-ink leading-relaxed ${thread.resolved ? 'line-through' : ''}`}>
              {thread.body}
            </p>

            {thread.replies.length > 0 && (
              <div className="pl-3 pt-1.5 border-t border-rule space-y-2">
                {thread.replies.map((reply) => (
                  <div key={reply.id} className="space-y-0.5">
                    <div className="text-meta text-muted">
                      <span className="font-medium text-ink">{reply.author}</span>
                      {reply.needsVerification && (
                        <>
                          <span className="mx-1.5 text-muted">·</span>
                          <span className="text-check font-medium">do sprawdzenia</span>
                        </>
                      )}
                    </div>
                    <p className="text-ink leading-relaxed">{reply.body}</p>
                  </div>
                ))}
              </div>
            )}

            <form
              onSubmit={async (e) => {
                e.preventDefault();
                const body = (replyDrafts[thread.id] || '').trim();
                if (!body) return;
                await onReplyComment(thread.id, body);
                setReplyDrafts((prev) => ({ ...prev, [thread.id]: '' }));
              }}
              className="flex items-center gap-2 pt-1"
            >
              <input
                type="text"
                aria-label={`Odpowiedz w wątku ${thread.author}`}
                placeholder="Dodaj odpowiedź w wątku…"
                value={replyDrafts[thread.id] || ''}
                onChange={(e) =>
                  setReplyDrafts((prev) => ({ ...prev, [thread.id]: e.target.value }))
                }
                className="flex-1 px-2.5 py-1.5 field text-label"
              />
              <button
                type="submit"
                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-label font-medium action-primary transition-colors"
              >
                <Send className="w-3 h-3" aria-hidden="true" />
                <span>Wyślij</span>
              </button>
            </form>
          </div>
        ))}
      </div>
    );
  };

  const renderParagraph = (para: ParagraphBlock, insideTable = false) => {
    const isEditing = editingAnchorId === para.anchorId;
    const isHighlighted = highlightedAnchorId === para.anchorId;
    const threads = commentsByAnchor.get(para.anchorId) ?? [];
    const openThreadsCount = threads.filter((t) => !t.resolved).length;

    const styleClass =
      para.style === 'Heading1'
        ? 'text-[19px] font-bold tracking-tight text-ink text-center pb-2'
        : para.style === 'Heading2'
          ? 'text-[15.5px] font-bold text-ink pt-4 pb-1'
          : para.style === 'ListParagraph'
            ? 'text-[15px] leading-[1.72] text-ink pl-5'
            : insideTable
              ? 'text-[13.5px] leading-[1.5] text-ink'
              : 'text-[15px] leading-[1.72] text-ink';

    return (
      <div
        key={para.anchorId}
        data-anchor-id={para.anchorId}
        className={`group relative transition-colors ${
          isHighlighted ? 'anchor-highlight-flash bg-selected' : ''
        } ${insideTable ? '' : 'py-1 -mx-2 px-2 rounded-ui'}`}
      >
        {/* Subtle left-margin anchor ID on desktop hover */}
        {!insideTable && (
          <span
            className="hidden xl:block absolute -left-14 top-1.5 w-12 text-right font-mono text-meta text-muted opacity-0 group-hover:opacity-100 select-none transition-opacity tabular-nums"
            title={`Kotwica MCP: ${para.anchorId}`}
          >
            {para.anchorId}
          </span>
        )}

        {isEditing ? (
          <div className="my-1 p-2.5 bg-surface border border-edge rounded-ui font-sans">
            <div className="flex items-center justify-between text-meta text-muted mb-1.5">
              <span>
                Edycja ręczna akapitu <code className="font-mono text-ink">{para.anchorId}</code>
              </span>
              <span>Zapis aktualizuje rewizję i kopię roboczą .asystent.docx</span>
            </div>
            <textarea
              aria-label={`Edytuj treść akapitu ${para.anchorId}`}
              value={draftText}
              onChange={(e) => setDraftText(e.target.value)}
              rows={Math.max(2, Math.min(7, Math.ceil(draftText.length / 80)))}
              onKeyDown={(e) => {
                if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                  e.preventDefault();
                  commitManualEdit();
                } else if (e.key === 'Escape') {
                  setEditingAnchorId(null);
                }
              }}
              className="w-full p-2 field text-ui doc-prose"
              autoFocus
            />
            <div className="mt-2 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setEditingAnchorId(null)}
                className="px-2.5 py-1 text-label font-medium text-muted hover:text-ink rounded-ui"
              >
                Anuluj
              </button>
              <button
                type="button"
                disabled={savingEdit}
                onClick={commitManualEdit}
                className="px-3 py-1 text-label font-medium action-primary"
              >
                {savingEdit ? 'Zapisywanie…' : 'Zapisz edycję'}
              </button>
            </div>
          </div>
        ) : (
          <div className="flex items-start justify-between gap-2">
            <p
              onDoubleClick={() => startManualEdit(para)}
              className={`doc-prose flex-1 min-w-0 ${styleClass}`}
              title="Kliknij dwukrotnie, aby edytować ręcznie"
            >
              {renderSegments(para)}
            </p>

            {/* Quiet hover affordances: Edit + Comment toggle */}
            <div className="flex items-center gap-1 shrink-0 pt-0.5">
              {threads.length > 0 && (
                <button
                  type="button"
                  onClick={() =>
                    setExpandedCommentAnchor((prev) =>
                      prev === para.anchorId ? null : para.anchorId
                    )
                  }
                  aria-label={`Komentarze do ${para.anchorId} (${threads.length})`}
                  className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui text-meta font-sans transition-colors ${
                    openThreadsCount > 0
                      ? 'text-check bg-check-soft hover:bg-check-strong'
                      : 'text-muted hover:bg-selected'
                  }`}
                >
                  <MessageSquare className="w-3 h-3" aria-hidden="true" />
                  <span className="tabular-nums">{threads.length}</span>
                </button>
              )}

              <button
                type="button"
                onClick={() => startManualEdit(para)}
                aria-label={`Edytuj ręcznie ${para.anchorId}`}
                title={`Edytuj ręcznie (${para.anchorId})`}
                className="p-1 text-muted hover:text-ink hover:bg-selected rounded-ui opacity-0 group-hover:opacity-100 focus:opacity-100 transition-opacity"
              >
                <Pencil className="w-3.5 h-3.5" aria-hidden="true" />
              </button>

              {!insideTable && (
                <button
                  type="button"
                  onClick={() => {
                    const plain = getNormalizedParagraphText(para);
                    openCommentComposer(para.anchorId, plain.slice(0, 40));
                  }}
                  aria-label={`Dodaj komentarz do ${para.anchorId}`}
                  title="Dodaj komentarz"
                  className="p-1 text-muted hover:text-ink hover:bg-selected rounded-ui opacity-0 group-hover:opacity-100 focus:opacity-100 transition-opacity"
                >
                  <MessageSquare className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              )}
            </div>
          </div>
        )}

        {renderParagraphInlineChangeBar(para)}
        {renderCommentThreads(para.anchorId)}
      </div>
    );
  };

  const renderBlock = (block: DocumentBlock) => {
    if (block.kind === 'paragraph') {
      return renderParagraph(block, false);
    }

    return (
      <div key={block.tableId} className="my-5 overflow-x-auto">
        {block.caption && (
          <div className="mb-1.5 flex items-center justify-between text-xs text-muted font-sans">
            <span className="font-medium text-ink">{block.caption}</span>
            <span className="font-mono text-meta text-muted">{block.tableId}</span>
          </div>
        )}
        <table className="w-full border-collapse border border-edge text-left">
          <tbody>
            {block.rows.map((row) => (
              <tr
                key={`${block.tableId}_r_${row.rowIndex}`}
                className={row.rowIndex === 0 ? 'bg-surface' : 'bg-paper'}
              >
                {row.cells.map((cell) => (
                  <td
                    key={cell.anchorId}
                    className={`border border-edge px-3 py-2 align-top tabular-nums ${
                      cell.isHeader ? 'font-semibold text-ink' : ''
                    }`}
                  >
                    {cell.paragraphs.map((p) => renderParagraph(p, true))}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
  };

  return (
    <main className="flex-1 min-w-0 flex flex-col overflow-hidden bg-surface">
      {/* Compact Document Utility Strip */}
      <div className="shrink-0 bg-surface border-b border-rule px-4 lg:px-6 py-2 flex flex-wrap items-center justify-between gap-3 text-label">
        <div className="flex items-center gap-2 flex-wrap">
          <button
            type="button"
            onClick={() => setShowRedline((v) => !v)}
            className={`inline-flex items-center gap-1.5 px-2.5 min-h-8 rounded-ui border text-label font-medium transition-colors whitespace-nowrap shrink-0 ${
              showRedline
                ? 'bg-selected border-edge text-ink hover:bg-rule'
                : 'bg-paper border-edge text-muted hover:bg-surface'
            }`}
          >
            {showRedline ? (
              <Eye className="w-3.5 h-3.5 text-ink" aria-hidden="true" />
            ) : (
              <EyeOff className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
            )}
            <span>{showRedline ? 'Widok: Śledzenie zmian' : 'Widok: Czysty podgląd'}</span>
          </button>

          <button
            type="button"
            onClick={openClauseComposer}
            className="inline-flex items-center gap-1.5 px-2.5 min-h-8 action-secondary font-medium transition-colors whitespace-nowrap shrink-0"
          >
            <Plus className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
            <span>Nowa klauzula</span>
          </button>

          <button
            type="button"
            onClick={() =>
              onApplyTypography(
                model.mode === 'review' ? 'new_changes_only' : 'full_clean_no_track_changes'
              )
            }
            className="inline-flex items-center gap-1.5 px-2.5 min-h-8 action-secondary font-medium transition-colors whitespace-nowrap shrink-0"
            title={
              model.mode === 'review'
                ? 'Stosuje polską typografię wyłącznie do nowo wprowadzonych zmian (ochrona dokumentu strony przeciwnej)'
                : 'Stosuje polską typografię do całego czystego projektu'
            }
          >
            <Type className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
            <span>
              {model.mode === 'review' ? 'Typografia (tylko nowe zmiany)' : 'Typografia (cały projekt)'}
            </span>
          </button>
        </div>

        {/* Quiet unboxed document metadata (Zero-Pill compliant) */}
        <div className="flex items-center gap-2 text-label text-muted tabular-nums whitespace-nowrap">
          <span className="font-mono">rev.{model.docRevision}</span>
          <span aria-hidden="true">·</span>
          <span>Ostatni zapis: {formatLocalDateTime(model.lastCheckpointAt)}</span>
          <span aria-hidden="true">·</span>
          <span>Oryginał tylko do odczytu</span>
        </div>
      </div>

      {/* Inline quick composer bar for manual clause insertion or comment */}
      {composerMode !== 'none' && (
        <form
          onSubmit={handleSubmitComposer}
          className="shrink-0 bg-paper border-b border-rule px-6 py-3 flex flex-col gap-2.5"
        >
          <div className="flex items-center justify-between">
            <span className="text-label font-medium text-ink">
              {composerMode === 'clause'
                ? 'Wstaw nową klauzulę (Track Changes)'
                : `Dodaj komentarz do kotwicy ${composerAnchor}`}
            </span>
            <button
              type="button"
              onClick={() => setComposerMode('none')}
              className="text-label text-muted hover:text-ink"
            >
              Zamknij
            </button>
          </div>
          <div className="flex flex-wrap items-center gap-3">
            {composerMode === 'clause' && (
              <>
                <label className="flex items-center gap-1.5 text-label text-muted">
                  <span>Po kotwicy:</span>
                  <select
                    value={composerAnchor}
                    onChange={(e) => setComposerAnchor(e.target.value)}
                    className="px-2 py-1 field text-label font-mono"
                  >
                    {topLevelParagraphs.map((p) => (
                      <option key={p.anchorId} value={p.anchorId}>
                        {p.anchorId} — {getNormalizedParagraphText(p).slice(0, 32)}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="flex items-center gap-1.5 text-label text-muted">
                  <span>Styl:</span>
                  <select
                    value={composerStyle}
                    onChange={(e) => setComposerStyle(e.target.value as ParagraphStyle)}
                    className="px-2 py-1 field text-label"
                  >
                    <option value="ListParagraph">Ustęp numerowany</option>
                    <option value="Normal">Akapit zwykły</option>
                    <option value="Heading2">Nagłówek paragrafu (§)</option>
                  </select>
                </label>
              </>
            )}
            {composerMode === 'comment' && (
              <label className="flex items-center gap-1.5 text-label text-muted flex-1 min-w-[200px]">
                <span>Cytat:</span>
                <input
                  type="text"
                  value={composerQuote}
                  onChange={(e) => setComposerQuote(e.target.value)}
                  className="flex-1 px-2 py-1 field text-label"
                  required
                />
              </label>
            )}
          </div>
          <div className="flex items-center gap-2">
            <input
              type="text"
              value={composerText}
              onChange={(e) => setComposerText(e.target.value)}
              placeholder={
                composerMode === 'clause'
                  ? 'Wpisz treść nowej klauzuli / ustępu…'
                  : 'Wpisz treść komentarza prawniczego…'
              }
              className="flex-1 px-3 py-1.5 field text-ui"
              required
            />
            <button
              type="submit"
              disabled={composerBusy}
              className="px-3.5 py-1.5 text-label font-medium action-primary whitespace-nowrap shrink-0"
            >
              {composerBusy ? 'Dodawanie…' : composerMode === 'clause' ? 'Wstaw klauzulę' : 'Dodaj komentarz'}
            </button>
          </div>
        </form>
      )}

      {/* Scrollable Desk Surface with A4 Legal Paper Sheet */}
      <div className="flex-1 overflow-y-auto px-4 sm:px-8 py-7">
        <article
          aria-label={`Dokument ${model.fileName}`}
          className="mx-auto max-w-[820px] min-h-[1060px] bg-paper border border-edge px-8 sm:px-16 py-10 flex flex-col justify-between"
        >
          <div>
            {/* OOXML Document Header */}
            {model.metadata.headerText && (
              <div className="pb-4 mb-6 border-b border-rule text-meta tracking-wide text-muted truncate">
                {model.metadata.headerText}
              </div>
            )}

            {/* Document Body Blocks */}
            <div className="space-y-2.5">{model.blocks.map((block) => renderBlock(block))}</div>
          </div>

          {/* Footnotes + OOXML Footer */}
          <div className="mt-12 pt-4 border-t border-rule space-y-3">
            {model.metadata.footnotes && model.metadata.footnotes.length > 0 && (
              <div className="space-y-1 text-xs text-muted doc-prose">
                {model.metadata.footnotes.map((fn, i) => (
                  <p key={fn.id}>
                    <sup className="mr-1 font-sans">{i + 1}</sup>
                    {fn.text}
                  </p>
                ))}
              </div>
            )}
            <div className="flex items-center justify-between text-meta text-muted">
              <span>{model.metadata.footerText || 'Poufne — projekt roboczy'}</span>
              <span className="font-mono tabular-nums">
                SHA-256 oryg.: {model.originalSha256 ? model.originalSha256.slice(0, 12) : '—'}
              </span>
            </div>
          </div>
        </article>
      </div>
    </main>
  );
}
