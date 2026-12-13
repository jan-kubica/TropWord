import { humanAnchorLabel, useAnchorLabeler } from '../para-label';
import { MessageSquare } from 'lucide-react';
import type { CommentThread } from '../../core/types';
import { polishCount } from '../../core/polish';
import type { ReviewScope } from '../review-flow';

interface CommentsSummaryProps {
  comments: CommentThread[];
  visibleComments: CommentThread[];
  openCommentsCount: number;
  hasTextOrAuthorFilter: boolean;
  scope: ReviewScope;
  lawyerAuthor?: string;
  confirmedAuthorAliases?: readonly string[];
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  onDeleteAssistantThread?: (comment: CommentThread) => void;
  onSetCommentInternal?: (commentId: string, internal: boolean) => void;
}

/** Open comments summary inside the Changes tab. */
export function CommentsSummary({
  comments,
  visibleComments,
  openCommentsCount,
  hasTextOrAuthorFilter,
  scope,
  lawyerAuthor,
  confirmedAuthorAliases,
  onJumpToAnchor,
  onResolveComment,
  onDeleteAssistantThread,
  onSetCommentInternal,
}: CommentsSummaryProps) {
  const anchorLabel = useAnchorLabeler();
  return (
              <div data-testid="comments-section" className="pt-2 space-y-2">
                <div className="px-1 flex items-center justify-between gap-2">
                  <span className="text-meta font-medium text-heading flex items-center gap-1.5">
                    <MessageSquare className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>
                      {hasTextOrAuthorFilter || scope === 'needs_attention'
                        ? `Komentarze (${visibleComments.length} z ${comments.length})`
                        : `Komentarze (${polishCount(openCommentsCount, 'otwarty', 'otwarte', 'otwartych')})`}
                    </span>
                  </span>
                </div>
                {visibleComments.length === 0 ? (
                  <p className="text-meta text-muted px-1 py-1">
                    {hasTextOrAuthorFilter
                      ? 'Brak komentarzy pasujących do filtrów.'
                      : 'Brak otwartych komentarzy wymagających sprawdzenia.'}
                  </p>
                ) : (
                  <div className="space-y-2">
                    {visibleComments.map((comment) => (
                      <div
                        key={comment.id}
                        data-testid="inspector-comment-card"
                        data-comment-id={comment.id}
                        className="p-2.5 bg-card border border-rule rounded-ui text-label space-y-1.5"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <button
                            type="button"
                            onClick={() => onJumpToAnchor(comment.anchorId)}
                            className="text-left font-medium text-ink hover:underline truncate"
                          >
                            {comment.author}
                          </button>
                          <span className="font-mono text-meta text-muted shrink-0" title={comment.anchorId} data-anchor-id={comment.anchorId}>
                            {humanAnchorLabel(comment.anchorId, anchorLabel)}
                          </span>
                        </div>
                        <p className={`text-muted leading-relaxed ${comment.resolved ? 'line-through' : ''}`}>
                          {comment.body}
                        </p>
                        <div className="flex items-center justify-between pt-0.5 text-meta">
                          <span className={comment.needsVerification ? 'text-check font-medium' : 'text-muted'}>
                            {comment.replies.length > 0
                              ? `Odpowiedzi: ${comment.replies.length}`
                              : comment.needsVerification
                                ? 'Cytowanie: do sprawdzenia'
                                : comment.resolved ? 'Wątek rozwiązany' : 'Wątek otwarty'}
                          </span>
                          <button
                            type="button"
                            onClick={() => onResolveComment(comment.id, !comment.resolved)}
                            className="text-ink font-medium hover:underline"
                          >
                            {comment.resolved ? 'Wznów' : 'Rozwiąż'}
                          </button>
                        </div>
                        {comment.internal && (
                          <p className="text-meta text-check">Komentarz wewnętrzny: nie trafi do wersji dla drugiej strony.</p>
                        )}
                        {(onDeleteAssistantThread && comment.author === 'Asystent') || (onSetCommentInternal && ((lawyerAuthor && comment.author === lawyerAuthor) || Boolean(confirmedAuthorAliases?.includes(comment.author)))) ? (
                          <div className="flex items-center gap-3 text-meta">
                            {onDeleteAssistantThread && comment.author === 'Asystent' && (
                              <button type="button" onClick={() => onDeleteAssistantThread(comment)} className="text-danger font-medium hover:underline">
                                Usuń wątek
                              </button>
                            )}
                            {onSetCommentInternal && ((lawyerAuthor && comment.author === lawyerAuthor) || Boolean(confirmedAuthorAliases?.includes(comment.author))) && (
                              <button type="button" onClick={() => onSetCommentInternal(comment.stableId ?? comment.id, !comment.internal)} className="text-ink font-medium hover:underline">
                                {comment.internal ? 'Zdejmij oznaczenie „wewnętrzny”' : 'Oznacz jako wewnętrzny'}
                              </button>
                            )}
                          </div>
                        ) : null}
                      </div>
                    ))}
                  </div>
                )}
              </div>
  );
}
