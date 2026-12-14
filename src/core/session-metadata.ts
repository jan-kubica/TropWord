import type { CitationVerification, DocumentModel } from './types';
import type { SessionMetadata } from './engine-session';

/**
 * Collects what the case file keeps for every tracked change and comment from a model. Exported
 * for the demo seeding, which builds models without a session.
 */
export function collectSessionMetadata(model: DocumentModel): SessionMetadata {
  const changeReasons: SessionMetadata['changeReasons'] = {};
  const collectPara = (para: {
    anchorId: string;
    segments: Array<{
      type: string;
      author?: string;
      changeId?: string;
      ooxmlId?: string;
      reason?: string;
      legalBasis?: string[];
      needsVerification?: boolean;
      detectedCitations?: string[];
      verifications?: CitationVerification[];
    }>;
    reason?: string;
    legalBasis?: string[];
    needsVerification?: boolean;
    verifications?: CitationVerification[];
  }) => {
    for (const seg of para.segments) {
      if (seg.type === 'text') continue;
      if (
        seg.reason ||
        seg.legalBasis?.length ||
        seg.needsVerification ||
        seg.verifications?.length
      ) {
        const entry = {
          reason: seg.reason || '',
          legalBasis: seg.legalBasis ?? [],
          needsVerification: Boolean(seg.needsVerification),
          detectedCitations: seg.detectedCitations ?? [],
          verifications: seg.verifications,
        };
        if (seg.changeId) changeReasons[seg.changeId] = entry;
        if (seg.ooxmlId) changeReasons[`chg_${seg.ooxmlId}`] = entry;
        changeReasons[`${para.anchorId}:${seg.author || 'Asystent'}`] = entry;
      }
    }
    if (
      para.reason ||
      para.legalBasis?.length ||
      para.needsVerification ||
      para.verifications?.length
    ) {
      changeReasons[`para:${para.anchorId}`] = {
        reason: para.reason || '',
        legalBasis: para.legalBasis ?? [],
        needsVerification: Boolean(para.needsVerification),
        detectedCitations: [],
        verifications: para.verifications,
      };
    }
  };

  for (const block of model.blocks) {
    if (block.kind === 'paragraph') {
      collectPara(block);
    } else {
      for (const r of block.rows) {
        for (const c of r.cells) {
          for (const p of c.paragraphs) {
            collectPara(p);
          }
        }
      }
    }
  }

  const commentMeta: SessionMetadata['commentMeta'] = {};
  for (const c of model.comments) {
    const repliesMeta: NonNullable<SessionMetadata['commentMeta'][string]['replies']> = {};
    c.replies.forEach((rep, idx) => {
      if (
        rep.legalBasis?.length ||
        rep.needsVerification ||
        rep.detectedCitations?.length ||
        rep.verifications?.length
      ) {
        const rm = {
          legalBasis: rep.legalBasis ?? [],
          needsVerification: Boolean(rep.needsVerification),
          detectedCitations: rep.detectedCitations ?? [],
          verifications: rep.verifications,
        };
        repliesMeta[rep.id] = rm;
        if (rep.ooxmlId) repliesMeta[`c_${rep.ooxmlId}`] = rm;
        repliesMeta[`${idx}:${rep.author}`] = rm;
      }
    });

    const m = {
      quote: c.quote,
      category: c.category,
      legalBasis: c.legalBasis ?? [],
      needsVerification: Boolean(c.needsVerification),
      detectedCitations: c.detectedCitations ?? [],
      verifications: c.verifications,
      resolved: c.resolved,
      replies: Object.keys(repliesMeta).length > 0 ? repliesMeta : undefined,
    };
    commentMeta[c.id] = m;
    if (c.ooxmlId) commentMeta[`c_${c.ooxmlId}`] = m;
    commentMeta[`${c.anchorId}:${c.author}`] = m;
  }

  return { changeReasons, commentMeta };
}
