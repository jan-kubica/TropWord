import { createContext, useContext } from 'react';
import { makeAnchorLabeler, type AnchorLabeler } from '../core/anchor-label';

export type { AnchorLabeler };
export { humanAnchorLabel, humanLocationLabel, makeAnchorLabeler } from '../core/anchor-label';

const fallbackLabeler = makeAnchorLabeler(null);

/** The labeler of the open document (App provides it from the snapshot); without a provider: ids give the number. */
export const AnchorLabelContext = createContext<AnchorLabeler>(fallbackLabeler);
export const useAnchorLabeler = (): AnchorLabeler => useContext(AnchorLabelContext);
