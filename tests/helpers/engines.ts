/**
 * The engines the tests run on. folio is the only engine (D16, 2026-12-14: the legacy `ooxml` engine was removed).
 * The list and the type stay so that the test loops (`for (const engine of ENGINES)`) and the `[folio]` test names
 * stay as they were; a test never picks an engine for the hub, because the hub has only one.
 */
export type EngineKind = 'folio';

export const ENGINES: readonly EngineKind[] = ['folio'];

export const ENGINE_KINDS = ENGINES;
