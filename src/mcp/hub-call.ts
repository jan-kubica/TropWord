import type { ToolAnnotations } from '@modelcontextprotocol/server';
import type { HubDescriptor } from '../hub/discovery';
import { hubBaseUrl, redactSecrets } from './hub-connection';

export type McpToolName =
  | 'open_document'
  | 'inspect_document'
  | 'propose_edit'
  | 'propose_insert_paragraph'
  | 'propose_comment'
  | 'propose_batch'
  | 'run_legal_audit'
  | 'apply_typography'
  | 'save_working_copy';

export const MCP_TOOL_ORDER: readonly McpToolName[] = [
  'open_document',
  'inspect_document',
  'propose_edit',
  'propose_insert_paragraph',
  'propose_comment',
  'propose_batch',
  'run_legal_audit',
  'apply_typography',
  'save_working_copy',
] as const;

/**
 * Additive MCP ToolAnnotations for the 9 LexDocx tools (8 Trop contract tools + additive D18 propose_batch).
 *
 * - `inspect_document`: pure read of the live snapshot and story anchors.
 * - `run_legal_audit`: pure deterministic audit over the in-memory model; updates cached audit report
 *   and in-memory session log without modifying document bytes, docRevision, proposals, comments or disk files.
 * - `open_document`: reads `.docx` (and optional sidecar) into memory and switches the active document in the hub UI;
 *   never writes to disk or mutates document content, and re-opening an already-loaded document returns the same live handle
 *   (`readOnlyHint: false` because it changes the hub's active document, `idempotentHint: true`).
 * - `propose_edit`, `propose_insert_paragraph`, `propose_comment`, `propose_batch`, `apply_typography`: mutate the working copy in review/draft
 *   mode without overwriting the original `X.docx` (`destructiveHint: false`, `idempotentHint: false`).
 * - `save_working_copy`: writes `.asystent.docx` and `.asystent.session.json` without overwriting `X.docx`
 *   (`readOnlyHint: false`, `destructiveHint: false`, `idempotentHint: true`).
 */
export const MCP_TOOL_ANNOTATIONS: Record<McpToolName, ToolAnnotations> = {
  open_document: {
    readOnlyHint: false,
    destructiveHint: false,
    idempotentHint: true,
    openWorldHint: false,
  },
  inspect_document: {
    readOnlyHint: true,
    destructiveHint: false,
    idempotentHint: true,
    openWorldHint: false,
  },
  propose_edit: {
    readOnlyHint: false,
    destructiveHint: false,
    idempotentHint: false,
    openWorldHint: false,
  },
  propose_insert_paragraph: {
    readOnlyHint: false,
    destructiveHint: false,
    idempotentHint: false,
    openWorldHint: false,
  },
  propose_comment: {
    readOnlyHint: false,
    destructiveHint: false,
    idempotentHint: false,
    openWorldHint: false,
  },
  propose_batch: {
    readOnlyHint: false,
    destructiveHint: false,
    idempotentHint: false,
    openWorldHint: false,
  },
  run_legal_audit: {
    readOnlyHint: true,
    destructiveHint: false,
    idempotentHint: true,
    openWorldHint: false,
  },
  apply_typography: {
    readOnlyHint: false,
    destructiveHint: false,
    idempotentHint: false,
    openWorldHint: false,
  },
  save_working_copy: {
    readOnlyHint: false,
    destructiveHint: false,
    idempotentHint: true,
    openWorldHint: false,
  },
};

/**
 * Tools that may be retried once after an ambiguous network failure (socket reset / timeout):
 * - `inspect_document` and `run_legal_audit` are read-only;
 * - `open_document` is an idempotent load with zero document or disk mutations.
 *
 * All other tools (including all 6 mutating tools and any unknown tool, fail-closed) MUST NOT be
 * replayed when the request may already have reached the hub.
 */
const SAFE_TO_RETRY_TOOLS: ReadonlySet<string> = new Set<McpToolName>([
  'open_document',
  'inspect_document',
  'run_legal_audit',
]);

export function isSafeToRetryTool(tool: string): boolean {
  return SAFE_TO_RETRY_TOOLS.has(tool);
}

/** OS error codes that can only occur before a TCP connection to the hub is established. */
const PRE_CONNECT_ERROR_CODES = new Set([
  'ECONNREFUSED',
  'ENOTFOUND',
  'EHOSTUNREACH',
  'ENETUNREACH',
  'EADDRNOTAVAIL',
]);

/**
 * Returns true ONLY when the fetch error provably occurred before the request reached the hub
 * (for example ECONNREFUSED on connect to a dead port after a hub restart).
 * Fails closed (returns false) for socket resets, premature closes, timeouts and unknown errors.
 */
export function isUnreachedConnectionError(error: unknown, seen = new Set<unknown>()): boolean {
  if (!error || typeof error !== 'object' || seen.has(error)) return false;
  seen.add(error);
  const record = error as { code?: unknown; syscall?: unknown; cause?: unknown; errors?: unknown };
  if (Array.isArray(record.errors)) {
    return record.errors.length > 0 && record.errors.every((item) => isUnreachedConnectionError(item, seen));
  }
  if (typeof record.code === 'string' && PRE_CONNECT_ERROR_CODES.has(record.code)) {
    return (
      record.syscall === undefined ||
      record.syscall === 'connect' ||
      record.syscall === 'getaddrinfo'
    );
  }
  if (record.cause !== undefined) {
    return isUnreachedConnectionError(record.cause, seen);
  }
  return false;
}

const TIMEOUT_ERROR_CODES = new Set([
  'ETIMEDOUT',
  'ABORT_ERR',
  'UND_ERR_HEADERS_TIMEOUT',
  'UND_ERR_BODY_TIMEOUT',
]);

function isTimeoutError(error: unknown, seen = new Set<unknown>()): boolean {
  if (!error || typeof error !== 'object' || seen.has(error)) return false;
  seen.add(error);
  const record = error as { name?: unknown; code?: unknown; cause?: unknown; errors?: unknown };
  if (record.name === 'TimeoutError' || record.name === 'AbortError') return true;
  if (typeof record.code === 'string' && TIMEOUT_ERROR_CODES.has(record.code)) return true;
  if (Array.isArray(record.errors)) {
    return record.errors.some((item) => isTimeoutError(item, seen));
  }
  if (record.cause !== undefined) {
    return isTimeoutError(record.cause, seen);
  }
  return false;
}

function describeFetchError(error: unknown): string {
  if (!(error instanceof Error)) return String(error);
  const cause = (error as { cause?: unknown }).cause;
  if (cause instanceof Error && cause.message && cause.message !== error.message) {
    return `${error.message} (${cause.message})`;
  }
  return error.message;
}

function unknownOutcomeReason(
  tool: string,
  port: number,
  error: unknown,
  detail: string,
  duringBodyRead = false,
): string {
  const causePhrase = duringBodyRead
    ? `nie udało się odczytać odpowiedzi huba na porcie ${port} po wysłaniu żądania (${detail})`
    : isTimeoutError(error)
      ? `upłynął limit czasu oczekiwania na odpowiedź huba na porcie ${port} po wysłaniu żądania (${detail})`
      : `połączenie z hubem na porcie ${port} zostało przerwane po wysłaniu żądania (${detail})`;
  return (
    `Wynik wywołania „${tool}” jest nieznany: ${causePhrase}. ` +
    'Nie ponowiono wywołania automatycznie. ' +
    'Wywołaj inspect_document, aby sprawdzić, czy zmiana została zastosowana, zanim spróbujesz ponownie.'
  );
}

export function isRejectedResult(result: unknown): boolean {
  return Boolean(
    result &&
    typeof result === 'object' &&
    (result as { status?: unknown }).status === 'rejected',
  );
}

export function formatMcpToolResult(result: unknown) {
  const isError = isRejectedResult(result);
  // Every tool declares an object outputSchema, so a non-error result must carry an object structuredContent; a
  // non-object hub result (array, primitive, null) is wrapped as { result } instead of failing (D19b review).
  const structuredContent = isError
    ? undefined
    : result !== null && typeof result === 'object' && !Array.isArray(result)
      ? (result as Record<string, unknown>)
      : { result };
  return {
    content: [{ type: 'text' as const, text: JSON.stringify(result, null, 2) }],
    ...(structuredContent !== undefined ? { structuredContent } : {}),
    ...(isError ? { isError: true } : {}),
  };
}

export interface HubToolCallerDeps {
  resolveHub: () => Promise<HubDescriptor>;
  fetchImpl?: typeof fetch;
}

export function createHubToolCaller({ resolveHub, fetchImpl = fetch }: HubToolCallerDeps) {
  let cachedHub: Promise<HubDescriptor> | undefined;

  /** Resolves the hub lazily (first tool call), so the MCP handshake never waits for the hub. */
  function getHub(): Promise<HubDescriptor> {
    cachedHub ??= resolveHub().catch((error) => {
      cachedHub = undefined;
      throw error;
    });
    return cachedHub;
  }

  return async function callHubTool(tool: string, args: Record<string, unknown>): Promise<unknown> {
    const safeToRetry = isSafeToRetryTool(tool);
    try {
      for (let attempt = 0; ; attempt++) {
        const hub = await getHub();
        let response: Response;
        try {
          response = await fetchImpl(`${hubBaseUrl(hub)}/api/mcp/call`, {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              'X-LexDocx-Token': hub.token,
              Authorization: `Bearer ${hub.token}`,
            },
            body: JSON.stringify({ tool, args }),
          });
        } catch (error) {
          cachedHub = undefined;
          const unreached = isUnreachedConnectionError(error);
          if (attempt === 0 && (safeToRetry || unreached)) {
            continue;
          }
          const detail = redactSecrets(describeFetchError(error));
          if (!safeToRetry && !unreached) {
            return {
              status: 'rejected',
              reason: unknownOutcomeReason(tool, hub.port, error, detail),
            };
          }
          return {
            status: 'rejected',
            reason: `Nie udało się połączyć z hubem na porcie ${hub.port}: ${detail}`,
          };
        }

        if (response.status === 401 && attempt === 0) {
          // A hub restarted on the same port has a new token: the hub rejected before running the
          // tool, so drop the cached connection, re-read the state file and retry exactly once.
          cachedHub = undefined;
          continue;
        }

        let body: { result?: unknown; error?: string };
        try {
          body = (await response.json()) as { result?: unknown; error?: string };
        } catch (error) {
          cachedHub = undefined;
          if (attempt === 0 && safeToRetry) {
            continue;
          }
          if (response.status === 401 || response.status === 403 || response.status === 404) {
            return {
              status: 'rejected',
              reason: `Błąd połączenia z Hubem (HTTP ${response.status})`,
            };
          }
          const detail = redactSecrets(describeFetchError(error));
          if (!safeToRetry) {
            return {
              status: 'rejected',
              reason: unknownOutcomeReason(tool, hub.port, error, detail, true),
            };
          }
          return {
            status: 'rejected',
            reason: `Nie udało się odczytać odpowiedzi huba na porcie ${hub.port}: ${detail}`,
          };
        }

        if (!response.ok) {
          return {
            status: 'rejected',
            reason: body.error || `Błąd połączenia z Hubem (HTTP ${response.status})`,
          };
        }
        return body.result;
      }
    } catch (error) {
      return {
        status: 'rejected',
        reason: redactSecrets(error instanceof Error ? error.message : String(error)),
      };
    }
  };
}
