import { useState } from 'react';
import { formatLocalDateTime } from './format-local-date';
import { Check, Copy, Play, Terminal, X } from 'lucide-react';
import type { SessionLogEntry } from '../core/types';

interface McpConnectModalProps {
  docId: string;
  workspaceDir: string;
  defaultAuthor: string;
  logs: SessionLogEntry[];
  onClose: () => void;
  onExecuteTool: (tool: string, args: Record<string, unknown>) => Promise<unknown>;
  initialTab?: 'runner' | 'config';
}

interface PresetCall {
  id: string;
  label: string;
  description: string;
  tool: string;
  args: (docId: string) => Record<string, unknown>;
}

const PRESET_CALLS: PresetCall[] = [
  {
    id: 'table_edit',
    label: 'propose_edit (komórka tabeli)',
    description: 'Zmienia kwotę Etapu I w tabeli (tbl_0.r_1.c_3.p_0) na żywo w Track Changes',
    tool: 'propose_edit',
    args: (docId) => ({
      docId,
      anchorId: 'tbl_0.r_1.c_3.p_0',
      oldText: '65 000 zł',
      newText: '55 000 zł',
      reason: 'Obniżenie transzy zaliczkowej Etapu I z 65 tys. do 55 tys. zł przed odbiorem architektury.',
    }),
  },
  {
    id: 'insert_clause',
    label: 'propose_insert_paragraph (nowa klauzula)',
    description: 'Wstawia nową klauzulę poufności po § 4 ust. 2 (p_012) z powołaniem na art. 353(1) k.c.',
    tool: 'propose_insert_paragraph',
    args: (docId) => ({
      docId,
      afterAnchorId: 'p_012',
      style: 'ListParagraph',
      text: '3. Odpowiedzialność Stron z tytułu utraconych korzyści zostaje wyłączona z zastrzeżeniem art. 473 § 2 k.c. (szkoda wyrządzona umyślnie).',
      reason: 'Standardowe ograniczenie odpowiedzialności za lucrum cessans w kontraktach IT.',
      legalBasis: ['art. 473 § 2 k.c.'],
    }),
  },
  {
    id: 'stale_anchor',
    label: 'Test odrzucenia błędnej kotwicy',
    description: 'Wysyła nieistniejący cytat oldText — walidator zwraca jawne „nie zastosowano”',
    tool: 'propose_edit',
    args: (docId) => ({
      docId,
      anchorId: 'p_014',
      oldText: 'sąd polubowny w Genewie',
      newText: 'sąd powszechny w Warszawie',
      reason: 'Symulacja nieaktualnej kotwicy po ręcznej edycji prawnika.',
    }),
  },
  {
    id: 'foreign_track_change_guard',
    label: 'Test blokady edycji cudzej zmiany',
    description: 'Próbuje edytować fragment wewnątrz Track Change strony przeciwnej (p_007) — twarde odrzucenie',
    tool: 'propose_edit',
    args: (docId) => ({
      docId,
      anchorId: 'p_007',
      oldText: '265 000 zł netto',
      newText: '250 000 zł netto',
      reason: 'Próba modyfikacji w obszarze otwartej zmiany mec. Anny Nowak.',
    }),
  },
  {
    id: 'typography_guard',
    label: 'Test blokady typografii (Track Changes)',
    description: 'Próbuje uruchomić typografię na całym dokumencie w trybie recenzji — blokada bezpieczeństwa',
    tool: 'apply_typography',
    args: (docId) => ({
      docId,
      scope: 'full_clean_no_track_changes',
    }),
  },
];

export function McpConnectModal({
  docId,
  workspaceDir,
  defaultAuthor,
  logs,
  onClose,
  onExecuteTool,
  initialTab = 'runner',
}: McpConnectModalProps) {
  const [tab, setTab] = useState<'runner' | 'config'>(initialTab);
  // R4h B6: the newest entries first; the older ones are one click away, none is dropped.
  const [showAllLogs, setShowAllLogs] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [runningId, setRunningId] = useState<string | null>(null);
  const [lastOutput, setLastOutput] = useState<{ tool: string; result: unknown } | null>(null);

  const binPath = '<ścieżka-do-TropWord>/bin/lex-docx-mcp.mjs';

  const authorPlaceholder = defaultAuthor.trim() || 'Twoje imię i nazwisko';
  const claudeConfig = JSON.stringify(
    {
      mcpServers: {
        tropword: {
          command: 'node',
          args: [
            binPath,
            '--workspace',
            workspaceDir || '/sciezka/do/akt-sprawy',
            '--port',
            '43123',
            '--author',
            authorPlaceholder,
          ],
        },
      },
    },
    null,
    2
  );

  const codexConfig = `[mcp_servers.tropword]
command = "node"
args = [
  "${binPath}",
  "--workspace", "${workspaceDir || '/sciezka/do/akt-sprawy'}",
  "--port", "43123",
  "--no-open",
  "--author", "${authorPlaceholder}"
]`;

  const t3CodeCmd = `node ${binPath} --workspace "${workspaceDir || '/sciezka/do/akt-sprawy'}" --port 43123 --no-open --author "${authorPlaceholder}"`;

  const copyText = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedId(id);
      setTimeout(() => setCopiedId(null), 1800);
    } catch {
      // Clipboard fallback ignored
    }
  };

  const runPreset = async (preset: PresetCall) => {
    setRunningId(preset.id);
    try {
      const result = await onExecuteTool(preset.tool, preset.args(docId));
      setLastOutput({ tool: preset.tool, result });
    } finally {
      setRunningId(null);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="mcp-modal-title"
      className="fixed inset-0 z-50 bg-scrim flex items-center justify-center p-4"
    >
      <div className="w-full max-w-2xl max-h-[88vh] bg-card border border-rule rounded-[12px] shadow-dialog flex flex-col overflow-hidden">
        <div className="px-6 py-4 border-b border-rule flex items-center justify-between gap-4 shrink-0">
          <div>
            <h2 id="mcp-modal-title" className="text-dialog-title font-medium text-heading">
              Połączenie z asystentem AI (MCP)
            </h2>
            <p className="text-label text-muted mt-0.5">
              Lokalny hub obsługuje wiele sesji przez stdio. Połączenie nie wymaga kluczy API.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Zamknij okno połączenia MCP"
            className="p-2 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        {/* Sub-tabs */}
        <div className="px-6 border-b border-rule flex items-center gap-4 sm:gap-6 shrink-0 bg-surface">
          <button
            type="button"
            onClick={() => setTab('runner')}
            className={`py-2.5 -mb-px text-label font-medium text-left border-b-2 transition-colors ${
              tab === 'runner'
                ? 'border-ink text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            Testowe wywołania MCP (na żywo)
          </button>
          <button
            type="button"
            onClick={() => setTab('config')}
            className={`py-2.5 -mb-px text-label font-medium text-left border-b-2 transition-colors ${
              tab === 'config'
                ? 'border-ink text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            Konfiguracja: Claude Desktop · Codex · T3 Code
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-6 space-y-5">
          {tab === 'runner' ? (
            <>
              <p className="text-label text-muted leading-relaxed">
                „Wywołaj narzędzie” wysyła żądanie do lokalnego Huba
                (<code className="font-mono">POST /api/mcp/call</code>). Edytor synchronizuje się
                na bieżąco przez WebSocket.
              </p>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                {PRESET_CALLS.map((preset) => (
                  <div
                    key={preset.id}
                    className="p-3.5 border border-rule rounded-ui bg-surface flex flex-col justify-between gap-3"
                  >
                    <div>
                      <div className="font-mono text-label font-medium text-ink">
                        {preset.label}
                      </div>
                      <p className="text-label text-muted mt-1 leading-relaxed">
                        {preset.description}
                      </p>
                    </div>
                    <button
                      type="button"
                      disabled={runningId !== null}
                      onClick={() => runPreset(preset)}
                      className="inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-label font-medium action-primary transition-colors"
                    >
                      <Play className="w-3 h-3" aria-hidden="true" />
                      <span>{runningId === preset.id ? 'Wykonywanie…' : 'Wywołaj narzędzie'}</span>
                    </button>
                  </div>
                ))}
              </div>

              {lastOutput && (
                <div className="space-y-1.5">
                  <div className="flex items-center gap-1.5 text-label font-medium text-ink">
                    <Terminal className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>Odpowiedź narzędzia: {lastOutput.tool}</span>
                  </div>
                  <pre className="p-3.5 bg-canvas text-ink border border-rule rounded-ui text-meta font-mono overflow-x-auto leading-relaxed">
                    {JSON.stringify(lastOutput.result, null, 2)}
                  </pre>
                </div>
              )}

              {logs.length > 0 && (
                <div className="space-y-2 pt-2 border-t border-rule">
                  <h3 className="text-label font-medium text-ink">
                    Ostatnie zdarzenia w historii dokumentu
                  </h3>
                  <div className="divide-y divide-rule border border-rule rounded-ui bg-paper">
                    {(showAllLogs ? logs : logs.slice(0, 6)).map((entry) => (
                      <div key={entry.id} className="px-3 py-2 text-label flex items-start justify-between gap-3">
                        <div className="min-w-0">
                          <div className="flex items-center gap-1.5">
                            <span className="font-mono text-meta font-medium text-ink">
                              {entry.tool}
                            </span>
                            <span className="text-control" aria-hidden="true">
                              ·
                            </span>
                            <span
                              className={
                                entry.status === 'applied'
                                  ? 'text-confirm font-medium'
                                  : 'text-danger font-medium'
                              }
                            >
                              {entry.status === 'applied' ? 'zastosowano' : 'odrzucono'}
                            </span>
                          </div>
                          <p className="text-muted mt-0.5">{entry.reason || entry.summary}</p>
                        </div>
                        <span className="font-mono text-meta text-muted shrink-0 tabular-nums">
                          {formatLocalDateTime(entry.timestamp)}
                        </span>
                      </div>
                    ))}
                  </div>
                  {logs.length > 6 && (
                    <button type="button" onClick={() => setShowAllLogs((value) => !value)} className="text-label text-ink font-medium hover:underline">
                      {showAllLogs ? 'Pokaż tylko najnowsze wpisy' : `Pokaż starsze wpisy (liczba wszystkich wpisów: ${logs.length})`}
                    </button>
                  )}
                </div>
              )}
            </>
          ) : (
            <div className="space-y-5 text-label">
              <div className="space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="font-medium text-ink">
                    Claude Desktop (claude_desktop_config.json)
                  </span>
                  <button
                    type="button"
                    onClick={() => copyText('claude', claudeConfig)}
                    className="inline-flex items-center gap-1 text-ink font-medium hover:underline"
                  >
                    {copiedId === 'claude' ? (
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{copiedId === 'claude' ? 'Skopiowano' : 'Kopiuj'}</span>
                  </button>
                </div>
                <pre className="p-3 bg-canvas text-ink border border-rule rounded-ui font-mono text-meta overflow-x-auto">
                  {claudeConfig}
                </pre>
              </div>

              <div className="space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="font-medium text-ink">Codex (~/.codex/config.toml)</span>
                  <button
                    type="button"
                    onClick={() => copyText('codex', codexConfig)}
                    className="inline-flex items-center gap-1 text-ink font-medium hover:underline"
                  >
                    {copiedId === 'codex' ? (
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{copiedId === 'codex' ? 'Skopiowano' : 'Kopiuj'}</span>
                  </button>
                </div>
                <pre className="p-3 bg-canvas text-ink border border-rule rounded-ui font-mono text-meta overflow-x-auto">
                  {codexConfig}
                </pre>
              </div>

              <div className="space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="font-medium text-ink">
                    T3 Code (wiele wątków na jednym porcie)
                  </span>
                  <button
                    type="button"
                    onClick={() => copyText('t3', t3CodeCmd)}
                    className="inline-flex items-center gap-1 text-ink font-medium hover:underline"
                  >
                    {copiedId === 't3' ? (
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{copiedId === 't3' ? 'Skopiowano' : 'Kopiuj'}</span>
                  </button>
                </div>
                <pre className="p-3 bg-canvas text-ink border border-rule rounded-ui font-mono text-meta overflow-x-auto">
                  {t3CodeCmd}
                </pre>
                <p className="text-muted">
                  W katalogu <code className="font-mono">/skills</code> znajdują się gotowe szablony
                  przenośne: <code className="font-mono">review-contract</code>,{' '}
                  <code className="font-mono">nda-check</code> oraz{' '}
                  <code className="font-mono">polish-and-verify</code>.
                </p>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
