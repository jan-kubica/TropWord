/**
 * Idle-safe T3 Code push bridge for "Zadania dla Asystenta" (`t3 thread send <threadId> -`).
 *
 * Instead of holding an open blocking shell turn inside the AI chat (`--wait-for-tasks`), the agent
 * binds its T3 Code thread id once (~20 ms, exits immediately) so the chat UI stays 100% idle (no
 * red Stop button, normal 1-click Send). When the lawyer clicks "Wyślij do Asystenta" or
 * "Wyślij (⌘⇧↵)", the Hub invokes the local `t3` launcher with a compact pointer on stdin:
 * - If the T3 thread is idle, T3 Code starts a new turn immediately.
 * - If the T3 thread is busy, T3 Code queues it behind the active turn without interrupting.
 *
 * Security & privacy invariants:
 * - Localhost / same-user only; never writes to `X.asystent.session.json` or any `.docx`/`.pdf`.
 * - Persists optional binding ONLY in the Hub's 0700 state dir (`t3-target-<port>.json`, mode 0600).
 * - Never passes private task text, contract quotes, or `li_` ids in CLI argv or the pointer text.
 * - Spawns `t3` with `shell: false` and a minimal sanitized env (no `CLAUDE*`, `T3_ACP_*`, `LEX_*`).
 */
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { TaskDispatchEvent } from '../core/types';
import { polishCount } from '../core/polish';
import { ensureStateDir } from './discovery';

export interface T3ThreadTarget {
  threadId: string;
  cliPath: string;
  baseDir?: string;
  boundAt: string;
}

export interface T3SendInput {
  target: T3ThreadTarget;
  args: string[];
  stdin: string;
  env: NodeJS.ProcessEnv;
  timeoutMs: number;
}

export interface T3SendOutcome {
  ok: boolean;
  exitCode: number | null;
  stderr?: string;
  error?: string;
}

export type T3SendRunner = (input: T3SendInput) => Promise<T3SendOutcome>;

const THREAD_ID_RE = /^[A-Za-z0-9][A-Za-z0-9._:-]{3,127}$/;
const T3_BIN_BASENAME_RE = /^t3(\.(exe|cmd|sh|mjs|js))?$/i;
const DEFAULT_SEND_TIMEOUT_MS = 15_000;
const MAX_TRACKED_SEQS = 500;

/** Default `~/.t3/bin/t3` launcher written by T3 Code desktop app. */
export function defaultT3CliPath(): string {
  return path.join(os.homedir(), '.t3', 'bin', 't3');
}

/** Validates a T3 thread binding payload before storing or executing it. */
export function validateT3ThreadTarget(
  input: { threadId?: unknown; cliPath?: unknown; baseDir?: unknown },
  options: { checkExecutable?: boolean } = {},
): T3ThreadTarget {
  const threadId = typeof input.threadId === 'string' ? input.threadId.trim() : '';
  if (!THREAD_ID_RE.test(threadId)) {
    throw new Error('Nieprawidłowy identyfikator wątku T3 Code (oczekiwano 4–128 znaków alfanumerycznych).');
  }

  const rawCli = typeof input.cliPath === 'string' && input.cliPath.trim() ? input.cliPath.trim() : defaultT3CliPath();
  if (!path.isAbsolute(rawCli) || rawCli.includes('\0')) {
    throw new Error('Ścieżka do launchera T3 Code musi być ścieżką bezwzględną.');
  }
  const baseName = path.basename(rawCli);
  if (!T3_BIN_BASENAME_RE.test(baseName)) {
    throw new Error(`Odrzucono ścieżkę launchera T3 Code: oczekiwano pliku „t3”, otrzymano „${baseName}”.`);
  }
  if (options.checkExecutable !== false) {
    let st: fs.Stats;
    try {
      st = fs.statSync(rawCli);
    } catch {
      throw new Error(`Nie znaleziono launchera T3 Code pod ścieżką „${rawCli}”.`);
    }
    if (!st.isFile()) {
      throw new Error(`Ścieżka „${rawCli}” nie wskazuje na plik wykonywalny launchera T3 Code.`);
    }
    try {
      fs.accessSync(rawCli, fs.constants.X_OK);
    } catch {
      throw new Error(`Brak uprawnień wykonywania dla launchera T3 Code „${rawCli}”.`);
    }
  }

  let baseDir: string | undefined;
  if (typeof input.baseDir === 'string' && input.baseDir.trim()) {
    const cleaned = input.baseDir.trim();
    if (!path.isAbsolute(cleaned) || cleaned.startsWith('-') || cleaned.includes('\0')) {
      throw new Error('Nieprawidłowy katalog danych T3 Code (--base-dir).');
    }
    baseDir = cleaned;
  }

  return {
    threadId,
    cliPath: rawCli,
    ...(baseDir ? { baseDir } : {}),
    boundAt: new Date().toISOString(),
  };
}

/** Builds a minimal, sanitized environment for spawning `t3 thread send` (strips agent/hub secrets). */
export function buildCleanT3Env(
  target: Pick<T3ThreadTarget, 'baseDir'>,
  sourceEnv: NodeJS.ProcessEnv = process.env,
): NodeJS.ProcessEnv {
  const clean: NodeJS.ProcessEnv = {};
  for (const key of ['HOME', 'USER', 'LOGNAME', 'PATH', 'TMPDIR', 'LANG', 'LC_ALL', 'SystemRoot', 'ComSpec']) {
    if (typeof sourceEnv[key] === 'string' && sourceEnv[key]!.length > 0) {
      clean[key] = sourceEnv[key];
    }
  }
  const t3Home = target.baseDir || (typeof sourceEnv.T3CODE_HOME === 'string' ? sourceEnv.T3CODE_HOME.trim() : '');
  if (t3Home) clean.T3CODE_HOME = t3Home;
  return clean;
}

/**
 * Formats a compact, privacy-safe pointer sent via stdin to `t3 thread send <threadId> -`.
 * Never includes private task instructions, contract quotes, or internal `li_` ids.
 */
export function formatT3DispatchPointer(event: TaskDispatchEvent): string {
  const count = event.tasks.length;
  const seqs = event.tasks.map((t) => `#${t.seq}`).join(', ');
  const countLabel = polishCount(count, 'zadanie', 'zadania', 'zadań');
  const singleScopeNote =
    count === 1
      ? `Zrealizuj wyłącznie wskazane zadanie (${seqs}) — pozostałe otwarte zadania zostaw bez zmian.`
      : `Zrealizuj wskazane zadania (${seqs}).`;
  return [
    `[TropWord · wysyłka #${event.dispatchSeq}] Prawnik wysłał ${countLabel} dla Asystenta w dokumencie „${event.fileName}” (docId: ${event.docId}, zadania: ${seqs}).`,
    `Wywołaj \`inspect_document\` z \`docId: "${event.docId}"\`, odczytaj pole \`lawyerInstructions\` i zastosuj zmiany narzędziami \`propose_edit\` / \`propose_comment\` / \`propose_batch\` z podaniem \`instructionIds\`. ${singleScopeNote}`,
  ].join('\n');
}

/** Translates common English `t3` launcher stderr / spawn errors into clean Polish for UI toasts. */
export function polishT3SendError(rawDetail: string | undefined, exitCode: number | null): string {
  const detail = (rawDetail ?? '').trim();
  if (/przekroczono limit czasu|timed?\s*out|ETIMEDOUT/i.test(detail)) {
    return 'przekroczono czas oczekiwania na odpowiedź T3 Code';
  }
  if (/not running|no running|ECONNREFUSED|connect\s+ENOENT|socket.*not found|server is not running/i.test(detail)) {
    return 'aplikacja T3 Code nie jest uruchomiona';
  }
  if (/thread.*not found|unknown thread|no such thread|cannot find thread/i.test(detail)) {
    return 'nie znaleziono podpiętej rozmowy w T3 Code';
  }
  if (/spawn .* ENOENT|ENOENT/i.test(detail)) {
    return 'nie znaleziono programu t3 na dysku';
  }
  if (/EACCES|permission denied/i.test(detail)) {
    return 'brak uprawnień do uruchomienia programu t3';
  }
  if (exitCode !== null && exitCode !== 0) {
    return `program t3 zakończył się błędem (kod ${exitCode})`;
  }
  return 'nie udało się połączyć z aplikacją T3 Code';
}

/** Default OS runner spawning `t3 thread send <threadId> -` with `shell: false` and stdin message. */
export const defaultT3SendRunner: T3SendRunner = ({ target, args, stdin, env, timeoutMs }) =>
  new Promise<T3SendOutcome>((resolve) => {
    let settled = false;
    const finish = (outcome: T3SendOutcome) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(outcome);
    };

    let child;
    try {
      child = spawn(target.cliPath, args, {
        stdio: ['pipe', 'ignore', 'pipe'],
        env,
        shell: false,
      });
    } catch (err) {
      finish({ ok: false, exitCode: null, error: err instanceof Error ? err.message : String(err) });
      return;
    }

    let stderr = '';
    child.stderr?.setEncoding('utf8');
    child.stderr?.on('data', (chunk: string) => {
      if (stderr.length < 2048) stderr += chunk;
    });

    const timer = setTimeout(() => {
      try {
        child.kill('SIGTERM');
      } catch {
        // Ignore kill error
      }
      finish({ ok: false, exitCode: null, stderr: stderr.trim(), error: `Przekroczono limit czasu (${Math.round(timeoutMs / 1000)} s) dla t3 thread send.` });
    }, timeoutMs);

    child.once('error', (err) => {
      finish({ ok: false, exitCode: null, stderr: stderr.trim(), error: err.message });
    });

    child.once('close', (code) => {
      if (code === 0) {
        finish({ ok: true, exitCode: 0 });
      } else {
        const detail = stderr.trim();
        finish({
          ok: false,
          exitCode: code,
          stderr: detail,
          error: detail || `Launcher t3 zakończył się kodem ${code ?? 'nieznanym'}.`,
        });
      }
    });

    child.stdin?.on('error', () => {
      // Handled by close/error event
    });
    child.stdin?.end(stdin, 'utf8');
  });

function hasSafePermissions(filePath: string): boolean {
  if (process.platform === 'win32') return true;
  try {
    const st = fs.statSync(filePath);
    return st.isFile() && (st.mode & 0o077) === 0;
  } catch {
    return false;
  }
}

export function readPersistedT3Target(filePath: string, checkExecutable = true): T3ThreadTarget | null {
  if (!hasSafePermissions(filePath)) return null;
  try {
    const raw = JSON.parse(fs.readFileSync(filePath, 'utf8')) as Partial<T3ThreadTarget>;
    const validated = validateT3ThreadTarget(raw, { checkExecutable });
    return { ...validated, boundAt: typeof raw.boundAt === 'string' ? raw.boundAt : validated.boundAt };
  } catch {
    return null;
  }
}

export function writePersistedT3Target(filePath: string, target: T3ThreadTarget): void {
  ensureStateDir(path.dirname(filePath));
  const tmp = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(target, null, 2), { mode: 0o600 });
  fs.renameSync(tmp, filePath);
}

export function removePersistedT3Target(filePath: string): void {
  try {
    fs.unlinkSync(filePath);
  } catch {
    // Already removed
  }
}

/** Manages one bound T3 Code thread target for a Hub instance with idempotent dispatch deduplication. */
export class T3ThreadBridge {
  private target: T3ThreadTarget | null = null;
  private readonly sentSeqs = new Set<number>();
  private readonly runner: T3SendRunner;
  private readonly persistPath?: string;
  private readonly checkExecutable: boolean;
  private readonly timeoutMs: number;

  constructor(options: {
    persistPath?: string;
    runner?: T3SendRunner;
    checkExecutable?: boolean;
    timeoutMs?: number;
  } = {}) {
    this.persistPath = options.persistPath;
    this.runner = options.runner ?? defaultT3SendRunner;
    this.checkExecutable = options.checkExecutable ?? options.runner === undefined;
    this.timeoutMs = options.timeoutMs ?? DEFAULT_SEND_TIMEOUT_MS;
    if (this.persistPath) {
      this.target = readPersistedT3Target(this.persistPath, this.checkExecutable);
    }
  }

  getTarget(): T3ThreadTarget | null {
    return this.target ? { ...this.target } : null;
  }

  isBound(): boolean {
    return this.target !== null;
  }

  bind(input: { threadId?: unknown; cliPath?: unknown; baseDir?: unknown }): T3ThreadTarget {
    const validated = validateT3ThreadTarget(input, { checkExecutable: this.checkExecutable });
    const changedThread = this.target?.threadId !== validated.threadId;
    this.target = validated;
    if (changedThread) this.sentSeqs.clear();
    if (this.persistPath) {
      writePersistedT3Target(this.persistPath, validated);
    }
    return { ...validated };
  }

  unbind(): boolean {
    const wasBound = this.target !== null;
    this.target = null;
    this.sentSeqs.clear();
    if (this.persistPath) {
      removePersistedT3Target(this.persistPath);
    }
    return wasBound;
  }

  /** Sends one privacy-safe pointer to the bound T3 thread; deduplicates by `dispatchSeq`. */
  async sendDispatch(event: TaskDispatchEvent): Promise<{ delivered: boolean; deduplicated?: boolean; error?: string }> {
    const target = this.target;
    if (!target) return { delivered: false };
    if (this.sentSeqs.has(event.dispatchSeq)) {
      return { delivered: true, deduplicated: true };
    }
    // Claim seq synchronously before awaiting spawn so rapid concurrent retries never double-send.
    this.sentSeqs.add(event.dispatchSeq);
    if (this.sentSeqs.size > MAX_TRACKED_SEQS) {
      const oldest = this.sentSeqs.values().next().value;
      if (typeof oldest === 'number') this.sentSeqs.delete(oldest);
    }

    const args = [
      ...(target.baseDir ? ['--base-dir', target.baseDir] : []),
      'thread',
      'send',
      target.threadId,
      '-',
    ];
    const stdin = formatT3DispatchPointer(event);
    const env = buildCleanT3Env(target);
    const outcome = await this.runner({ target, args, stdin, env, timeoutMs: this.timeoutMs });
    if (!outcome.ok) {
      // Allow a manual retry later if delivery failed.
      this.sentSeqs.delete(event.dispatchSeq);
      return {
        delivered: false,
        error: polishT3SendError(outcome.stderr || outcome.error, outcome.exitCode),
      };
    }
    return { delivered: true };
  }
}
