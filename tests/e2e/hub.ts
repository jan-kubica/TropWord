/** Starts a real hub process (built UI) on a workspace with synthetic fixtures. R5: folio is the product default; the e2e tests still name the window and the engine, so a change of the default cannot change what they test. */
import { spawn, type ChildProcess } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..', '..');
export const TOKEN = 'c'.repeat(64);

export interface RunningHub {
  origin: string;
  launchUrl: string;
  workspace: string;
  port: number;
  proc: ChildProcess;
  stop(): Promise<void>;
}

export async function startHub(files: string[], options: { port?: number; workspace?: string; engine?: string; author?: string; stateDir?: string } = {}): Promise<RunningHub> {
  const workspace = options.workspace ?? fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-e2e-'));
  for (const name of files) {
    const target = path.join(workspace, `${name}.docx`);
    if (!fs.existsSync(target)) fs.copyFileSync(path.join(root, 'tests', 'fixtures', 'edytor', `${name}.docx`), target);
  }
  const port = options.port ?? 4300 + Math.floor(Math.random() * 500);
  const args = ['--import', 'tsx', path.join(root, 'server.ts'), '--workspace', workspace, '--port', String(port), '--no-open'];
  const effectiveAuthor = options.author === undefined ? 'r.pr. Jan Kowalski' : options.author;
  if (effectiveAuthor) args.push('--author', effectiveAuthor);
  const proc = spawn(process.execPath, args, {
    cwd: root,
    env: {
      ...process.env,
      LEXDOCX_UI: 'folio',
      LEXDOCX_ENGINE: options.engine ?? 'folio',
      LEX_HUB_TOKEN: TOKEN,
      // QA P1-2: a restart of the same hub keeps its state directory (browser sessions survive, as in real use).
      LEX_HUB_STATE_DIR: options.stateDir ?? fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-e2e-state-')),
    },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  const launchUrl = await new Promise<string>((resolve, reject) => {
    let out = '';
    const timer = setTimeout(() => reject(new Error(`hub did not start: ${out}`)), 30_000);
    const onData = (chunk: Buffer) => {
      out += chunk.toString();
      const match = /(http:\/\/127\.0\.0\.1:\d+\/#token=[a-f0-9]+)/.exec(out);
      if (match) {
        clearTimeout(timer);
        resolve(match[1]);
      }
    };
    proc.stdout!.on('data', onData);
    proc.stderr!.on('data', onData);
    proc.once('exit', (code) => reject(new Error(`hub exited ${code}: ${out}`)));
  });
  return {
    origin: `http://127.0.0.1:${port}`,
    launchUrl,
    workspace,
    port,
    proc,
    stop: () => new Promise<void>((resolve) => {
      if (proc.exitCode !== null) return resolve();
      proc.once('exit', () => resolve());
      proc.kill('SIGTERM');
    }),
  };
}

export async function api<T = unknown>(hub: RunningHub, method: string, url: string, body?: unknown): Promise<T> {
  const res = await fetch(hub.origin + url, {
    method,
    headers: { 'X-LexDocx-Token': TOKEN, 'Content-Type': 'application/json' },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  return res.json() as Promise<T>;
}

export async function mcp<T = Record<string, unknown>>(hub: RunningHub, tool: string, args: Record<string, unknown>): Promise<T> {
  return (await api<{ result: T }>(hub, 'POST', '/api/mcp/call', { tool, args })).result;
}
