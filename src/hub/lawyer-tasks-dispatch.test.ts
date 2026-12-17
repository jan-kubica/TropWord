/**
 * Tests for live push dispatch ("Wyślij do Asystenta" -> `tropword --wait-for-tasks`):
 * - CLI arg parsing (`--wait-for-tasks`, `--doc`, `--after-seq`)
 * - Hub RAM-only waiter registry, `tasks:listeners` events, `afterSeq` replay buffer, privacy-safe logs
 * - HTTP endpoints (`GET /api/instructions/listeners`, `GET /api/instructions/wait`, `POST /api/documents/:docId/instructions/dispatch`)
 * - End-to-end CLI child process (`bin/lex-docx-mcp.mjs --wait-for-tasks`) waking up with pure JSON on stdout and exit code 0
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import type { AddressInfo } from 'node:net';
import { LexDocxHubService } from './hub-service';
import { writeHubDescriptor } from './discovery';
import { createServer } from '../../server';
import { parseMcpArgs } from '../mcp/hub-connection';
import {
  buildCleanT3Env,
  formatT3DispatchPointer,
  polishT3SendError,
  T3ThreadBridge,
  validateT3ThreadTarget,
} from './t3-thread-bridge';
import type { DocumentSnapshot, TaskDispatchEvent } from '../core/types';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const FIXTURES = path.join(REPO_ROOT, 'tests/fixtures/edytor');
const MCP_BIN = path.join(REPO_ROOT, 'bin/lex-docx-mcp.mjs');

test('parseMcpArgs parses --wait-for-tasks, --doc, and --after-seq', () => {
  const parsed = parseMcpArgs(['--wait-for-tasks', '--port', '43123', '--doc', 'abc123', '--after-seq', '4']);
  assert.equal(parsed.waitForTasks, true);
  assert.equal(parsed.port, 43123);
  assert.equal(parsed.docId, 'abc123');
  assert.equal(parsed.afterSeq, 4);
  assert.deepEqual(parsed.unknown, []);

  assert.throws(() => parseMcpArgs(['--after-seq', '-1']), /Nieprawidłowy numer sekwencji/);
});

test('Hub dispatch wakes parked waiter with open tasks only, supports afterSeq replay, and keeps logs privacy-safe', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-dispatch-hub-'));
  fs.copyFileSync(path.join(FIXTURES, 'umowa-lo.docx'), path.join(dir, 'Umowa.docx'));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Testowy', { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  const opened = await hub.openDocument('Umowa.docx', 'review');
  const p2 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_002')!;
  const p3 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_003')!;

  const listenerEvents: number[] = [];
  hub.subscribe((ev) => {
    if (ev.type === 'tasks:listeners') {
      listenerEvents.push((ev.payload as { count: number }).count);
    }
  });

  const tOpen = await hub.createLawyerInstruction(opened.docId, {
    instruction: 'TAJNA_INSTRUKCJA_DO_WYSLANIA_123',
    anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 18) },
  });
  const tDone = await hub.createLawyerInstruction(opened.docId, {
    instruction: 'Zadanie już zrobione.',
    anchor: { stableIds: [p3.stableId!], quote: p3.visibleText.slice(0, 18) },
  });
  await hub.updateLawyerInstruction(opened.docId, tDone.task.id, { done: true });

  assert.equal(hub.getTaskListenerCount(), 0);
  const waitPromise = hub.waitForTaskDispatch({ watcherId: 'w_test_1', timeoutMs: 10_000 });
  assert.equal(hub.getTaskListenerCount(), 1);
  assert.deepEqual(listenerEvents, [1]);

  const dispatched = await hub.dispatchLawyerInstructions(opened.docId, 'manual');
  assert.equal(dispatched.taskCount, 1);
  assert.equal(dispatched.deliveredCount, 1);
  assert.equal(dispatched.dispatchSeq, 1);

  const event = await waitPromise;
  assert.ok(event);
  assert.equal(event.dispatchSeq, 1);
  assert.equal(event.docId, opened.docId);
  assert.equal(event.mode, 'manual');
  assert.equal(event.tasks.length, 1);
  assert.equal(event.tasks[0]?.id, tOpen.task.id);
  assert.equal(hub.getTaskListenerCount(), 0);

  // Missed-window replay: a watcher re-arming with afterSeq=0 immediately gets dispatch #1 without waiting.
  const replayed = await hub.waitForTaskDispatch({ watcherId: 'w_test_2', afterSeq: 0, timeoutMs: 1_000 });
  assert.ok(replayed);
  assert.equal(replayed.dispatchSeq, 1);
  assert.equal(replayed.tasks[0]?.id, tOpen.task.id);

  // Targeted single-task dispatch ("Wyślij (⌘⇧↵)" in composer): sends ONLY the requested taskId while leaving earlier open tasks queued.
  const tSingle = await hub.createLawyerInstruction(opened.docId, {
    instruction: 'Pilna poprawka wysłana osobno.',
    anchor: { stableIds: [p3.stableId!], quote: p3.visibleText.slice(0, 18) },
  });
  const singleWait = hub.waitForTaskDispatch({ watcherId: 'w_test_3', afterSeq: 1, timeoutMs: 10_000 });
  const singleSent = await hub.dispatchLawyerInstructions(opened.docId, 'manual', [tSingle.task.id]);
  assert.equal(singleSent.taskCount, 1);
  assert.equal(singleSent.deliveredCount, 1);
  const singleEvent = await singleWait;
  assert.ok(singleEvent);
  assert.equal(singleEvent.tasks.length, 1);
  assert.equal(singleEvent.tasks[0]?.id, tSingle.task.id);

  // Privacy guard: session log never leaks task text or li_ id.
  for (const entry of hub.getSessionLogs(opened.docId)) {
    const raw = JSON.stringify(entry);
    assert.equal(raw.includes('TAJNA_INSTRUKCJA_DO_WYSLANIA_123'), false);
    assert.equal(raw.includes('li_'), false);
  }
});

test('HTTP routes + real CLI bin/lex-docx-mcp.mjs --wait-for-tasks wake up cleanly on dispatch', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-dispatch-cli-'));
  const stateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-dispatch-state-'));
  fs.copyFileSync(path.join(FIXTURES, 'umowa-lo.docx'), path.join(dir, 'Umowa.docx'));

  const token = 'test-dispatch-token-0123456789abcdef';
  const srv = await createServer({
    workspace: dir,
    port: 0,
    author: 'r.pr. Jan Testowy',
    token,
    stateDir,
    serveUi: false,
  });
  const { port } = srv.server.address() as AddressInfo;
  writeHubDescriptor(
    {
      port,
      host: '127.0.0.1',
      pid: process.pid,
      workspace: fs.realpathSync(dir),
      token,
      author: 'r.pr. Jan Testowy',
      startedAt: new Date().toISOString(),
    },
    stateDir,
  );
  const origin = `http://127.0.0.1:${port}`;
  const headers = { 'X-LexDocx-Token': token, 'Content-Type': 'application/json' };

  t.after(async () => {
    await srv.close();
    fs.rmSync(dir, { recursive: true, force: true });
    fs.rmSync(stateDir, { recursive: true, force: true });
  });

  const opened = (await (
    await fetch(`${origin}/api/documents/open`, {
      method: 'POST',
      headers,
      body: JSON.stringify({ filePath: 'Umowa.docx' }),
    })
  ).json()) as { docId: string; snapshot: DocumentSnapshot };
  const p2 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_002')!;
  const created = (await (
    await fetch(`${origin}/api/documents/${opened.docId}/instructions`, {
      method: 'POST',
      headers,
      body: JSON.stringify({
        instruction: 'Doprecyzuj karę umowną w tym akapicie.',
        anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 18) },
      }),
    })
  ).json()) as { task: { id: string } };

  // Spawn real CLI `--wait-for-tasks` against isolated stateDir (never touching user's ~/.lex-docx-mcp).
  const child = spawn(process.execPath, [MCP_BIN, '--wait-for-tasks', '--port', String(port)], {
    env: { ...process.env, LEX_HUB_STATE_DIR: stateDir, LEX_NO_PREBUILT: '1' },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  let stdout = '';
  let stderr = '';
  child.stdout.on('data', (chunk) => {
    stdout += chunk.toString('utf8');
  });
  child.stderr.on('data', (chunk) => {
    stderr += chunk.toString('utf8');
  });
  t.after(() => {
    if (!child.killed) child.kill('SIGTERM');
  });

  // Wait until the Hub reports listenerCount >= 1 via GET /api/instructions/listeners.
  const deadline = Date.now() + 15_000;
  let listenerCount = 0;
  while (Date.now() < deadline) {
    const res = await fetch(`${origin}/api/instructions/listeners`, {
      headers: { 'X-LexDocx-Token': token },
    });
    const body = (await res.json()) as { listenerCount: number };
    if (body.listenerCount >= 1) {
      listenerCount = body.listenerCount;
      break;
    }
    await new Promise((r) => setTimeout(r, 100));
  }
  assert.equal(listenerCount, 1, `CLI watcher did not connect in time. stderr: ${stderr}`);

  // Dispatch via HTTP POST -> CLI process wakes up, writes pure JSON to stdout, and exits with code 0!
  const dispatchRes = await fetch(`${origin}/api/documents/${opened.docId}/instructions/dispatch`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'X-LexDocx-Token': token },
    body: JSON.stringify({ mode: 'manual' }),
  });
  assert.equal(dispatchRes.status, 200);
  const dispatchBody = (await dispatchRes.json()) as { ok: boolean; deliveredCount: number; taskCount: number };
  assert.equal(dispatchBody.ok, true);
  assert.equal(dispatchBody.deliveredCount, 1);
  assert.equal(dispatchBody.taskCount, 1);

  const exitCode = await new Promise<number | null>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(`CLI watcher did not exit. stdout=${stdout} stderr=${stderr}`)), 10_000);
    child.once('exit', (code) => {
      clearTimeout(timer);
      resolve(code);
    });
  });
  assert.equal(exitCode, 0, `expected exit code 0, stderr=${stderr}`);

  const event = JSON.parse(stdout) as TaskDispatchEvent;
  assert.equal(event.docId, opened.docId);
  assert.equal(event.tasks.length, 1);
  assert.equal(event.tasks[0]?.id, created.task.id);
  assert.equal(event.tasks[0]?.instruction, 'Doprecyzuj karę umowną w tym akapicie.');
});

test('T3ThreadBridge: validation guards, sanitized env, privacy-safe pointer, deduplication, and 0600 persistence', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-t3-unit-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));

  // parseMcpArgs supports --bind-t3, --unbind-t3, --t3-thread, --t3-cli without breaking default shape.
  const boundArgs = parseMcpArgs(['--bind-t3', '--t3-thread=thr_1234', '--t3-cli=/opt/bin/t3', '--port=43123']);
  assert.equal(boundArgs.bindT3, true);
  assert.equal(boundArgs.t3ThreadId, 'thr_1234');
  assert.equal(boundArgs.t3CliPath, '/opt/bin/t3');
  assert.equal(parseMcpArgs(['--unbind-t3']).unbindT3, true);

  // Security validation: reject non-t3 binaries, relative paths, leading-dash thread ids, missing files.
  assert.throws(() => validateT3ThreadTarget({ threadId: '-bad', cliPath: '/usr/bin/t3' }, { checkExecutable: false }));
  assert.throws(() => validateT3ThreadTarget({ threadId: 'thr_1234', cliPath: 'relative/t3' }, { checkExecutable: false }));
  assert.throws(() => validateT3ThreadTarget({ threadId: 'thr_1234', cliPath: '/bin/sh' }, { checkExecutable: false }));
  assert.throws(() => validateT3ThreadTarget({ threadId: 'thr_1234', cliPath: path.join(dir, 't3') }, { checkExecutable: true }));

  const fakeT3 = path.join(dir, 't3');
  fs.writeFileSync(fakeT3, '#!/bin/sh\nexit 0\n', { mode: 0o700 });
  const valid = validateT3ThreadTarget({ threadId: 'df2ed0f2-b9c1-43ed-9b75-680619b696b7', cliPath: fakeT3 });
  assert.equal(valid.threadId, 'df2ed0f2-b9c1-43ed-9b75-680619b696b7');

  // Clean env strips agent/hub secrets while preserving HOME/PATH/T3CODE_HOME.
  const cleanEnv = buildCleanT3Env(
    { baseDir: '/tmp/t3-home' },
    {
      HOME: '/Users/test',
      PATH: '/usr/bin',
      CLAUDE_API_KEY: 'secret',
      ANTHROPIC_API_KEY: 'secret',
      T3_ACP_MCP_AUTHORIZATION: 'Bearer secret',
      T3CODE_THREAD_ID: 'parent-thread',
      LEX_HUB_STATE_DIR: '/tmp/lex',
    },
  );
  assert.equal(cleanEnv.HOME, '/Users/test');
  assert.equal(cleanEnv.T3CODE_HOME, '/tmp/t3-home');
  assert.equal('CLAUDE_API_KEY' in cleanEnv, false);
  assert.equal('ANTHROPIC_API_KEY' in cleanEnv, false);
  assert.equal('T3_ACP_MCP_AUTHORIZATION' in cleanEnv, false);
  assert.equal('T3CODE_THREAD_ID' in cleanEnv, false);
  assert.equal('LEX_HUB_STATE_DIR' in cleanEnv, false);

  // Privacy-safe pointer never leaks instruction body, contract quote, or li_ ids.
  const sampleEvent: TaskDispatchEvent = {
    dispatchSeq: 7,
    docId: 'doc_abc123',
    fileName: 'Umowa.docx',
    docRevision: 4,
    mode: 'manual',
    dispatchedAt: '2026-12-17T13:00:00.000Z',
    tasks: [
      {
        id: 'li_secret99',
        seq: 3,
        instruction: 'SECRET_LAWYER_TASK_TEXT_NEVER_LEAK',
        status: 'open',
        stableIds: ['pid_1A2B3C4D'],
        anchorId: 'p_001',
        locationLabel: '§ 1',
        quote: 'SECRET_CONTRACT_QUOTE_NEVER_LEAK',
        anchorState: 'ok',
        createdAt: '2026-12-17T12:00:00.000Z',
        updatedAt: '2026-12-17T12:00:00.000Z',
      },
    ],
  };
  const pointer = formatT3DispatchPointer(sampleEvent);
  assert.match(pointer, /wysyłka #7/);
  assert.match(pointer, /docId: doc_abc123/);
  assert.match(pointer, /#3/);
  assert.equal(pointer.includes('SECRET_LAWYER_TASK_TEXT_NEVER_LEAK'), false);
  assert.equal(pointer.includes('SECRET_CONTRACT_QUOTE_NEVER_LEAK'), false);
  assert.equal(pointer.includes('li_secret99'), false);

  // Deduplication + 0600 file persistence across bridge restart (and loose-mode rejection).
  const calls: Array<{ args: string[]; stdin: string }> = [];
  const persistPath = path.join(dir, 'state', 't3-target-43199.json');
  const bridge = new T3ThreadBridge({
    persistPath,
    checkExecutable: true,
    runner: async ({ args, stdin }) => {
      calls.push({ args, stdin });
      return { ok: true, exitCode: 0 };
    },
  });
  bridge.bind({ threadId: 'df2ed0f2-b9c1-43ed-9b75-680619b696b7', cliPath: fakeT3 });
  assert.equal(fs.statSync(persistPath).mode & 0o777, 0o600);

  const first = await bridge.sendDispatch(sampleEvent);
  const dup = await bridge.sendDispatch(sampleEvent);
  assert.equal(first.delivered, true);
  assert.equal(dup.delivered, true);
  assert.equal(dup.deduplicated, true);
  assert.equal(calls.length, 1);
  assert.deepEqual(calls[0]!.args, ['thread', 'send', 'df2ed0f2-b9c1-43ed-9b75-680619b696b7', '-']);

  // Reloading from 0600 file restores binding; loose 0644 file is rejected.
  const reloaded = new T3ThreadBridge({ persistPath, checkExecutable: true });
  assert.equal(reloaded.getTarget()?.threadId, 'df2ed0f2-b9c1-43ed-9b75-680619b696b7');
  fs.chmodSync(persistPath, 0o644);
  const rejected = new T3ThreadBridge({ persistPath, checkExecutable: true });
  assert.equal(rejected.getTarget(), null);

  // Polish error localization translates common English launcher stderr cleanly.
  assert.equal(polishT3SendError('T3 Code is not running', 1), 'aplikacja T3 Code nie jest uruchomiona');
  assert.equal(polishT3SendError('Error: thread not found', 1), 'nie znaleziono podpiętej rozmowy w T3 Code');
  assert.equal(polishT3SendError('spawn /bad/t3 ENOENT', null), 'nie znaleziono programu t3 na dysku');
  assert.equal(polishT3SendError('Permission denied', 126), 'brak uprawnień do uruchomienia programu t3');
  assert.equal(polishT3SendError('unknown failure', 2), 'program t3 zakończył się błędem (kod 2)');
});

test('Idle-safe T3 Code bind (`--bind-t3`) + dispatch invokes local `t3 thread send` without leaking into sidecar', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-t3-e2e-'));
  const stateDir = path.join(dir, 'state');
  fs.mkdirSync(stateDir, { recursive: true, mode: 0o700 });
  const wsDir = path.join(dir, 'ws');
  fs.mkdirSync(wsDir, { recursive: true });
  fs.copyFileSync(path.join(FIXTURES, 'umowa-lo.docx'), path.join(wsDir, 'Umowa.docx'));

  // Executable fake `t3` launcher that records argv + stdin to a JSON capture file and exits 0.
  const captureFile = path.join(dir, 'captured-t3-call.json');
  const fakeT3 = path.join(dir, 't3');
  fs.writeFileSync(
    fakeT3,
    `#!${process.execPath}\n` +
      `const fs = require('node:fs');\n` +
      `let stdin = '';\n` +
      `process.stdin.setEncoding('utf8');\n` +
      `process.stdin.on('data', (c) => { stdin += c; });\n` +
      `process.stdin.on('end', () => {\n` +
      `  fs.writeFileSync(${JSON.stringify(captureFile)}, JSON.stringify({ argv: process.argv.slice(2), stdin, hasToken: Boolean(process.env.T3_ACP_MCP_AUTHORIZATION) }));\n` +
      `  process.exit(0);\n` +
      `});\n`,
    { mode: 0o700 },
  );

  const token = 't3'.repeat(32);
  const srv = await createServer({
    port: 0,
    workspace: wsDir,
    author: 'r.pr. Anna Beta',
    token,
    serveUi: false,
    stateDir,
  });
  const { port } = srv.server.address() as AddressInfo;
  const origin = `http://127.0.0.1:${port}`;
  const headers = { 'X-LexDocx-Token': token, 'Content-Type': 'application/json' };
  writeHubDescriptor(
    {
      port,
      host: '127.0.0.1',
      token,
      pid: process.pid,
      workspace: fs.realpathSync(wsDir),
      author: 'r.pr. Anna Beta',
      startedAt: new Date().toISOString(),
    },
    stateDir,
  );
  t.after(async () => {
    await srv.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  const opened = (await (
    await fetch(`${origin}/api/documents/open`, {
      method: 'POST',
      headers,
      body: JSON.stringify({ filePath: 'Umowa.docx' }),
    })
  ).json()) as { docId: string; snapshot: DocumentSnapshot };
  const p2 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_002')!;
  const created = (await (
    await fetch(`${origin}/api/documents/${opened.docId}/instructions`, {
      method: 'POST',
      headers,
      body: JSON.stringify({
        instruction: 'PRIVATE_TASK_BODY_SHOULD_NOT_BE_IN_T3_STDIN',
        anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 20) },
      }),
    })
  ).json()) as { task: { id: string } };

  // One-shot CLI `--bind-t3` exits immediately with code 0 (zero open blocking turn).
  const bindRun = await new Promise<{ code: number | null; stdout: string; stderr: string }>((resolve) => {
    const child = spawn(process.execPath, [MCP_BIN, '--bind-t3', '--port', String(port)], {
      env: {
        ...process.env,
        LEX_HUB_STATE_DIR: stateDir,
        LEX_NO_PREBUILT: '1',
        T3CODE_THREAD_ID: 'thr-live-987654321',
        T3CODE_CLI_PATH: fakeT3,
        T3_ACP_MCP_AUTHORIZATION: 'Bearer must-not-leak',
      },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    let stdout = '';
    let stderr = '';
    child.stdout.on('data', (c) => { stdout += c.toString('utf8'); });
    child.stderr.on('data', (c) => { stderr += c.toString('utf8'); });
    child.once('exit', (code) => resolve({ code, stdout, stderr }));
  });
  assert.equal(bindRun.code, 0, `bind failed: ${bindRun.stderr}`);

  const listenersRes = await fetch(`${origin}/api/instructions/listeners`, {
    headers: { 'X-LexDocx-Token': token },
  });
  const listenersBody = (await listenersRes.json()) as { listenerCount: number; waitForTasksCount: number; t3Bound: boolean };
  assert.equal(listenersBody.listenerCount, 1);
  assert.equal(listenersBody.waitForTasksCount, 0);
  assert.equal(listenersBody.t3Bound, true);

  // Dispatching invokes fake `t3 thread send thr-live-987654321 -` with privacy-safe pointer.
  const dispatchRes = await fetch(`${origin}/api/documents/${opened.docId}/instructions/dispatch`, {
    method: 'POST',
    headers,
    body: JSON.stringify({ mode: 'manual', taskIds: [created.task.id] }),
  });
  assert.equal(dispatchRes.status, 200);
  const dispatchBody = (await dispatchRes.json()) as { ok: boolean; deliveredCount: number; deliveredVia: string };
  assert.equal(dispatchBody.ok, true);
  assert.equal(dispatchBody.deliveredCount, 1);
  assert.equal(dispatchBody.deliveredVia, 't3');

  const captured = JSON.parse(fs.readFileSync(captureFile, 'utf8')) as {
    argv: string[];
    stdin: string;
    hasToken: boolean;
  };
  assert.deepEqual(captured.argv, ['thread', 'send', 'thr-live-987654321', '-']);
  assert.equal(captured.hasToken, false);
  assert.match(captured.stdin, new RegExp(opened.docId));
  assert.match(captured.stdin, /#1/);
  assert.equal(captured.stdin.includes('PRIVATE_TASK_BODY_SHOULD_NOT_BE_IN_T3_STDIN'), false);
  assert.equal(captured.stdin.includes(created.task.id), false);

  // Sidecar session.json must NEVER contain T3 thread binding metadata.
  const sidecarRaw = fs.readFileSync(path.join(wsDir, 'Umowa.asystent.session.json'), 'utf8');
  assert.equal(sidecarRaw.includes('thr-live-987654321'), false);

  // One-shot `--unbind-t3` removes the binding cleanly.
  const unbindCode = await new Promise<number | null>((resolve) => {
    const child = spawn(process.execPath, [MCP_BIN, '--unbind-t3', '--port', String(port)], {
      env: { ...process.env, LEX_HUB_STATE_DIR: stateDir, LEX_NO_PREBUILT: '1' },
      stdio: 'ignore',
    });
    child.once('exit', (code) => resolve(code));
  });
  assert.equal(unbindCode, 0);
  const afterUnbind = (await (
    await fetch(`${origin}/api/instructions/listeners`, { headers: { 'X-LexDocx-Token': token } })
  ).json()) as { t3Bound: boolean; listenerCount: number };
  assert.equal(afterUnbind.t3Bound, false);
  assert.equal(afterUnbind.listenerCount, 0);
});
