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
