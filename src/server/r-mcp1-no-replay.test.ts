import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import http, { type IncomingMessage, type ServerResponse } from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import test, { type TestContext } from 'node:test';
import { Client } from '@modelcontextprotocol/client';
import { StdioClientTransport } from '@modelcontextprotocol/client/stdio';
import { removeHubDescriptor, writeHubDescriptor, type HubDescriptor } from '../hub/discovery';
import { createHubToolCaller, isUnreachedConnectionError } from '../mcp/hub-call';

const packageRoot = fileURLToPath(new URL('../../', import.meta.url));
const stdioEntry = path.join(packageRoot, 'src/mcp/stdio-server.ts');

interface RecordedCall {
  tool: string;
  args: Record<string, unknown>;
  token: string | undefined;
}

type CallHandler = (
  call: RecordedCall,
  req: IncomingMessage,
  res: ServerResponse,
  callIndex: number,
) => void;

interface FakeHub {
  port: number;
  token: string;
  calls: RecordedCall[];
  close: () => Promise<void>;
}

function readJsonBody(req: IncomingMessage): Promise<{ tool: string; args: Record<string, unknown> }> {
  return new Promise((resolve, reject) => {
    let raw = '';
    req.setEncoding('utf8');
    req.on('data', (chunk) => { raw += chunk; });
    req.on('end', () => {
      try {
        resolve(JSON.parse(raw || '{}') as { tool: string; args: Record<string, unknown> });
      } catch (err) {
        reject(err);
      }
    });
    req.on('error', reject);
  });
}

async function startFakeHub(
  t: TestContext,
  stateDir: string,
  workspace: string,
  token: string,
  onCall: CallHandler,
): Promise<FakeHub> {
  const calls: RecordedCall[] = [];
  const server = http.createServer(async (req, res) => {
    if (req.method === 'GET' && req.url === '/api/health') {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ service: 'lex-docx-mcp-hub', status: 'ok' }));
      return;
    }
    if (req.method === 'POST' && req.url === '/api/mcp/call') {
      const body = await readJsonBody(req);
      const headerToken = typeof req.headers['x-lexdocx-token'] === 'string'
        ? req.headers['x-lexdocx-token']
        : undefined;
      const recorded: RecordedCall = { tool: body.tool, args: body.args ?? {}, token: headerToken };
      calls.push(recorded);
      onCall(recorded, req, res, calls.length);
      return;
    }
    res.writeHead(404, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ error: 'Not found' }));
  });

  await new Promise<void>((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => resolve());
  });
  const addr = server.address();
  assert.ok(addr && typeof addr !== 'string');
  const port = addr.port;

  writeHubDescriptor(
    {
      port,
      token,
      pid: process.pid,
      workspace,
      author: 'r.pr. Jan Testowy',
      startedAt: new Date().toISOString(),
    },
    stateDir,
  );

  let closed = false;
  const close = async () => {
    if (closed) return;
    closed = true;
    removeHubDescriptor(port, process.pid, stateDir);
    server.closeAllConnections();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  };
  t.after(close);

  return { port, token, calls, close };
}

async function setupEnv(t: TestContext) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rmcp1-'));
  const stateDir = path.join(root, 'state');
  const workspace = path.join(root, 'sprawy');
  await fs.mkdir(workspace, { recursive: true });
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  return { root, stateDir, workspace };
}

async function connectMcp(t: TestContext, stateDir: string, cwd: string) {
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: ['--import', import.meta.resolve('tsx'), stdioEntry, '--no-open'],
    cwd,
    env: { ...(process.env as Record<string, string>), LEX_HUB_STATE_DIR: stateDir },
    stderr: 'pipe',
  });
  const client = new Client({ name: 'r-mcp1-test', version: '1.0.0' });
  await client.connect(transport);
  t.after(() => client.close());
  return client;
}

function parseToolPayload(response: Awaited<ReturnType<Client['callTool']>>) {
  const content = response.content as Array<{ type: string; text: string }>;
  assert.ok(content.length > 0, 'odpowiedź MCP musi zawierać treść');
  return JSON.parse(content[0].text) as Record<string, unknown>;
}

function assertUnknownOutcomeReason(reason: unknown) {
  assert.equal(typeof reason, 'string', 'reason musi być tekstem');
  const text = reason as string;
  assert.match(text, /nieznany/i, `komunikat musi informować o nieznanym wyniku: ${text}`);
  assert.match(text, /inspect_document/, `komunikat musi wskazywać inspect_document: ${text}`);
  assert.match(
    text,
    /sprawdź|sprawdzić/i,
    `komunikat musi kazać sprawdzić, czy zmiana została zastosowana: ${text}`,
  );
}

test('R-MCP1 (a): propose_edit after socket destroy is NOT replayed and returns rejected + isError + inspect_document guidance', async (t: TestContext) => {
  const { root, stateDir, workspace } = await setupEnv(t);
  const hub = await startFakeHub(t, stateDir, workspace, 'a'.repeat(64), (call, req, res) => {
    if (call.tool === 'propose_edit') {
      req.socket.destroy();
      return;
    }
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ result: { docId: 'doc_1', docRevision: 2, anchors: [] } }));
  });

  const client = await connectMcp(t, stateDir, root);
  const response = await client.callTool({
    name: 'propose_edit',
    arguments: {
      docId: 'doc_1',
      anchorId: 'p_001',
      oldText: '14 dni',
      newText: '30 dni',
      reason: 'Wydłużenie terminu płatności.',
    },
  });

  const editCalls = hub.calls.filter((c) => c.tool === 'propose_edit');
  assert.equal(editCalls.length, 1, `propose_edit nie może być ponowione po zerwaniu gniazda (wywołano ${editCalls.length} razy)`);
  assert.equal(response.isError, true, 'odpowiedź błędu MCP powinna mieć isError: true');
  const payload = parseToolPayload(response);
  assert.equal(payload.status, 'rejected');
  assertUnknownOutcomeReason(payload.reason);

  // After the ambiguous failure, the agent can immediately call inspect_document on the same MCP session.
  const inspected = await client.callTool({ name: 'inspect_document', arguments: { docId: 'doc_1' } });
  assert.notEqual(inspected.isError, true);
  assert.equal(parseToolPayload(inspected).docRevision, 2);
});

test('R-MCP1 (a2): no mutating tool is replayed after TCP reset or truncated response body', async (t: TestContext) => {
  const { root, stateDir, workspace } = await setupEnv(t);
  const mutatingCases: Array<{ name: string; args: Record<string, unknown>; mode: 'destroy' | 'rst' | 'truncated' }> = [
    {
      name: 'propose_edit',
      args: { docId: 'doc_1', anchorId: 'p_001', oldText: 'A', newText: 'B', reason: 'Test RST' },
      mode: 'rst',
    },
    {
      name: 'propose_edit',
      args: { docId: 'doc_1', anchorId: 'p_001', oldText: 'A', newText: 'B', reason: 'Test truncated' },
      mode: 'truncated',
    },
    {
      name: 'propose_insert_paragraph',
      args: { docId: 'doc_1', afterAnchorId: 'p_001', text: 'Nowa klauzula.', reason: 'Test' },
      mode: 'destroy',
    },
    {
      name: 'propose_comment',
      args: { docId: 'doc_1', anchorId: 'p_001', quote: 'A', body: 'Uwaga.' },
      mode: 'destroy',
    },
    {
      name: 'propose_batch',
      args: {
        docId: 'doc_1',
        steps: [
          { stepId: 's1', tool: 'propose_edit', args: { anchorId: 'p_001', oldText: 'A', newText: 'B', reason: 'Test batch' } },
        ],
      },
      mode: 'destroy',
    },
    {
      name: 'apply_typography',
      args: { docId: 'doc_1', scope: 'new_changes_only' },
      mode: 'destroy',
    },
    {
      name: 'save_working_copy',
      args: { docId: 'doc_1' },
      mode: 'destroy',
    },
  ];

  let currentMode: 'destroy' | 'rst' | 'truncated' = 'destroy';
  const hub = await startFakeHub(t, stateDir, workspace, 'b'.repeat(64), (_call, req, res) => {
    if (currentMode === 'rst') {
      req.socket.resetAndDestroy();
      return;
    }
    if (currentMode === 'truncated') {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.write('{"result":{"status":"app');
      req.socket.destroy();
      return;
    }
    req.socket.destroy();
  });

  const client = await connectMcp(t, stateDir, root);
  for (const tc of mutatingCases) {
    currentMode = tc.mode;
    const beforeCount = hub.calls.length;
    const response = await client.callTool({ name: tc.name, arguments: tc.args });
    const received = hub.calls.length - beforeCount;
    assert.equal(received, 1, `${tc.name} (${tc.mode}) dotarło do huba ${received} razy zamiast dokładnie 1`);
    assert.equal(response.isError, true, `${tc.name} (${tc.mode}) powinno zwrócić isError: true`);
    const payload = parseToolPayload(response);
    assert.equal(payload.status, 'rejected');
    assertUnknownOutcomeReason(payload.reason);
  }
});

test('R-MCP1 (b): mutating tool recovers from dead port (ECONNREFUSED) by re-discovering hub and retrying once', async (t: TestContext) => {
  const { root, stateDir, workspace } = await setupEnv(t);
  const hub1 = await startFakeHub(t, stateDir, workspace, '1'.repeat(64), (_call, _req, res) => {
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ result: { docId: 'doc_1', docRevision: 1, anchors: [] } }));
  });

  const client = await connectMcp(t, stateDir, root);
  // Warm cachedHub with Hub 1.
  const firstInspect = await client.callTool({ name: 'inspect_document', arguments: { docId: 'doc_1' } });
  assert.notEqual(firstInspect.isError, true);
  assert.equal(hub1.calls.length, 1);

  // Stop Hub 1 (its port now refuses connections with ECONNREFUSED) and start Hub 2 on a new port.
  await hub1.close();
  const hub2 = await startFakeHub(t, stateDir, workspace, '2'.repeat(64), (_call, _req, res) => {
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ result: { status: 'applied', changeId: 'chg_1', docRevision: 2 } }));
  });
  assert.notEqual(hub1.port, hub2.port);

  const edit = await client.callTool({
    name: 'propose_edit',
    arguments: {
      docId: 'doc_1',
      anchorId: 'p_001',
      oldText: '14 dni',
      newText: '30 dni',
      reason: 'Po restarcie huba na nowym porcie.',
    },
  });

  assert.equal(hub1.calls.filter((c) => c.tool === 'propose_edit').length, 0);
  assert.equal(hub2.calls.filter((c) => c.tool === 'propose_edit').length, 1);
  assert.equal(hub2.calls[0].token, hub2.token);
  assert.notEqual(edit.isError, true);
  const payload = parseToolPayload(edit);
  assert.equal(payload.status, 'applied');
  assert.equal(payload.changeId, 'chg_1');
});

test('R-MCP1 (b2): mutating tool retries once on HTTP 401 after hub token rotation', async (t: TestContext) => {
  const { root, stateDir, workspace } = await setupEnv(t);
  const oldToken = 'd'.repeat(64);
  const newToken = 'e'.repeat(64);
  let activeToken = oldToken;

  const hub = await startFakeHub(t, stateDir, workspace, oldToken, (call, _req, res) => {
    if (call.token !== activeToken) {
      res.writeHead(401, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: 'Brak autoryzacji' }));
      return;
    }
    res.writeHead(200, { 'Content-Type': 'application/json' });
    if (call.tool === 'inspect_document') {
      res.end(JSON.stringify({ result: { docId: 'doc_1', docRevision: 1, anchors: [] } }));
      return;
    }
    res.end(JSON.stringify({ result: { status: 'applied', changeId: 'chg_401', docRevision: 2 } }));
  });

  const client = await connectMcp(t, stateDir, root);
  // Populate cachedHub with oldToken.
  const first = await client.callTool({ name: 'inspect_document', arguments: { docId: 'doc_1' } });
  assert.notEqual(first.isError, true);

  // Rotate hub token on the same port and update discovery file.
  activeToken = newToken;
  writeHubDescriptor(
    {
      port: hub.port,
      token: newToken,
      pid: process.pid,
      workspace,
      author: 'r.pr. Jan Testowy',
      startedAt: new Date().toISOString(),
    },
    stateDir,
  );

  const edit = await client.callTool({
    name: 'propose_edit',
    arguments: {
      docId: 'doc_1',
      anchorId: 'p_001',
      oldText: 'A',
      newText: 'B',
      reason: 'Ponowienie po 401.',
    },
  });

  const editCalls = hub.calls.filter((c) => c.tool === 'propose_edit');
  assert.equal(editCalls.length, 2, '401 na pierwszej próbie powinno ponowić wywołanie raz z nowym tokenem');
  assert.equal(editCalls[0].token, oldToken);
  assert.equal(editCalls[1].token, newToken);
  assert.notEqual(edit.isError, true);
  assert.equal(parseToolPayload(edit).status, 'applied');
});

test('R-MCP1 (c): read-only / idempotent open tools retry once after a socket reset and succeed', async (t: TestContext) => {
  const { root, stateDir, workspace } = await setupEnv(t);
  const seenPerTool = new Map<string, number>();

  const hub = await startFakeHub(t, stateDir, workspace, 'c'.repeat(64), (call, req, res) => {
    const count = (seenPerTool.get(call.tool) ?? 0) + 1;
    seenPerTool.set(call.tool, count);
    if (count === 1) {
      req.socket.destroy();
      return;
    }
    res.writeHead(200, { 'Content-Type': 'application/json' });
    if (call.tool === 'open_document') {
      res.end(JSON.stringify({ result: { docId: 'doc_1', fileName: 'Umowa.docx', docRevision: 1, mode: 'review' } }));
    } else if (call.tool === 'inspect_document') {
      res.end(JSON.stringify({ result: { docId: 'doc_1', docRevision: 1, anchors: [] } }));
    } else {
      res.end(JSON.stringify({ result: { docId: 'doc_1', findings: [], summary: { total: 0 } } }));
    }
  });

  const client = await connectMcp(t, stateDir, root);

  const inspect = await client.callTool({ name: 'inspect_document', arguments: { docId: 'doc_1' } });
  assert.notEqual(inspect.isError, true);
  assert.equal(parseToolPayload(inspect).docId, 'doc_1');
  assert.equal(seenPerTool.get('inspect_document'), 2);

  const audit = await client.callTool({ name: 'run_legal_audit', arguments: { docId: 'doc_1' } });
  assert.notEqual(audit.isError, true);
  assert.equal(parseToolPayload(audit).docId, 'doc_1');
  assert.equal(seenPerTool.get('run_legal_audit'), 2);

  const opened = await client.callTool({ name: 'open_document', arguments: { filePath: 'Umowa.docx' } });
  assert.notEqual(opened.isError, true);
  assert.equal(parseToolPayload(opened).fileName, 'Umowa.docx');
  assert.equal(seenPerTool.get('open_document'), 2);

  assert.equal(hub.calls.length, 6);
});

test('R-MCP1 (d): all 9 MCP tools expose additive annotations and rejected hub results set isError: true', async (t: TestContext) => {
  const { root, stateDir, workspace } = await setupEnv(t);
  await startFakeHub(t, stateDir, workspace, 'f'.repeat(64), (_call, _req, res) => {
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ result: { status: 'rejected', reason: 'nie zastosowano: brak kotwicy p_999.' } }));
  });

  const client = await connectMcp(t, stateDir, root);
  const { tools } = await client.listTools();

  const expectedAnnotations: Record<string, {
    readOnlyHint: boolean;
    destructiveHint: boolean;
    idempotentHint: boolean;
    openWorldHint: boolean;
  }> = {
    open_document: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
    inspect_document: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
    propose_edit: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    propose_insert_paragraph: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    propose_comment: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    propose_batch: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    run_legal_audit: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
    apply_typography: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    save_working_copy: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  };

  assert.deepEqual(
    tools.map((tool) => tool.name).sort(),
    Object.keys(expectedAnnotations).sort(),
    'kontrakt 9 narzędzi MCP (8 Trop + addytywne D18 propose_batch) musi pozostać spójny',
  );

  for (const tool of tools) {
    assert.ok(tool.annotations, `narzędzie ${tool.name} musi mieć adnotacje MCP`);
    assert.deepEqual(
      {
        readOnlyHint: tool.annotations.readOnlyHint,
        destructiveHint: tool.annotations.destructiveHint,
        idempotentHint: tool.annotations.idempotentHint,
        openWorldHint: tool.annotations.openWorldHint,
      },
      expectedAnnotations[tool.name],
      `nieoczekiwane adnotacje dla narzędzia ${tool.name}`,
    );
  }

  // Rejected tool result from hub keeps exact payload shape AND adds isError: true.
  const rejected = await client.callTool({
    name: 'propose_edit',
    arguments: { docId: 'doc_1', anchorId: 'p_999', oldText: 'A', newText: 'B', reason: 'Test' },
  });
  assert.equal(rejected.isError, true, 'wynik status: rejected powinien mieć isError: true');
  assert.deepEqual(parseToolPayload(rejected), {
    status: 'rejected',
    reason: 'nie zastosowano: brak kotwicy p_999.',
  });
});

test('R-MCP1 unit: timeout and error classification fail closed for mutating tools', async () => {
  const mkErr = (message: string, props: Record<string, unknown>) =>
    Object.assign(new Error(message), props);

  // Pre-connect errors where the request provably never reached the hub.
  assert.equal(
    isUnreachedConnectionError(new TypeError('fetch failed', { cause: mkErr('connect ECONNREFUSED', { code: 'ECONNREFUSED', syscall: 'connect' }) })),
    true,
  );
  assert.equal(
    isUnreachedConnectionError(new TypeError('fetch failed', {
      cause: new AggregateError(
        [
          mkErr('connect ECONNREFUSED ::1', { code: 'ECONNREFUSED', syscall: 'connect' }),
          mkErr('connect ECONNREFUSED 127.0.0.1', { code: 'ECONNREFUSED', syscall: 'connect' }),
        ],
        'connect ECONNREFUSED',
      ),
    })),
    true,
  );

  // Ambiguous or post-connect errors must fail closed (false).
  assert.equal(
    isUnreachedConnectionError(new TypeError('fetch failed', {
      cause: new AggregateError(
        [
          mkErr('connect ECONNREFUSED', { code: 'ECONNREFUSED', syscall: 'connect' }),
          mkErr('read ECONNRESET', { code: 'ECONNRESET', syscall: 'read' }),
        ],
        'mixed',
      ),
    })),
    false,
  );
  assert.equal(isUnreachedConnectionError(new AggregateError([], 'empty')), false);
  assert.equal(isUnreachedConnectionError(mkErr('other side closed', { code: 'UND_ERR_SOCKET' })), false);
  assert.equal(isUnreachedConnectionError(mkErr('read ECONNRESET', { code: 'ECONNRESET', syscall: 'read' })), false);
  assert.equal(isUnreachedConnectionError(mkErr('write EPIPE', { code: 'EPIPE', syscall: 'write' })), false);
  assert.equal(isUnreachedConnectionError(mkErr('headers timeout', { code: 'UND_ERR_HEADERS_TIMEOUT' })), false);
  assert.equal(isUnreachedConnectionError(Object.assign(new Error('timeout'), { name: 'TimeoutError' })), false);
  assert.equal(isUnreachedConnectionError(new Error('unknown')), false);

  const hubDesc: HubDescriptor = {
    port: 43123,
    token: '9'.repeat(64),
    pid: process.pid,
    workspace: '/sprawy/test',
    author: 'r.pr. Jan Testowy',
    startedAt: '2026-12-08T12:00:00.000Z',
  };

  // Timeout on mutating tool: zero retries, returns rejected + unknown-outcome + inspect_document guidance.
  let timeoutCalls = 0;
  const timeoutCaller = createHubToolCaller({
    resolveHub: async () => hubDesc,
    fetchImpl: async () => {
      timeoutCalls++;
      throw Object.assign(new Error('The operation was aborted due to timeout'), { name: 'TimeoutError' });
    },
  });
  const timeoutRes = (await timeoutCaller('propose_edit', { docId: 'doc_1' })) as { status: string; reason: string };
  assert.equal(timeoutCalls, 1, 'timeout na mutacji nie może być ponowiony');
  assert.equal(timeoutRes.status, 'rejected');
  assertUnknownOutcomeReason(timeoutRes.reason);
  assert.match(timeoutRes.reason, /limit czasu/i);

  // Timeout on read-only tool: allowed to retry once.
  let roTimeoutCalls = 0;
  const roCaller = createHubToolCaller({
    resolveHub: async () => hubDesc,
    fetchImpl: async () => {
      roTimeoutCalls++;
      if (roTimeoutCalls === 1) {
        throw Object.assign(new Error('The operation was aborted due to timeout'), { name: 'TimeoutError' });
      }
      return new Response(JSON.stringify({ result: { docId: 'doc_1', anchors: [] } }), { status: 200 });
    },
  });
  const roRes = (await roCaller('inspect_document', { docId: 'doc_1' })) as { docId: string };
  assert.equal(roTimeoutCalls, 2);
  assert.equal(roRes.docId, 'doc_1');

  // ECONNREFUSED on attempt 0, then ambiguous socket reset on attempt 1 -> unknown outcome (no 3rd attempt).
  let mixedCalls = 0;
  const mixedCaller = createHubToolCaller({
    resolveHub: async () => ({ ...hubDesc, port: mixedCalls === 0 ? 43123 : 43124 }),
    fetchImpl: async () => {
      mixedCalls++;
      if (mixedCalls === 1) {
        throw new TypeError('fetch failed', { cause: mkErr('connect ECONNREFUSED', { code: 'ECONNREFUSED', syscall: 'connect' }) });
      }
      throw new TypeError('fetch failed', { cause: mkErr('other side closed', { code: 'UND_ERR_SOCKET' }) });
    },
  });
  const mixedRes = (await mixedCaller('propose_edit', { docId: 'doc_1' })) as { status: string; reason: string };
  assert.equal(mixedCalls, 2);
  assert.equal(mixedRes.status, 'rejected');
  assertUnknownOutcomeReason(mixedRes.reason);

  // ECONNREFUSED on both attempts -> plain connection refusal (request never reached the hub).
  let deadCalls = 0;
  const deadCaller = createHubToolCaller({
    resolveHub: async () => hubDesc,
    fetchImpl: async () => {
      deadCalls++;
      throw new TypeError('fetch failed', { cause: mkErr('connect ECONNREFUSED', { code: 'ECONNREFUSED', syscall: 'connect' }) });
    },
  });
  const deadRes = (await deadCaller('propose_edit', { docId: 'doc_1' })) as { status: string; reason: string };
  assert.equal(deadCalls, 2);
  assert.equal(deadRes.status, 'rejected');
  assert.match(deadRes.reason, /Nie udało się połączyć z hubem/);
  assert.doesNotMatch(deadRes.reason, /nieznany/i);
});


test('D19b: a hub result with an unknown status, a missing field or a non-object root reaches the agent unchanged (no isError)', async (t: TestContext) => {
  const { root, stateDir, workspace } = await setupEnv(t);
  const batch = { status: 'partially_applied', steps: [{ stepId: 's1', status: 'skipped', extra: { nowe: true } }] };
  const audit = ['tablica', 1, null];
  await startFakeHub(t, stateDir, workspace, 'd'.repeat(64), (call, _req, res) => {
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ result: call.tool === 'propose_batch' ? batch : audit }));
  });
  const client = await connectMcp(t, stateDir, root);

  const batchResponse = await client.callTool({
    name: 'propose_batch',
    arguments: { docId: 'doc_1', steps: [{ stepId: 's1', tool: 'propose_comment', args: { anchorId: 'p_001', quote: 'x', body: 'y', category: 'question' } }] },
  });
  assert.notEqual(batchResponse.isError, true, JSON.stringify(batchResponse.content));
  assert.deepEqual(parseToolPayload(batchResponse), batch);
  assert.deepEqual(batchResponse.structuredContent, batch);

  const auditResponse = await client.callTool({ name: 'run_legal_audit', arguments: { docId: 'doc_1' } });
  assert.notEqual(auditResponse.isError, true, JSON.stringify(auditResponse.content));
  assert.deepEqual(JSON.parse((auditResponse.content as Array<{ text: string }>)[0].text), audit);
  assert.deepEqual(auditResponse.structuredContent, { result: audit });
});
