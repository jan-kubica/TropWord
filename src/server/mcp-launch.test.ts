import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs/promises';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import test, { type TestContext } from 'node:test';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import { spawnHubProcess } from './hub-process';

const packageRoot = fileURLToPath(new URL('../../', import.meta.url));
const stdioEntry = path.join(packageRoot, 'src/mcp/stdio-server.ts');
const binEntry = path.join(packageRoot, 'bin/lex-docx-mcp.mjs');
const TOOLS = [
  'apply_typography', 'inspect_document', 'open_document', 'propose_batch', 'propose_comment',
  'propose_edit', 'propose_insert_paragraph', 'run_legal_audit', 'save_working_copy',
];

async function freePort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const probe = net.createServer();
    probe.once('error', reject);
    probe.listen(0, '127.0.0.1', () => {
      const { port } = probe.address() as net.AddressInfo;
      probe.close(() => resolve(port));
    });
  });
}

interface Setup {
  home: string;
  stateDir: string;
  workspace: string;
  env: Record<string, string>;
  port: number;
}

/** A synthetic "user home" (cwd of the MCP client), a state dir, a UI dir and a workspace with one synthetic contract. */
async function setup(t: TestContext): Promise<Setup> {
  const home = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh3-'));
  const stateDir = path.join(home, 'state');
  const uiDir = path.join(home, 'ui');
  const workspace = path.join(home, 'sprawy');
  await fs.mkdir(uiDir);
  await fs.mkdir(workspace);
  await fs.writeFile(path.join(uiDir, 'index.html'), '<!doctype html><title>UI</title>');
  const [sample] = await generateSampleDocxBytes();
  await fs.writeFile(path.join(workspace, 'Umowa_testowa.docx'), sample.bytes);
  const port = await freePort();
  t.after(async () => {
    await stopHubs(stateDir);
    await fs.rm(home, { recursive: true, force: true });
  });
  return {
    home, stateDir, workspace, port,
    env: { ...(process.env as Record<string, string>), LEX_HUB_STATE_DIR: stateDir, LEX_UI_DIR: uiDir },
  };
}

async function stopHubs(stateDir: string) {
  let names: string[] = [];
  try { names = await fs.readdir(stateDir); } catch { return; }
  for (const name of names.filter((n) => /^hub-\d+\.json$/.test(n))) {
    try {
      const { pid } = JSON.parse(await fs.readFile(path.join(stateDir, name), 'utf8'));
      process.kill(pid, 'SIGTERM');
      for (let i = 0; i < 50; i++) {
        try { process.kill(pid, 0); } catch { break; }
        await new Promise((resolve) => setTimeout(resolve, 100));
      }
    } catch { /* already gone */ }
  }
}

async function connect(t: TestContext, s: Setup, args: string[], entry: string[] = ['--import', import.meta.resolve('tsx'), stdioEntry]) {
  const transport = new StdioClientTransport({
    command: process.execPath, args: [...entry, ...args], cwd: s.home, env: s.env, stderr: 'pipe',
  });
  const client = new Client({ name: 'lexdocx-rh3', version: '1' });
  await client.connect(transport);
  t.after(() => client.close());
  return client;
}

async function call(client: Client, name: string, args: Record<string, unknown>) {
  const response = await client.callTool({ name, arguments: args });
  const [payload] = response.content as Array<{ type: string; text: string }>;
  return JSON.parse(payload.text);
}

test('RH3 MCP started from an unrelated directory honours --workspace/--port/--author and starts the hub itself', async (t: TestContext) => {
  const s = await setup(t);
  const client = await connect(t, s, ['--workspace', s.workspace, '--port', String(s.port), '--author', 'r.pr. Ewa Testowa', '--no-open']);
  const tools = (await client.listTools()).tools.map((tool) => tool.name).sort();
  assert.deepEqual(tools, TOOLS);

  const opened = await call(client, 'open_document', { filePath: 'Umowa_testowa.docx' });
  assert.equal(opened.status, undefined, JSON.stringify(opened));
  assert.equal(opened.fileName, 'Umowa_testowa.docx');
  assert.ok(opened.docId);

  const descriptor = JSON.parse(await fs.readFile(path.join(s.stateDir, `hub-${s.port}.json`), 'utf8'));
  assert.equal(descriptor.port, s.port);
  assert.equal(descriptor.workspace, await fs.realpath(s.workspace));
  assert.equal(descriptor.author, 'r.pr. Ewa Testowa');
  assert.equal((await fs.stat(path.join(s.stateDir, `hub-${s.port}.json`))).mode & 0o777, 0o600);
  await assert.rejects(fs.access(path.join(s.home, '.lex-docx-hub.token')));

  // --print-url prints a fresh one-time browser URL for the running hub and exits 0.
  const printed = await new Promise<{ code: number | null; out: string }>((resolve, reject) => {
    const child = spawn(process.execPath, ['--import', import.meta.resolve('tsx'), stdioEntry, '--print-url', '--no-open', '--port', String(s.port)],
      { cwd: s.home, env: s.env, stdio: ['ignore', 'pipe', 'pipe'] });
    let out = '';
    child.stdout.on('data', (chunk) => { out += chunk; });
    child.once('error', reject);
    child.once('exit', (code) => resolve({ code, out }));
  });
  assert.equal(printed.code, 0, printed.out);
  assert.match(printed.out, new RegExp(`http://127\\.0\\.0\\.1:${s.port}/#token=[a-f0-9]{64}`));
  assert.ok(!printed.out.includes(descriptor.token), 'adres nie może zawierać tokenu sesji');
});

test('RH3 two MCP threads on the same port share one hub (no EADDRINUSE)', async (t: TestContext) => {
  const s = await setup(t);
  const args = ['--workspace', s.workspace, '--port', String(s.port), '--no-open'];
  const [a, b] = await Promise.all([connect(t, s, args), connect(t, s, args)]);
  const [openedA, openedB] = await Promise.all([
    call(a, 'open_document', { filePath: 'Umowa_testowa.docx' }),
    call(b, 'open_document', { filePath: 'Umowa_testowa.docx' }),
  ]);
  assert.equal(openedA.status, undefined, JSON.stringify(openedA));
  assert.equal(openedB.status, undefined, JSON.stringify(openedB));
  assert.equal(openedA.docId, openedB.docId);
  const descriptors = (await fs.readdir(s.stateDir)).filter((name) => /^hub-\d+\.json$/.test(name));
  assert.deepEqual(descriptors, [`hub-${s.port}.json`]);
});

test('RH3 a hub on the requested port with another workspace is refused with a sentence naming both folders', async (t: TestContext) => {
  const s = await setup(t);
  const first = await connect(t, s, ['--workspace', s.workspace, '--port', String(s.port), '--no-open']);
  assert.equal((await call(first, 'open_document', { filePath: 'Umowa_testowa.docx' })).status, undefined);
  const other = path.join(s.home, 'inne-sprawy');
  await fs.mkdir(other);
  const second = await connect(t, s, ['--workspace', other, '--port', String(s.port), '--no-open']);
  const refused = await call(second, 'open_document', { filePath: 'Umowa_testowa.docx' });
  assert.equal(refused.status, 'rejected');
  assert.match(refused.reason, /pracuje na katalogu/);
  assert.ok(refused.reason.includes(await fs.realpath(s.workspace)));
  assert.ok(refused.reason.includes(other));
});

test('RH3 without a hub and without --workspace the tool answers rejected and says what to pass', async (t: TestContext) => {
  const s = await setup(t);
  const client = await connect(t, s, ['--no-open']);
  const refused = await call(client, 'open_document', { filePath: 'Umowa_testowa.docx' });
  assert.equal(refused.status, 'rejected');
  assert.match(refused.reason, /--workspace/);
  assert.match(refused.reason, /Nie znaleziono działającego huba/);
});

test('RH3 package.json declares a lex-docx-mcp bin that starts the MCP server from any directory', async (t: TestContext) => {
  const pkg = JSON.parse(await fs.readFile(path.join(packageRoot, 'package.json'), 'utf8'));
  assert.equal(pkg.bin?.['lex-docx-mcp'], 'bin/lex-docx-mcp.mjs');
  const mode = (await fs.stat(binEntry)).mode;
  assert.ok((mode & 0o111) !== 0, 'plik bin musi być wykonywalny');
  const s = await setup(t);
  const client = await connect(t, s, ['--no-open'], [binEntry]);
  assert.deepEqual((await client.listTools()).tools.map((tool) => tool.name).sort(), TOOLS);
});

test('RH9 a relative LEX_HUB_STATE_DIR means the same directory for the MCP server and the hub it starts', async (t: TestContext) => {
  const s = await setup(t);
  const relative = `rh9-state-${process.pid}-${Date.now()}`;
  // Pre-fix the hub (cwd = package root) resolved the name against another directory: clean up both places.
  t.after(async () => {
    await stopHubs(path.join(packageRoot, relative));
    await fs.rm(path.join(packageRoot, relative), { recursive: true, force: true });
  });
  const s2: Setup = { ...s, env: { ...s.env, LEX_HUB_STATE_DIR: relative } };
  const client = await connect(t, s2, ['--workspace', s.workspace, '--port', String(s.port), '--no-open']);
  const opened = await call(client, 'open_document', { filePath: 'Umowa_testowa.docx' });
  assert.equal(opened.status, undefined, JSON.stringify(opened));
  const descriptorPath = path.join(s.home, relative, `hub-${s.port}.json`);
  assert.equal(JSON.parse(await fs.readFile(descriptorPath, 'utf8')).port, s.port);
  await assert.rejects(fs.access(path.join(packageRoot, relative)), 'hub nie może zapisać stanu w katalogu pakietu');
  await stopHubs(path.join(s.home, relative));
});

test('RH9 the hub log kept by the MCP server holds no launch URL and no token', async (t: TestContext) => {
  const s = await setup(t);
  const client = await connect(t, s, ['--workspace', s.workspace, '--port', String(s.port), '--no-open']);
  const opened = await call(client, 'open_document', { filePath: 'Umowa_testowa.docx' });
  assert.equal(opened.status, undefined, JSON.stringify(opened));
  const log = await fs.readFile(path.join(s.stateDir, 'hub-start.log'), 'utf8');
  assert.match(log, /Listening on http:\/\/127\.0\.0\.1:\d+/);
  assert.ok(!log.includes('#token='), `dziennik huba zawiera adres z tokenem:\n${log}`);
  assert.ok(!/[a-f0-9]{32,}/i.test(log), `dziennik huba zawiera ciąg przypominający token:\n${log}`);
  const descriptor = JSON.parse(await fs.readFile(path.join(s.stateDir, `hub-${s.port}.json`), 'utf8'));
  assert.ok(!log.includes(descriptor.token));
});

test('RH8 after the hub restarts on the same port with a new token the MCP server re-reads the state file and retries once', async (t: TestContext) => {
  const s = await setup(t);
  const client = await connect(t, s, ['--workspace', s.workspace, '--port', String(s.port), '--no-open']);
  const first = await call(client, 'open_document', { filePath: 'Umowa_testowa.docx' });
  assert.equal(first.status, undefined, JSON.stringify(first));
  const oldToken = JSON.parse(await fs.readFile(path.join(s.stateDir, `hub-${s.port}.json`), 'utf8')).token;
  await stopHubs(s.stateDir);

  const newToken = 'c'.repeat(64);
  const restarted = await spawnHubProcess(['--port', String(s.port), '--no-open', '--workspace', s.workspace], {
    cwd: s.home, env: { ...s.env, LEX_HUB_TOKEN: newToken },
  });
  t.after(() => restarted.stop());
  assert.notEqual(oldToken, newToken);

  // The MCP server still holds the old token: the hub answers 401, the server must look again once.
  const again = await call(client, 'open_document', { filePath: 'Umowa_testowa.docx' });
  assert.equal(again.status, undefined, JSON.stringify(again));
  assert.equal(again.fileName, 'Umowa_testowa.docx');
  // A later call keeps working with the refreshed connection.
  const inspected = await call(client, 'inspect_document', { docId: again.docId });
  assert.equal(inspected.status, undefined, JSON.stringify(inspected).slice(0, 200));
});

test('P1-8 --print-url without --no-open only prints a valid, unused one-time URL and never opens a browser', async (t: TestContext) => {
  if (process.platform === 'win32') return t.skip('fake opener uses a POSIX shell script');
  const s = await setup(t);
  const client = await connect(t, s, ['--workspace', s.workspace, '--port', String(s.port), '--no-open']);
  assert.equal((await call(client, 'open_document', { filePath: 'Umowa_testowa.docx' })).status, undefined);

  // Fake browser openers first on PATH: any attempt to open a browser leaves a marker file.
  const fakeBin = path.join(s.home, 'fake-bin');
  const marker = path.join(s.home, 'browser-opened.txt');
  await fs.mkdir(fakeBin);
  for (const opener of ['open', 'xdg-open']) {
    await fs.writeFile(path.join(fakeBin, opener), `#!/bin/sh\necho "$@" >> "${marker}"\n`, { mode: 0o755 });
  }
  const env = { ...s.env, PATH: `${fakeBin}${path.delimiter}${process.env.PATH ?? ''}` };
  const printed = await new Promise<{ code: number | null; out: string }>((resolve, reject) => {
    const child = spawn(process.execPath, ['--import', import.meta.resolve('tsx'), stdioEntry, '--print-url', '--port', String(s.port)],
      { cwd: s.home, env, stdio: ['ignore', 'pipe', 'pipe'] });
    let out = '';
    child.stdout.on('data', (chunk) => { out += chunk; });
    child.once('error', reject);
    child.once('exit', (code) => resolve({ code, out }));
  });
  assert.equal(printed.code, 0, printed.out);
  const url = printed.out.trim();
  const match = url.match(new RegExp(`^http://127\\.0\\.0\\.1:${s.port}/#token=([a-f0-9]{64})$`));
  assert.ok(match, `unexpected stdout: ${printed.out}`);

  await new Promise((resolve) => setTimeout(resolve, 500)); // a detached opener would have run by now
  await assert.rejects(fs.access(marker), 'the browser opener must not be invoked by --print-url');

  // The printed token is still unused: the first exchange succeeds, the second is refused.
  const exchange = () => fetch(`http://127.0.0.1:${s.port}/api/auth/exchange`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ token: match![1] }),
  });
  assert.equal((await exchange()).status, 200);
  assert.equal((await exchange()).status, 401);
});
