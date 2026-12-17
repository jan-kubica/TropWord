import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { listHubDescriptors, removeHubDescriptor, writeHubDescriptor, type HubDescriptor } from '../hub/discovery';
import { chooseHub, parseMcpArgs, redactSecrets } from '../mcp/hub-connection';
import { spawnHubProcess } from './hub-process';

function descriptor(overrides: Partial<HubDescriptor>): HubDescriptor {
  return {
    port: 43123, token: 'x'.repeat(64), pid: process.pid, workspace: '/sprawy/a', author: 'r.pr. A',
    startedAt: '2026-12-03T10:00:00.000Z', ...overrides,
  };
}

test('RH3 parseMcpArgs reads every documented flag, also in --flag=value form, relative to the client cwd', () => {
  const parsed = parseMcpArgs(
    ['--workspace', 'sprawy', '--port=43123', '--author', 'r.pr. Jan Kowalski', '--no-open', '--print-url', '--dziwny'],
    '/home/jan',
  );
  assert.deepEqual(parsed, {
    workspace: '/home/jan/sprawy', port: 43123, author: 'r.pr. Jan Kowalski',
    noOpen: true, printUrl: true, waitForTasks: false, unknown: ['--dziwny'],
  });
  assert.equal(parseMcpArgs(['--workspace', '/abs/sprawy'], '/home/jan').workspace, '/abs/sprawy');
  assert.equal(parseMcpArgs(['--port', '0']).port, undefined);
  assert.throws(() => parseMcpArgs(['--port', 'abc']), /Nieprawidłowy numer portu „abc”/);
  assert.throws(() => parseMcpArgs(['--port', '70000']), /Nieprawidłowy numer portu „70000”/);
  assert.throws(() => parseMcpArgs(['--workspace']), /Brak wartości dla --workspace/);
  assert.throws(() => parseMcpArgs(['--author', '--no-open']), /Brak wartości dla --author/);
});

test('RH3 chooseHub matches by port and by real workspace and reports a workspace mismatch', () => {
  const a = descriptor({ port: 1111, workspace: '/sprawy/a', startedAt: '2026-12-03T10:00:00.000Z' });
  const b = descriptor({ port: 2222, workspace: '/sprawy/b', startedAt: '2026-12-03T11:00:00.000Z' });
  assert.deepEqual(chooseHub([b, a], {}), { kind: 'found', hub: b });
  assert.deepEqual(chooseHub([b, a], { port: 1111 }), { kind: 'found', hub: a });
  assert.deepEqual(chooseHub([b, a], { workspace: '/sprawy/a' }), { kind: 'found', hub: a });
  assert.deepEqual(chooseHub([b, a], { port: 1111, workspace: '/sprawy/a' }), { kind: 'found', hub: a });
  assert.deepEqual(chooseHub([b, a], { port: 3333 }), { kind: 'none' });
  assert.deepEqual(chooseHub([b, a], { workspace: '/sprawy/c' }), { kind: 'none' });
  assert.deepEqual(chooseHub([b, a], { port: 1111, workspace: '/sprawy/c' }), { kind: 'mismatch', hub: a, requested: '/sprawy/c' });
  assert.deepEqual(chooseHub([], { port: 1111 }), { kind: 'none' });
});

test('RH1 discovery files: 0600 in a 0700 directory, stale pids dropped, loose permissions and strangers ignored', async (t: TestContext) => {
  const base = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-disc-'));
  t.after(() => fs.rm(base, { recursive: true, force: true }));
  const dir = path.join(base, 'state');
  const file = writeHubDescriptor(descriptor({ port: 4001 }), dir);
  assert.equal((await fs.stat(file)).mode & 0o777, 0o600);
  assert.equal((await fs.stat(dir)).mode & 0o777, 0o700);
  assert.deepEqual(listHubDescriptors(dir).map((d) => d.port), [4001]);

  // A hub that died without cleaning up is removed from the listing and from disk.
  const dead = writeHubDescriptor(descriptor({ port: 4002, pid: 2 ** 22 + 12345 }), dir);
  assert.deepEqual(listHubDescriptors(dir).map((d) => d.port), [4001]);
  await assert.rejects(fs.access(dead));

  // A descriptor readable by other users is not trusted.
  const loose = writeHubDescriptor(descriptor({ port: 4003 }), dir);
  await fs.chmod(loose, 0o644);
  assert.deepEqual(listHubDescriptors(dir).map((d) => d.port), [4001]);

  // Removal only for the owning pid.
  removeHubDescriptor(4001, process.pid + 1, dir);
  assert.equal(listHubDescriptors(dir).length, 1);
  removeHubDescriptor(4001, process.pid, dir);
  assert.equal(listHubDescriptors(dir).length, 0);

  // A non-descriptor JSON file is skipped without throwing.
  await fs.writeFile(path.join(dir, 'hub-4004.json'), '{"nonsense":true}', { mode: 0o600 });
  assert.deepEqual(listHubDescriptors(dir), []);
});

test('RH9 redactSecrets hides launch URLs and token-like strings but keeps the rest of the line', () => {
  const token = 'ab12'.repeat(16);
  assert.equal(
    redactSecrets(`[LexDocx Hub] Otwórz: http://127.0.0.1:43123/#token=${token} (workspace: /sprawy)`),
    '[LexDocx Hub] Otwórz: http://127.0.0.1:43123/#token=[ukryto] (workspace: /sprawy)',
  );
  assert.equal(redactSecrets(`token sesji ${token} koniec`), 'token sesji [ukryto] koniec');
  assert.equal(redactSecrets('port 43123, pid 1234, abc123'), 'port 43123, pid 1234, abc123');
});

test('RH9 a hub started with --no-print-token prints no launch URL (its log is returned to the agent on failure)', async (t: TestContext) => {
  const cwd = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh9-'));
  const uiDir = path.join(cwd, 'ui');
  await fs.mkdir(uiDir);
  await fs.writeFile(path.join(uiDir, 'index.html'), '<!doctype html><title>UI</title>');
  const hub = await spawnHubProcess(['--port', '0', '--no-open', '--no-print-token', '--workspace', path.join(cwd, 'sprawy')], {
    cwd, env: { LEX_HUB_STATE_DIR: path.join(cwd, 'state'), LEX_UI_DIR: uiDir },
  });
  t.after(async () => { await hub.stop(); await fs.rm(cwd, { recursive: true, force: true }); });
  await new Promise((resolve) => setTimeout(resolve, 300));
  assert.ok(!hub.output().includes('#token='), hub.output());
  assert.match(hub.output(), /nie jest wypisywany do dziennika/);
});

test('RH3 a hub without a built UI still serves the API and says exactly which file is missing', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-noui-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const missingUi = path.join(os.tmpdir(), `lexdocx-brak-dist-${path.basename(workspace)}`); // outside the workspace (RH12)
  const hub = await createServer({ workspace, port: 0, uiDir: missingUi });
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const page = await fetch(origin + '/');
  assert.equal(page.status, 503);
  const text = await page.text();
  assert.ok(text.includes(path.join(missingUi, 'index.html')), text);
  assert.match(text, /npm run build/);
  assert.equal((await fetch(origin + '/api/health')).status, 200);
});
