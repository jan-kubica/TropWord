/**
 * Prebuilt hub (dist/hub.mjs and friends, scripts/build-server.mjs) and the single test-file list
 * (scripts/list-tests.mjs) used by `npm test` and every CI test job.
 */
import assert from 'node:assert/strict';
import { spawn, spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { after } from 'node:test';
import { Worker } from 'node:worker_threads';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { hubEntryArgs } from '../src/mcp/hub-connection';
import { findPackageRoot, freshPrebuilt, isServerBundleFile } from '../src/hub/prebuilt.mjs';
import { ROOT, SOFFICE_PATTERN, TEST_GLOBS, listAllTests, partitionTests } from './list-tests.mjs';

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const tempDirs: string[] = [];
after(() => {
  for (const dir of tempDirs) fs.rmSync(dir, { recursive: true, force: true });
});
function tempDir(prefix: string): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
  tempDirs.push(dir);
  return dir;
}

// ---------------------------------------------------------------------------------------------------------------
// Single source of truth for test files

/** The seven globs that package.json and ci.yml each listed separately before scripts/list-tests.mjs. */
const LEGACY_GLOBS = [
  'src/core/*.test.ts', 'src/components/*.test.ts', 'src/hub/*.test.ts', 'src/server/*.test.ts',
  'tests/engine-gate/*.test.ts', 'tests/acceptance/*.test.ts', 'tests/helpers/*.test.ts',
];

test('PB-01 the test list keeps every file of the old globs, and the plain/soffice buckets partition it exactly', () => {
  assert.equal(ROOT, repoRoot);
  const { all, plain, soffice } = partitionTests();
  const legacy = new Set(LEGACY_GLOBS.flatMap((glob) => fs.globSync(glob, { cwd: repoRoot })).map((f) => f.split(path.sep).join('/')));
  for (const glob of LEGACY_GLOBS) assert.ok(TEST_GLOBS.includes(glob), `${glob} is still listed`);
  for (const file of legacy) assert.ok(all.includes(file), `${file} (old glob) is in the list`);
  assert.ok(all.includes('scripts/prebuilt.test.ts'), 'this file is in the list too');
  assert.deepEqual(all, [...new Set(all)].sort(), 'sorted, no duplicates');
  assert.deepEqual(listAllTests(), all);

  const overlap = plain.filter((file) => soffice.includes(file));
  assert.deepEqual(overlap, [], 'no file in both buckets');
  assert.deepEqual([...plain, ...soffice].sort(), all, 'every file in exactly one bucket');
  assert.equal(plain.length + soffice.length, all.length);
  assert.ok(soffice.length > 0 && plain.length > soffice.length);
});

/** A broader, independent check than SOFFICE_PATTERN (spelled out by parts so this file itself does not match). */
const OFFICE = 'soff' + 'ice';
const LIBREOFFICE_USE = new RegExp(`convertTo${'Pdf'}\\(|${OFFICE.toUpperCase()}|['"\`]${OFFICE}['"\`]`);

test('PB-02 every test file that runs LibreOffice is in the soffice bucket (and only those)', () => {
  const { all, soffice } = partitionTests();
  for (const file of all) {
    if (file === 'scripts/prebuilt.test.ts') continue; // names the helper's exports; checked separately below
    const source = fs.readFileSync(path.join(repoRoot, file), 'utf8');
    const callsLibreOffice = LIBREOFFICE_USE.test(source);
    assert.equal(soffice.includes(file), callsLibreOffice, `${file}: soffice bucket ${soffice.includes(file)} vs LibreOffice use ${callsLibreOffice}`);
  }
  // Known LibreOffice users at the time of writing: a regression here means a file silently left the soffice job.
  for (const file of [
    'src/core/r6-b3-heading-styles.test.ts', 'tests/acceptance/r4-folio-markup.test.ts',
    'tests/acceptance/r7a-word-files.test.ts', 'tests/acceptance/r-wc6-wordcraft-roundtrip.test.ts',
  ]) assert.ok(soffice.includes(file), file);
  // Only the lock functions of the helper: no LibreOffice needed.
  assert.ok(!soffice.includes('tests/acceptance/soffice-lock.test.ts'));
  assert.ok(SOFFICE_PATTERN.test(`spawnSync('${OFFICE}', ['--version'])`));
  assert.ok(!soffice.includes('scripts/prebuilt.test.ts'), 'this file needs no LibreOffice');
});

test('PB-03 package.json and ci.yml take their test files only from scripts/run-tests.mjs (no second copy of the globs)', () => {
  const pkg = JSON.parse(fs.readFileSync(path.join(repoRoot, 'package.json'), 'utf8')) as { scripts: Record<string, string> };
  assert.match(pkg.scripts.test, /^node scripts\/run-tests\.mjs$/);
  assert.equal(pkg.scripts['test:ooxml'], undefined, 'the legacy ooxml engine is gone (D16)');
  for (const [name, script] of Object.entries(pkg.scripts)) {
    if (name === 'test') assert.doesNotMatch(script, /\*\.test\.ts/, name);
  }
  const ci = fs.readFileSync(path.join(repoRoot, '.github/workflows/ci.yml'), 'utf8');
  assert.doesNotMatch(ci, /\*\.test\.ts/, 'ci.yml lists no test globs of its own');
  assert.match(ci, /node scripts\/run-tests\.mjs --bucket plain --shard \$\{\{ matrix\.shard \}\}\/4/);
  // The soffice job runs the LibreOffice files through the npm script.
  assert.match(ci, /npm test -- --bucket soffice/);
  // The legacy ooxml engine and its CI jobs are gone (D16).
  assert.doesNotMatch(ci, /test-ooxml|LEXDOCX_ENGINE|LEXDOCX_UI|LEXDOCX_ACCEPTANCE_ENGINES/);
  // Only the soffice job installs LibreOffice.
  assert.equal(ci.match(/apt-get .*install .*libreoffice-writer/g)?.length, 1);
});

// ---------------------------------------------------------------------------------------------------------------
// Prebuilt bundles

test('PB-04 findPackageRoot and freshPrebuilt: missing, partial, stale or disabled builds fall back to the sources', () => {
  assert.equal(findPackageRoot(import.meta.url), repoRoot);
  assert.equal(findPackageRoot(pathToFileURL(path.join(repoRoot, 'dist', 'hub.mjs'))), repoRoot);

  const pkg = tempDir('lex-prebuilt-');
  fs.writeFileSync(path.join(pkg, 'package.json'), '{"name":"tropword"}');
  fs.mkdirSync(path.join(pkg, 'src'));
  fs.mkdirSync(path.join(pkg, 'dist'));
  const input = path.join(pkg, 'src', 'a.ts');
  fs.writeFileSync(input, 'export {}');
  const bundle = path.join(pkg, 'dist', 'hub.mjs');
  assert.equal(freshPrebuilt(pkg, 'hub.mjs', {}), null, 'no bundle');
  fs.writeFileSync(bundle, '');
  assert.equal(freshPrebuilt(pkg, 'hub.mjs', {}), null, 'bundle without manifest (build stopped half-way)');
  fs.writeFileSync(path.join(pkg, 'dist', 'prebuilt.json'), JSON.stringify({ entries: { 'hub.mjs': ['src/a.ts', 'package.json'] } }));
  const old = new Date(Date.now() - 60_000);
  fs.utimesSync(input, old, old);
  fs.utimesSync(path.join(pkg, 'package.json'), old, old);
  assert.equal(freshPrebuilt(pkg, 'hub.mjs', {}), bundle, 'fresh');
  assert.equal(freshPrebuilt(pkg, 'hub.mjs', { LEX_NO_PREBUILT: '1' }), null, 'disabled');
  assert.equal(freshPrebuilt(pkg, 'mcp-stdio.mjs', {}), null, 'not in the manifest');
  assert.deepEqual(hubEntryArgs(pkg, {}), { args: [bundle], prebuilt: true });

  const later = new Date(Date.now() + 60_000);
  fs.utimesSync(input, later, later);
  assert.equal(freshPrebuilt(pkg, 'hub.mjs', {}), null, 'a source file changed after the build');
  const fallback = hubEntryArgs(pkg, {});
  assert.equal(fallback.prebuilt, false);
  assert.equal(fallback.args[0], '--import');
  assert.match(fallback.args[1], /tsx/);
  assert.equal(fallback.args[2], path.join(pkg, 'server.ts'));
  fs.rmSync(input);
  assert.equal(freshPrebuilt(pkg, 'hub.mjs', {}), null, 'a source file vanished');
});

test('PB-05 the hub never serves its own bundles from dist/', () => {
  for (const name of ['hub.mjs', 'hub.bundle.mjs', 'HUB.BUNDLE.MJS.MAP', 'prebuilt.json', 'pdf-worker.mjs']) assert.ok(isServerBundleFile(name), name);
  for (const name of ['index.html', 'assets/index-abc.js', 'assets/x.mjs', 'favicon.png', 'fonts/a.woff2']) assert.ok(!isServerBundleFile(name), name);
});

/** A throw-away package: package.json, node_modules (link to this checkout's), a marker UI and the bundles. */
function buildTempPackage(): { pkg: string; dist: string; marker: string } {
  const pkg = tempDir('lex-hub-pkg-');
  fs.writeFileSync(path.join(pkg, 'package.json'), JSON.stringify({ name: 'tropword', type: 'module' }));
  fs.symlinkSync(path.join(repoRoot, 'node_modules'), path.join(pkg, 'node_modules'), 'dir');
  const dist = path.join(pkg, 'dist');
  fs.mkdirSync(dist);
  const marker = `prebuilt-hub-ui-${process.pid}-${Date.now()}`;
  fs.writeFileSync(path.join(dist, 'index.html'), `<!doctype html><title>${marker}</title><div id="root"></div>`);
  const built = spawnSync(process.execPath, [path.join(repoRoot, 'scripts/build-server.mjs'), '--outdir', dist], { encoding: 'utf8' });
  assert.equal(built.status, 0, built.stderr);
  const manifest = JSON.parse(fs.readFileSync(path.join(dist, 'prebuilt.json'), 'utf8')) as { entries: Record<string, string[]> };
  assert.deepEqual(Object.keys(manifest.entries).sort(), ['compare-worker.mjs', 'hub.mjs', 'mcp-stdio.mjs', 'pdf-worker.mjs']);
  assert.ok(manifest.entries['hub.mjs'].includes('server.ts'));
  assert.ok(manifest.entries['hub.mjs'].includes('src/hub/compare-worker-main.ts'), 'workers count for the hub');
  assert.ok(manifest.entries['mcp-stdio.mjs'].includes('src/mcp/stdio-server.ts'));
  for (const launcher of Object.keys(manifest.entries)) {
    assert.ok(fs.existsSync(path.join(dist, launcher)), launcher);
    assert.ok(fs.existsSync(path.join(dist, launcher.replace(/\.mjs$/, '.bundle.mjs'))), launcher);
  }
  // No tsx in any bundle: it is a dev dependency used only for the source fallback.
  for (const file of fs.readdirSync(dist).filter((name) => name.endsWith('.bundle.mjs'))) {
    assert.doesNotMatch(fs.readFileSync(path.join(dist, file), 'utf8'), /from ["']tsx|import\(["']tsx/, file);
  }
  return { pkg, dist, marker };
}

const tempPackage = buildTempPackage();

test('PB-06 node dist/hub.mjs started from another cwd finds dist/index.html of its own package and answers /api/health', async () => {
  const { dist, marker } = tempPackage;
  const workspace = tempDir('lex-hub-ws-');
  const stateDir = tempDir('lex-hub-state-');
  const child = spawn(process.execPath, [path.join(dist, 'hub.mjs'), '--workspace', workspace, '--port', '0', '--no-open'], {
    cwd: os.tmpdir(),
    env: { ...process.env, LEX_HUB_STATE_DIR: stateDir, LEX_NO_OPEN: '1', LEX_UI_DIR: '' },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  let output = '';
  child.stdout.on('data', (chunk) => { output += chunk; });
  child.stderr.on('data', (chunk) => { output += chunk; });
  const exited = new Promise<void>((resolve) => child.once('exit', () => resolve()));
  try {
    const port = await new Promise<number>((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error(`hub did not start in 60 s:\n${output}`)), 60_000);
      child.stdout.on('data', () => {
        const match = output.match(/Listening on http:\/\/127\.0\.0\.1:(\d+)/);
        if (match) {
          clearTimeout(timer);
          resolve(Number(match[1]));
        }
      });
      child.once('exit', (code) => {
        clearTimeout(timer);
        reject(new Error(`hub exited with ${code}:\n${output}`));
      });
    });
    const origin = `http://127.0.0.1:${port}`;
    const health = await (await fetch(`${origin}/api/health`)).json() as { ok?: boolean; service?: string };
    assert.equal(health.ok, true);
    assert.equal(health.service, 'lex-docx-mcp-hub');
    const page = await fetch(`${origin}/`);
    assert.equal(page.status, 200);
    assert.match(await page.text(), new RegExp(marker), 'serves <package>/dist/index.html, not something relative to the cwd');
    for (const hidden of ['/hub.mjs', '/hub.bundle.mjs', '/hub.bundle.mjs.map', '/prebuilt.json', '/%68ub.mjs', '/./hub.mjs']) {
      assert.equal((await fetch(`${origin}${hidden}`)).status, 404, hidden);
    }
    assert.doesNotMatch(output, /Nie znaleziono zbudowanego interfejsu/);
    assert.equal(fs.readdirSync(stateDir).filter((name) => /^hub-\d+\.json$/.test(name)).length, 1, 'discovery file written');
  } finally {
    child.kill('SIGTERM');
    await exited;
  }
});

function runWorker(file: string, message: Record<string, unknown>): Promise<{ result?: { ok: boolean }; error?: string }> {
  return new Promise((resolve, reject) => {
    const worker = new Worker(file);
    const timer = setTimeout(() => {
      void worker.terminate();
      reject(new Error(`${file}: no answer in 120 s`));
    }, 120_000);
    worker.once('message', (msg) => {
      clearTimeout(timer);
      void worker.terminate();
      resolve(msg);
    });
    worker.once('error', (error) => {
      clearTimeout(timer);
      reject(error);
    });
    worker.postMessage(message);
  });
}

test('PB-07 the prebuilt compare and PDF workers next to dist/hub.mjs run without tsx', async () => {
  const { dist } = tempPackage;
  const docx = new Uint8Array(fs.readFileSync(path.join(repoRoot, 'tests/fixtures/edytor/umowa-lo.docx')));
  const compared = await runWorker(path.join(dist, 'compare-worker.mjs'), { id: 1, left: docx, right: docx, options: { author: 'Prawnik' } });
  assert.equal(compared.error, undefined, compared.error);
  assert.equal(compared.result?.ok, true);
  const pdf = await runWorker(path.join(dist, 'pdf-worker.mjs'), { id: 2, cleanDocxBytes: docx, options: {} });
  assert.equal(pdf.error, undefined, pdf.error);
  assert.equal(typeof pdf.result?.ok, 'boolean');
});
