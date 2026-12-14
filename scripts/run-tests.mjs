#!/usr/bin/env node
/**
 * Runs the test files from scripts/list-tests.mjs with `tsx --test` (`npm test`, CI jobs).
 *
 * Usage: node scripts/run-tests.mjs [--bucket all|plain|soffice] [--shard i/n] [extra node --test flags…]
 *   --bucket  which files (default: all); CI runs `plain` in the sharded jobs and `soffice` in test-soffice
 *   --shard   passed on as `--test-shard=i/n`
 * Any other argument (e.g. `--test-name-pattern=R6`) goes to `tsx --test` unchanged.
 */
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { BUCKETS, ROOT, listTests } from './list-tests.mjs';

const argv = process.argv.slice(2);
let bucket = 'all';
const passThrough = [];
for (let i = 0; i < argv.length; i++) {
  let flag = argv[i];
  let value;
  const eq = flag.indexOf('=');
  if (flag.startsWith('--') && eq > 0) {
    value = flag.slice(eq + 1);
    flag = flag.slice(0, eq);
  }
  if (flag === '--bucket' || flag === '--shard') {
    value ??= argv[++i];
    if (!value) throw new Error(`Missing value for ${flag}.`);
    if (flag === '--bucket') {
      if (!BUCKETS.includes(value)) throw new Error(`Unknown bucket "${value}" (expected ${BUCKETS.join(', ')}).`);
      bucket = value;
    } else {
      if (!/^\d+\/\d+$/.test(value)) throw new Error(`--shard expects i/n, got "${value}".`);
      passThrough.push(`--test-shard=${value}`);
    }
  } else {
    passThrough.push(argv[i]);
  }
}

const files = listTests(bucket);
if (files.length === 0) {
  console.error(`[run-tests] No test files in bucket "${bucket}".`);
  process.exit(1);
}
console.error(`[run-tests] bucket=${bucket}: ${files.length} test files`);

const tsxCli = fileURLToPath(import.meta.resolve('tsx/cli'));
const child = spawn(process.execPath, [tsxCli, '--test', ...passThrough, ...files], { cwd: ROOT, stdio: 'inherit' });
for (const signal of ['SIGINT', 'SIGTERM']) process.on(signal, () => child.kill(signal));
child.on('exit', (code, signal) => {
  if (signal) process.kill(process.pid, signal);
  else process.exit(code ?? 1);
});
