/**
 * T-30 (R5): the measurements WYD-01...WYD-06 and WYD-07 of docs/SPECYFIKACJA.md section 2.10 on FX-7 (p3000-lo: 3000 paragraphs,
 * 300 open changes of Jan Kowalski), through the hub on folio, as the median of
 * LEXDOCX_PERF_RUNS runs (default 5). Runs only with LEXDOCX_PERF=1 (it takes minutes); prints one line per engine.
 * The two MUST rows (WYD-01 proposal < 1 s, WYD-02 one decision < 1 s) are asserted on folio, the default engine; every
 * other number is recorded in docs/review/runda-r5.md (the targets other than WYD-01 are a proposal awaiting the owner).
 * WYD-08 (linear cost, 30 against 300 changes) and the clean export (blocked by the 300 foreign changes on this file) are
 * not part of this test.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { performance } from 'node:perf_hooks';
import { ENGINES, call, inspect, openCase } from './helpers';

const enabled = process.env.LEXDOCX_PERF === '1';
const RUNS = Number(process.env.LEXDOCX_PERF_RUNS ?? 5);
const BULK = 30;

const median = (values: number[]): number => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)]!;
const ms = (value: number): number => Math.round(value);

for (const engine of ENGINES) {
  test(`[${engine}] T-30 performance on p3000-lo, median of ${RUNS}`, { skip: enabled ? false : 'LEXDOCX_PERF=1 runs this measurement', timeout: 3_600_000 }, async () => {
    const samples: Record<string, number[]> = { open: [], inspect: [], proposal: [], decision: [], bulk30: [], exportRedline: [] };
    let inspectBytes = 0;
    for (let run = 0; run < RUNS; run += 1) {
      let t0 = performance.now();
      const c = await openCase(engine, 'p3000-lo');
      try {
        samples.open!.push(performance.now() - t0);
        t0 = performance.now();
        const { anchors } = await inspect(c);
        samples.inspect!.push(performance.now() - t0);
        inspectBytes = JSON.stringify(anchors).length;
        const targets = anchors.filter((anchor) => !anchor.hasTrackedChanges && /\p{L}{5,}/u.test(anchor.visibleText));
        const propose = async (index: number) => {
          const anchor = targets[index]!;
          const word = /\p{L}{5,}/u.exec(anchor.visibleText)![0];
          const answer = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: word, occurrence: 1, newText: 'zmienione', reason: 'Pomiar.' });
          assert.equal(answer.status, 'applied', answer.reason);
          return answer;
        };
        t0 = performance.now();
        const first = await propose(0);
        samples.proposal!.push(performance.now() - t0);
        t0 = performance.now();
        const { result } = await c.hub.resolveChange(c.docId, first.changeId!, 'reject');
        samples.decision!.push(performance.now() - t0);
        assert.equal(result.status, 'applied', JSON.stringify(result));
        for (let index = 1; index <= BULK; index += 1) await propose(index);
        t0 = performance.now();
        const rejected = await c.hub.rejectAllChanges(c.docId, 'Asystent');
        samples.bulk30!.push(performance.now() - t0);
        assert.equal(rejected.rejectedCount, BULK);
        t0 = performance.now();
        await c.hub.exportForClient(c.docId, 'redline', 'r.pr. Jan Kowalski');
        samples.exportRedline!.push(performance.now() - t0);
      } finally {
        c.cleanup();
      }
    }
    const medians = Object.fromEntries(Object.entries(samples).map(([name, values]) => [name, ms(median(values))]));
    console.log(`[perf ${engine}] runs=${RUNS} median ms ${JSON.stringify(medians)} all ${JSON.stringify(Object.fromEntries(Object.entries(samples).map(([name, values]) => [name, values.map(ms)])))} inspectAnchorsBytes=${inspectBytes} rssMB=${Math.round(process.memoryUsage().rss / 1048576)}`);
    if (engine === 'folio') {
      assert.ok(medians.proposal! < 1000, `WYD-01: a proposal takes ${medians.proposal} ms (target < 1000)`);
      assert.ok(medians.decision! < 1000, `WYD-02: one decision takes ${medians.decision} ms (target < 1000)`);
    }
  });
}
