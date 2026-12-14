/**
 * R2g (findings 1 and 2): decisions on neighbouring proposals end in the text the decisions say, or are refused with
 * the text unchanged. The expected text comes from a model of the proposals, not from either engine.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { openCase, reopenCase, ENGINES } from '../../tests/acceptance/helpers';
import { anchorText, decide, expectedVisible, paragraphsDocument, propose, type ModelProposal } from '../../tests/acceptance/proposal-model';

interface Scenario {
  name: string;
  original: string;
  proposals: Array<Pick<ModelProposal, 'start' | 'end' | 'newText'>>;
  decisions: Array<[number, 'accept' | 'reject']>;
  strict: boolean;
}

const kotkot = 'Żetony kotkot.';
const kasetka = 'Żetony czekają w kasetce.';
const scenarios: Scenario[] = [
  { name: 'finding 1: identical words, accept left then reject right', original: kotkot, proposals: [{ start: 10, end: 13, newText: 'pies' }, { start: 7, end: 10, newText: 'pies' }], decisions: [[1, 'accept'], [0, 'reject']], strict: true },
  { name: 'finding 1: identical words, reject right then accept left', original: kotkot, proposals: [{ start: 10, end: 13, newText: 'pies' }, { start: 7, end: 10, newText: 'pies' }], decisions: [[0, 'reject'], [1, 'accept']], strict: true },
  { name: 'finding 2: neighbouring deletions, reject first then accept second', original: kasetka, proposals: [{ start: 17, end: 24, newText: 'XYZ' }, { start: 14, end: 17, newText: '' }], decisions: [[0, 'reject'], [1, 'accept']], strict: false },
  { name: 'finding 2: neighbouring deletions, accept second then reject first', original: kasetka, proposals: [{ start: 17, end: 24, newText: 'XYZ' }, { start: 14, end: 17, newText: '' }], decisions: [[1, 'accept'], [0, 'reject']], strict: false },
];

for (const engine of ENGINES) {
  for (const reopen of [false, true]) {
    for (const scenario of scenarios) {
      test(`R2g ${engine}: ${scenario.name}${reopen ? ', after a reopen' : ''}`, async (t) => {
        let c = await openCase(engine, 'a1-lo', undefined, await paragraphsDocument(['Pierwszy akapit.', scenario.original]));
        t.after(c.cleanup);
        const proposals: ModelProposal[] = [];
        const refusals: string[] = [];
        for (const p of scenario.proposals) {
          const refused = await propose(c, 'p_002', scenario.original, proposals, { ...p, state: 'pending' });
          if (refused) refusals.push(refused);
        }
        if (reopen) {
          c = await reopenCase(c);
        }
        for (const [index, action] of scenario.decisions) {
          if (proposals[index].state !== 'pending') continue;
          const refused = await decide(c, 'p_002', proposals[index], action);
          if (refused) refusals.push(refused);
        }
        if (scenario.strict) assert.deepEqual(refusals, []);
        assert.equal(await anchorText(c, 'p_002'), expectedVisible(scenario.original, proposals), refusals.join(' / '));
      });
    }
  }
}
