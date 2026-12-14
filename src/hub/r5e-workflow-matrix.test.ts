/**
 * R5b-E: the real workflow, not the guard alone. Table-driven through LexDocxHubService on both engines, in review and
 * draft mode, on every fixture with a foreign comment (recenzja-lo, genb-gen, komentarz-poi; no other Word fixture has
 * comments): each MCP operation (propose_edit inside, at the edge of and outside a commented range, propose_insert_paragraph
 * after and before a commented paragraph, propose_comment, apply_typography), then accept and reject of what it
 * proposed, one by one, and accept_all / reject_all by author. Each step must be applied (a refusal is a bug), every
 * foreign comment must cover the same text (read with the own changes rejected after a proposal or a rejection, with
 * them accepted after an acceptance), and rejecting everything gives the original text back.
 * Draft mode on folio writes edits untracked: there the covered text is checked only for operations away from the range.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { DocumentSnapshot } from '../core/types';
import { ENGINE_KINDS, type EngineKind } from '../../tests/helpers/engines';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const LAWYER = 'Mecenas Testowy';
const OWN = ['Asystent', LAWYER];
const FIXTURES: Record<string, string> = {
  'recenzja-lo': 'tests/fixtures/edytor/recenzja-lo.docx',
  'genb-gen': 'tests/fixtures/edytor/genb-gen.docx',
  'komentarz-poi': 'tests/fixtures/word/komentarz-poi.docx',
};
const FILE = 'Macierz.docx';

type Result = { status?: string; reason?: string; changeId?: string; relatedChangeIds?: string[] };

interface Case {
  hub: LexDocxHubService;
  docId: string;
  dir: string;
  engine: EngineKind;
  draft: boolean;
}

async function openFixture(t: TestContext, engine: EngineKind, fixture: string, draft: boolean): Promise<Case> {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5e-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.copyFile(path.resolve(FIXTURES[fixture]), path.join(dir, FILE));
  const hub = new LexDocxHubService(dir, LAWYER);
  const opened = await hub.openDocument(FILE);
  if (draft) await hub.setWorkMode(opened.docId, 'draft');
  return { hub, docId: opened.docId, dir, engine, draft };
}

const inspect = async (c: Case) => await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as DocumentSnapshot;

async function documentXml(c: Case): Promise<string> {
  const name = path.join(c.dir, FILE.replace(/\.docx$/, '.asystent.docx'));
  const bytes = await fs.readFile(await fs.stat(name).then(() => name, () => path.join(c.dir, FILE)));
  return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}

const ownAuthor = `w:author="(?:${OWN.map((name) => name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')})"`;

/** The text of an XML slice with the own insertions (`reject`) or the own deletions (`accept`) taken out. */
function view(slice: string, mode: 'reject' | 'accept'): string {
  const own = mode === 'reject' ? 'ins' : 'del';
  let xml = slice.replace(/<w:(?:ins|del)\b[^>]*\/>/g, '');
  xml = xml.replace(new RegExp(`<w:${own}\\b[^>]*${ownAuthor}[^>]*>[\\s\\S]*?<\\/w:${own}>`, 'g'), '');
  // A paragraph with no text left (an own proposed paragraph) is not a paragraph of the original.
  xml = xml.replace(/<w:p\b[^>]*>(?:(?!<w:t[ >]|<w:delText[ >]|<\/w:p>)[\s\S])*<\/w:p>/g, '');
  const tokens = [...xml.matchAll(/<w:(t|delText)(?:\s[^>]*)?>([^<]*)<\/w:\1>|<\/w:p>|<w:tab\/>/g)];
  return tokens.map((m) => (m[0] === '</w:p>' ? '¶' : m[0] === '<w:tab/>' ? '\t' : m[2])).join('');
}

/** What every foreign comment with a range covers, by author and body (ids may be renumbered on save). */
async function covered(c: Case, mode: 'reject' | 'accept'): Promise<Record<string, string>> {
  const xml = await documentXml(c);
  const snapshot = await inspect(c);
  const out: Record<string, string> = {};
  for (const comment of snapshot.comments.filter((entry) => !OWN.includes(entry.author) && entry.ooxmlId)) {
    const id = comment.ooxmlId!;
    const start = xml.search(new RegExp(`<w:commentRangeStart\\b[^>]*w:id="${id}"`));
    const end = xml.search(new RegExp(`<w:commentRangeEnd\\b[^>]*w:id="${id}"`));
    if (start < 0 || end < 0) continue;
    out[`${comment.author}|${comment.body}`] = view(xml.slice(start, end), mode);
  }
  return out;
}

const visible = async (c: Case) => (await inspect(c)).anchors.map((anchor) => `${anchor.anchorId}:${anchor.visibleText}`);

interface Target { anchorId: string; text: string; quote: string; at: number; otherAnchor?: string; previousAnchor?: string }

/** The first foreign comment with a range and a quote of at least 6 characters found once in its paragraph. */
async function target(c: Case): Promise<Target> {
  const snapshot = await inspect(c);
  const bodyAnchors = snapshot.anchors.filter((anchor) => anchor.visibleText.trim().length > 8);
  for (const comment of snapshot.comments) {
    if (OWN.includes(comment.author) || comment.noRangeInFile || comment.quote.trim().length < 6) continue;
    const anchor = snapshot.anchors.find((entry) => entry.anchorId === comment.anchorId);
    if (!anchor) continue;
    const at = anchor.visibleText.indexOf(comment.quote);
    if (at < 0 || anchor.visibleText.lastIndexOf(comment.quote) !== at) continue;
    const commented = new Set(snapshot.comments.map((entry) => entry.anchorId));
    const index = snapshot.anchors.findIndex((entry) => entry.anchorId === anchor.anchorId);
    return {
      anchorId: anchor.anchorId,
      text: anchor.visibleText,
      quote: comment.quote,
      at,
      otherAnchor: bodyAnchors.find((entry) => !commented.has(entry.anchorId))?.anchorId,
      previousAnchor: index > 0 ? snapshot.anchors[index - 1].anchorId : undefined,
    };
  }
  throw new Error('no foreign comment with a usable range');
}

/** A piece of `text` of `length` characters at `from`, found once in it. */
function unique(text: string, from: number, length: number): string {
  for (let size = length; size <= length + 8 && from + size <= text.length; size++) {
    const piece = text.slice(from, from + size);
    if (piece.trim() === piece && text.indexOf(piece) === text.lastIndexOf(piece)) return piece;
  }
  throw new Error(`no unique piece at ${from} in "${text}"`);
}

type Operation = (c: Case, at: Target) => Promise<Result>;

const OPERATIONS: Record<string, { run: Operation; touchesRange: boolean }> = {
  'propose_edit inside the range': { touchesRange: true, run: (c, at) => c.hub.executeMcpTool('propose_edit', {
    docId: c.docId, anchorId: at.anchorId, oldText: unique(at.text, at.at + 2, 3), newText: 'ZMIANA', reason: 'Macierz R5b-E',
  }) as Promise<Result> },
  'propose_edit at the edge of the range': { touchesRange: true, run: (c, at) => c.hub.executeMcpTool('propose_edit', {
    docId: c.docId, anchorId: at.anchorId, oldText: unique(at.text, at.at, 3), newText: 'BRZEG', reason: 'Macierz R5b-E',
  }) as Promise<Result> },
  'propose_edit outside the range': { touchesRange: false, run: async (c, at) => {
    if (!at.otherAnchor) return { status: 'skipped' };
    const text = (await inspect(c)).anchors.find((anchor) => anchor.anchorId === at.otherAnchor)!.visibleText;
    return await c.hub.executeMcpTool('propose_edit', {
      docId: c.docId, anchorId: at.otherAnchor, oldText: unique(text, text.search(/\S/), 4), newText: 'w domu - 5 zł "x"', reason: 'Macierz R5b-E',
    }) as Result;
  } },
  'propose_insert_paragraph after the commented paragraph': { touchesRange: false, run: (c, at) => c.hub.executeMcpTool('propose_insert_paragraph', {
    docId: c.docId, afterAnchorId: at.anchorId, text: 'Nowy ustęp po komentarzu.', reason: 'Macierz R5b-E',
  }) as Promise<Result> },
  'propose_insert_paragraph before the commented paragraph': { touchesRange: false, run: async (c, at) => (!at.previousAnchor ? { status: 'skipped' }
    : await c.hub.executeMcpTool('propose_insert_paragraph', {
      docId: c.docId, afterAnchorId: at.previousAnchor, text: 'Nowy ustęp przed komentarzem.', reason: 'Macierz R5b-E',
    }) as Result) },
  propose_comment: { touchesRange: false, run: async (c, at) => {
    // The commented paragraph as it is now (an earlier step may have changed it): the words at its end, away from the
    // proposals of the earlier steps (a comment on the Assistant's own proposal is E7, todo below).
    const text = (await inspect(c)).anchors.find((anchor) => anchor.anchorId === at.anchorId)!.visibleText;
    return await c.hub.executeMcpTool('propose_comment', {
      docId: c.docId, anchorId: at.anchorId, quote: unique(text, text.trimEnd().length - 5, 5), body: 'Uwaga macierzy', category: 'question',
    }) as Result;
  } },
  'apply_typography after a proposal inside the range': { touchesRange: true, run: async (c, at) => {
    const proposed = await c.hub.executeMcpTool('propose_edit', {
      docId: c.docId, anchorId: at.anchorId, oldText: unique(at.text, at.at + 2, 3), newText: 'w domu - 5 zł "x"', reason: 'Macierz R5b-E',
    }) as Result;
    if (proposed.status !== 'applied') return proposed;
    const typography = await c.hub.executeMcpTool('apply_typography', { docId: c.docId, scope: 'new_changes_only' }) as Result;
    return typography.status === 'applied' ? proposed : typography;
  } },
};

/** The tracked changes this operation made (the ones not there before it). */
async function newChanges(c: Case, before: ReadonlySet<string>): Promise<string[]> {
  return (await inspect(c)).trackedChanges.filter((change) => !before.has(change.changeId) && OWN.includes(change.author)).map((change) => change.changeId);
}

for (const engine of ENGINE_KINDS) {
  for (const fixture of Object.keys(FIXTURES)) {
    for (const draft of [false, true]) {
      const mode = draft ? 'draft' : 'review';
      for (const [name, { run, touchesRange }] of Object.entries(OPERATIONS)) {
        for (const decision of ['none', 'accept', 'reject'] as const) {
          test(`[${engine}] R5b-E ${fixture} ${mode}: ${name}${decision === 'none' ? '' : `, then ${decision} singly`}`, async (t) => {
            const c = await openFixture(t, engine, fixture, draft);
            const at = await target(c);
            const original = await visible(c);
            const rejected = await covered(c, 'reject');
            const accepted = await covered(c, 'accept');
            const existing = new Set((await inspect(c)).trackedChanges.map((change) => change.changeId));
            const result = await run(c, at);
            if (result.status === 'skipped') return t.skip('the fixture has no such place');
            assert.equal(result.status, 'applied', result.reason);
            const untracked = draft && engine === 'folio';
            if (!untracked || !touchesRange) {
              assert.deepEqual(await covered(c, 'reject'), rejected, 'a proposal: the comment covers the same original text');
            }
            const changes = await newChanges(c, existing);
            if (decision === 'none' || changes.length === 0) return;
            const acceptedBefore = await covered(c, 'accept');
            for (const changeId of changes) {
              if (!(await inspect(c)).trackedChanges.some((change) => change.changeId === changeId)) continue;
              const decided = await c.hub.resolveChange(c.docId, changeId, decision);
              assert.equal(decided.result.status, 'applied', `${decision} ${changeId}: ${decided.result.reason}`);
            }
            if (decision === 'accept') {
              assert.deepEqual(await covered(c, 'accept'), acceptedBefore, 'an acceptance: the comment covers the same text');
            } else {
              assert.deepEqual(await covered(c, 'reject'), rejected, 'a rejection: the comment covers the same original text');
              assert.deepEqual(await covered(c, 'accept'), accepted, 'a rejection of everything gives the original range back');
              assert.deepEqual(await visible(c), original, 'a rejection of everything gives the original text back');
            }
          });
        }
      }
      for (const action of ['accept', 'reject'] as const) {
        test(`[${engine}] R5b-E ${fixture} ${mode}: every operation, then ${action}_all_by_author`, async (t) => {
          const c = await openFixture(t, engine, fixture, draft);
          const at = await target(c);
          const original = await visible(c);
          const rejected = await covered(c, 'reject');
          // Operations that do not overlap (two proposals on the same words are refused by design: decide the first one
          // first), each on the document as the earlier ones left it (anchors renumber after a new paragraph), then
          // typography of all of them.
          const steps = ['propose_edit inside the range', 'propose_edit outside the range', 'propose_insert_paragraph after the commented paragraph',
            'propose_insert_paragraph before the commented paragraph', 'propose_comment'];
          for (const name of steps) {
            const result = await OPERATIONS[name].run(c, await target(c).catch(() => at));
            if (result.status === 'skipped') continue;
            assert.equal(result.status, 'applied', `${name}: ${result.reason}`);
          }
          const typography = await c.hub.executeMcpTool('apply_typography', { docId: c.docId, scope: 'new_changes_only' }) as Result;
          assert.equal(typography.status, 'applied', typography.reason);
          const acceptedBefore = await covered(c, 'accept');
          if ((await inspect(c)).trackedChanges.every((change) => change.author !== 'Asystent')) return;
          const res = action === 'accept' ? await c.hub.acceptAllChanges(c.docId, 'Asystent') : await c.hub.rejectAllChanges(c.docId, 'Asystent');
          const count = 'acceptedCount' in res ? res.acceptedCount : res.rejectedCount;
          assert.ok(count > 0, JSON.stringify(res).slice(0, 400));
          const left = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent');
          assert.equal(left.length, 0, `every change of the Assistant decided: ${res.decisionMessage} ${JSON.stringify(left.map((change) => [change.changeId, change.kind, change.oldText, change.newText, change.resolutionMessage]))}`);
          if (action === 'accept') assert.deepEqual(await covered(c, 'accept'), acceptedBefore);
          else if (!(draft && engine === 'folio')) {
            assert.deepEqual(await covered(c, 'reject'), rejected);
            assert.deepEqual(await visible(c), original, 'a rejection of everything gives the original text back');
          }
        });
      }
    }
  }
}

// R5b-E (E7, found by the matrix, not fixed in this round): on folio a comment of the Assistant whose quote overlaps its own
// open proposal splits the insertion in two (folio gives the second piece a new w:id), and accepting the proposal is then
// refused by folio's own post-condition (the decision resolves the recorded w:ids, not the new piece). The old engine
// accepts it. The refusal is safe (nothing changes), but it is ordinary work.
for (const engine of ENGINE_KINDS) {
  test(`[${engine}] R5b-E (E7) komentarz-poi: a comment on the Assistant's own proposal, then the proposal accepted`,
    { todo: engine === 'folio' ? 'E7: folio splits the insertion at the comment and the acceptance is refused by the post-condition' : false },
    async (t) => {
      const c = await openFixture(t, engine, 'komentarz-poi', false);
      const proposed = await c.hub.executeMcpTool('propose_edit', { docId: c.docId, anchorId: 'p_001', oldText: 'is i', newText: 'ZMIANA', reason: 'Macierz R5b-E' }) as Result;
      assert.equal(proposed.status, 'applied', proposed.reason);
      const commented = await c.hub.executeMcpTool('propose_comment', { docId: c.docId, anchorId: 'p_001', quote: 'thZMI', body: 'Uwaga', category: 'question' }) as Result;
      assert.equal(commented.status, 'applied', commented.reason);
      const decided = await c.hub.resolveChange(c.docId, proposed.changeId!, 'accept');
      assert.equal(decided.result.status, 'applied', decided.result.reason);
    });
}

// R5b-F (F2): the D2 workflow on the fixtures: the Assistant proposes text inside or at the edge of a foreign comment's
// range, the lawyer deletes part of it in Word (a tracked deletion of the lawyer nested in the Assistant's insertion;
// the LexDocx window refuses writing inside another author's proposal, by design) and opens the file again, then the
// deletion is accepted or rejected, singly and by author. The old engine decides no nested change (a known limit, it
// says so) and stays as it was.
const NESTED = 'NOWY STARY TEKST';
async function lawyerDeletesInside(t: TestContext, c: Case): Promise<Case> {
  const { bytes } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const runWith = new RegExp(`<w:r>((?:<w:rPr>(?:(?!<\\/w:rPr>)[\\s\\S])*<\\/w:rPr>)?)<w:t(?:\\s[^>]*)?>${NESTED}<\\/w:t><\\/w:r>`);
  assert.match(xml, runWith, 'the proposal is one run');
  const edited = xml.replace(runWith, (_whole, rPr: string) =>
    `<w:r>${rPr}<w:t xml:space="preserve">NOWY </w:t></w:r><w:del w:id="9001" w:author="${LAWYER}" w:date="2026-12-06T00:00:00Z"><w:r>${rPr}<w:delText xml:space="preserve">STARY </w:delText></w:r></w:del><w:r>${rPr}<w:t>TEKST</w:t></w:r>`);
  zip.file('word/document.xml', edited);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5f-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, FILE), await zip.generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, LAWYER);
  const opened = await hub.openDocument(FILE);
  return { hub, docId: opened.docId, dir, engine: c.engine, draft: false };
}

for (const engine of ENGINE_KINDS) {
  for (const fixture of Object.keys(FIXTURES)) {
    for (const where of ['inside', 'at the edge of'] as const) {
      for (const decision of ['accept', 'reject', 'accept_all', 'reject_all'] as const) {
        test(`[${engine}] R5b-F (F2) ${fixture}: the lawyer deletes inside the Assistant's proposal ${where} the range, then ${decision}`, async (t) => {
          const first = await openFixture(t, engine, fixture, false);
          const at = await target(first);
          const oldText = where === 'inside' ? unique(at.text, at.at + 2, 3) : unique(at.text, at.at, 3);
          const proposed = await first.hub.executeMcpTool('propose_edit', { docId: first.docId, anchorId: at.anchorId, oldText, newText: NESTED, reason: 'Macierz R5b-F' }) as Result;
          assert.equal(proposed.status, 'applied', proposed.reason);
          const rejected = await covered(first, 'reject');
          const c = await lawyerDeletesInside(t, first);
          const lawyers = (await inspect(c)).trackedChanges.filter((change) => change.author === LAWYER);
          assert.equal(lawyers.length, 1, 'the lawyer deletion is listed');
          const acceptedBefore = await covered(c, 'accept');
          const action = decision.startsWith('accept') ? 'accept' : 'reject';
          let status: string | undefined;
          let reason: string | undefined;
          if (decision === 'accept' || decision === 'reject') {
            const decided = await c.hub.resolveChange(c.docId, lawyers[0].changeId, action);
            ({ status, reason } = decided.result);
          } else {
            const bulk = (action === 'accept' ? await c.hub.acceptAllChanges(c.docId, LAWYER) : await c.hub.rejectAllChanges(c.docId, LAWYER)) as
              { acceptedCount?: number; rejectedCount?: number; decisionMessage?: string };
            status = (bulk.acceptedCount ?? bulk.rejectedCount) === 1 ? 'applied' : 'rejected';
            reason = bulk.decisionMessage;
          }
          assert.equal(status, 'applied', reason);
          assert.deepEqual(await covered(c, 'reject'), rejected, 'the comment covers the same original text');
          if (action === 'accept') assert.deepEqual(await covered(c, 'accept'), acceptedBefore, 'an acceptance: the comment covers the same text');
        });
      }
    }
  }
}

// R5b-F (F3): typography of the whole document without tracking (draft mode) next to foreign comments: replacements of
// the same length keep every marker where it was; the comment covers the same text with the typography applied.
const TYPO: Record<string, string> = { ' ': ' ', '–': '-', '—': '-', '„': '"', '”': '"', '“': '"', '’': "'", '‘': "'" };
const plainTypography = (text: string) => [...text].map((char) => TYPO[char] ?? char).join('');
for (const engine of ENGINE_KINDS) {
  for (const fixture of Object.keys(FIXTURES)) {
    test(`[${engine}] R5b-F (F3) ${fixture} draft: apply_typography full_clean_no_track_changes next to foreign comments`, async (t) => {
      const c = await openFixture(t, engine, fixture, true);
      const before = await covered(c, 'reject');
      const result = await c.hub.executeMcpTool('apply_typography', { docId: c.docId, scope: 'full_clean_no_track_changes' }) as Result;
      assert.equal(result.status, 'applied', result.reason);
      const after = await covered(c, 'reject');
      assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
      for (const key of Object.keys(before)) {
        assert.equal(after[key].length, before[key].length, `${key}: the same length`);
        assert.equal(plainTypography(after[key]), plainTypography(before[key]), `${key}: the same text but typography`);
      }
    });
  }
}

// R5b-F (F4): a Word thread with two replies (folio writes the range of a reply that had none next to the parent's or
// the other reply's); an edit in another paragraph and its decision are applied, on both engines.
const W15 = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const tRun = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const threadComment = (id: string, author: string, paraId: string, text: string) =>
  `<w:comment w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z" w:initials="K"><w:p w14:paraId="${paraId}">${tRun(text)}</w:p></w:comment>`;
async function openThread(t: TestContext, engine: EngineKind, firstReplyMarked: boolean, secondListedFirst: boolean): Promise<Case> {
  const S = (id: string) => `<w:commentRangeStart w:id="${id}"/>`;
  const E = (id: string) => `<w:commentRangeEnd w:id="${id}"/>`;
  // Word writes the reference run with the character style of comment references.
  const R = (id: string) => `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
  const commented = firstReplyMarked
    ? `<w:p w14:paraId="0A000001">${S('0')}${S('1')}${tRun('Strony ustalają termin zapłaty.')}${E('0')}${E('1')}${R('0')}${R('1')}</w:p>`
    : `<w:p w14:paraId="0A000001">${S('0')}${tRun('Strony ustalają termin zapłaty.')}${E('0')}${R('0')}</w:p>`;
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0"?><w:document ${W15}><w:body>${commented}<w:p w14:paraId="0A000002">${tRun('Inny akapit umowy do zmiany.')}</w:p></w:body></w:document>`);
  zip.file('word/comments.xml', `<?xml version="1.0"?><w:comments ${W15}>${threadComment('0', 'Kontrahent', '1A000001', 'Za krótki termin.')}${threadComment('1', 'Recenzent', '1A000002', 'Zgoda.')}${threadComment('2', 'Kontrahent', '1A000003', 'Proszę o 30 dni.')}</w:comments>`);
  const replies = ['<w15:commentEx w15:paraId="1A000002" w15:paraIdParent="1A000001" w15:done="0"/>', '<w15:commentEx w15:paraId="1A000003" w15:paraIdParent="1A000001" w15:done="0"/>'];
  if (secondListedFirst) replies.reverse();
  zip.file('word/commentsExtended.xml', `<?xml version="1.0"?><w15:commentsEx ${W15}><w15:commentEx w15:paraId="1A000001" w15:done="0"/>${replies.join('')}</w15:commentsEx>`);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5f-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, FILE), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, LAWYER);
  const opened = await hub.openDocument(FILE);
  return { hub, docId: opened.docId, dir, engine, draft: false };
}
for (const engine of ENGINE_KINDS) {
  for (const [firstReplyMarked, secondListedFirst] of [[true, false], [false, true], [false, false]] as const) {
    for (const decision of ['none', 'accept', 'reject'] as const) {
      const shape = firstReplyMarked ? 'the first reply has markers' : secondListedFirst ? 'the second reply listed first' : 'no reply has markers';
      test(`[${engine}] R5b-F (F4) a Word thread with two replies (${shape}): an edit in another paragraph${decision === 'none' ? '' : `, then ${decision}`}`, async (t) => {
        const c = await openThread(t, engine, firstReplyMarked, secondListedFirst);
        const original = await visible(c);
        const anchor = (await inspect(c)).anchors.find((entry) => entry.visibleText.startsWith('Inny'))!;
        const proposed = await c.hub.executeMcpTool('propose_edit', { docId: c.docId, anchorId: anchor.anchorId, oldText: 'Inny', newText: 'Drugi', reason: 'Macierz R5b-F' }) as Result;
        assert.equal(proposed.status, 'applied', proposed.reason);
        if (decision === 'none') return;
        const decided = await c.hub.resolveChange(c.docId, proposed.changeId!, decision);
        assert.equal(decided.result.status, 'applied', decided.result.reason);
        if (decision === 'reject') assert.deepEqual(await visible(c), original);
      });
    }
  }
}
