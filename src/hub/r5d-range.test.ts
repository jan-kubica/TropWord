/**
 * R5b-D: the range invariant without false refusals and without the gaps of R5b-C.
 * Legitimate (F1–F5): a decision on a change next to an own insertion at a marker (a foreign insertion, an own or
 * foreign deletion), a new proposal next to an own insertion at a marker or next to a marker outside the range, one
 * operation that accepts some changes and rejects others. Guard table on both comparisons; F1–F4 end to end through
 * LexDocxHubService on both engines.
 * Violations (G1–G3): a marker or a whole range moved to another paragraph, table cell or footnote with identical text
 * (no w14:paraId), a marker standing between paragraphs moved; draft mode: a marker moved past a deletion, or to
 * another paragraph of the same length; range markers of a known comment added in another part.
 * Synthetic data only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { DocumentSnapshot } from '../core/types';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { ENGINE_KINDS, type EngineKind } from '../../tests/helpers/engines';
import { collectForeignElements, describeForeignInvariantViolation, type OperationEdit, TYPOGRAPHY_SUBSTITUTIONS } from '../core/foreign-invariant';
import type { ForeignChangeKey } from '../core/ooxml-engine';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const OWN = new Set(['Asystent']);
const COMMENTS = `<?xml version="1.0"?><w:comments ${W}><w:comment w:id="1" w:author="Kontrahent" w:date="2024-01-01T00:00:00Z" w:initials="K"><w:p><w:r><w:t>Uwaga kontrahenta</w:t></w:r></w:p></w:comment></w:comments>`;
const doc = (body: string) => `<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`;
const notes = (...bodies: string[]) => `<?xml version="1.0"?><w:footnotes ${W}>${bodies.map((body, i) => `<w:footnote w:id="${i + 1}">${body}</w:footnote>`).join('')}</w:footnotes>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const change = (name: 'w:ins' | 'w:del', author: string) => (id: number, text: string) => name === 'w:ins'
  ? `<w:ins w:id="${id}" w:author="${author}" w:date="2024-02-01T00:00:00Z">${run(text)}</w:ins>`
  : `<w:del w:id="${id}" w:author="${author}" w:date="2024-02-01T00:00:00Z"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const ins = change('w:ins', 'Asystent');
const del = change('w:del', 'Asystent');
const fins = change('w:ins', 'Kontrahent');
const fdel = change('w:del', 'Kontrahent');
const P = (...parts: string[]) => `<w:p>${parts.join('')}</w:p>`;
const cell = (...paragraphs: string[]) => `<w:tbl><w:tr><w:tc>${paragraphs.join('')}</w:tc></w:tr></w:tbl>`;
const S = '<w:commentRangeStart w:id="1"/>';
const E = '<w:commentRangeEnd w:id="1"/>';
const R = '<w:r><w:commentReference w:id="1"/></w:r>';
const key = (name: 'w:ins' | 'w:del', id: number, author = 'Asystent'): ForeignChangeKey => ({ part: 'word/document.xml', name, revisionId: String(id), author });

interface Row {
  name: string;
  before: string;
  after: string;
  resolved?: ForeignChangeKey[];
  notesBefore?: string;
  notesAfter?: string;
  edit?: OperationEdit;
}

const parts = (body: string, footnotes?: string) => new Map([
  ['word/document.xml', doc(body)],
  ['word/comments.xml', COMMENTS],
  ...(footnotes ? [['word/footnotes.xml', footnotes] as [string, string]] : []),
]);
const guard = (row: Row, canonical: boolean) => describeForeignInvariantViolation(
  collectForeignElements(parts(row.before, row.notesBefore), OWN),
  collectForeignElements(parts(row.after, row.notesAfter), OWN),
  row.resolved ?? [],
  { canonical, edit: row.edit },
);

const LEGITIMATE: Row[] = [
  { name: 'F1: a foreign insertion between an own insertion and the range end rejected',
    before: P(S, run('Umowa '), ins(2, 'nowa'), fins(5, 'X'), E, R, run(' koniec')),
    after: P(S, run('Umowa '), ins(2, 'nowa'), E, R, run(' koniec')), resolved: [key('w:ins', 5, 'Kontrahent')] },
  { name: 'F1: a foreign insertion between an own insertion and the range end accepted',
    before: P(S, run('Umowa '), ins(2, 'nowa'), fins(5, 'X'), E, R, run(' koniec')),
    after: P(S, run('Umowa '), ins(2, 'nowa'), run('X'), E, R, run(' koniec')), resolved: [key('w:ins', 5, 'Kontrahent')] },
  { name: 'F2: an own deletion between an own insertion and the range end rejected',
    before: P(S, run('Umowa '), ins(2, 'nowa'), del(3, ' stara'), E, R, run(' koniec')),
    after: P(S, run('Umowa '), ins(2, 'nowa'), run(' stara'), E, R, run(' koniec')), resolved: [key('w:del', 3)] },
  { name: 'F2: a foreign deletion between an own insertion and the range end rejected',
    before: P(S, run('Umowa '), ins(2, 'nowa'), fdel(6, ' stara'), E, R, run(' koniec')),
    after: P(S, run('Umowa '), ins(2, 'nowa'), run(' stara'), E, R, run(' koniec')), resolved: [key('w:del', 6, 'Kontrahent')] },
  { name: 'F2: a foreign deletion between an own insertion and the range end accepted',
    before: P(S, run('Umowa '), ins(2, 'nowa'), fdel(6, ' stara'), E, R, run(' koniec')),
    after: P(S, run('Umowa '), ins(2, 'nowa'), E, R, run(' koniec')), resolved: [key('w:del', 6, 'Kontrahent')] },
  { name: 'F3: a new proposal replaces the text right after an own insertion at the range start',
    before: P(S, ins(2, 'Nowa'), run(' treść'), E, R, run(' koniec')),
    after: P(S, ins(2, 'Nowa'), del(3, ' treść'), ins(4, ' zmiana'), E, R, run(' koniec')) },
  { name: 'F3: a new insertion right after an own insertion at the range start',
    before: P(S, ins(2, 'Nowa'), run(' treść'), E, R),
    after: P(S, ins(2, 'Nowa'), ins(4, ' X'), run(' treść'), E, R) },
  { name: 'F4: a new deletion of the plain text between an own insertion and the range start',
    before: P(ins(2, 'Nowa '), run('stara '), S, run('umowa'), E, R, run(' koniec')),
    after: P(ins(2, 'Nowa '), del(3, 'stara '), S, run('umowa'), E, R, run(' koniec')) },
  { name: 'F5: one operation accepts an own insertion before the range and rejects one inside it',
    before: P(ins(2, 'Na '), S, run('Umowa '), ins(3, 'nowa'), run(' koniec'), E, R),
    after: P(run('Na '), S, run('Umowa '), run(' koniec'), E, R), resolved: [key('w:ins', 2), key('w:ins', 3)] },
  { name: 'F5: one operation rejects an own insertion at the range end and accepts one after it',
    before: P(S, run('Umowa '), ins(2, 'nowa'), E, R, ins(3, ' dalej'), run(' koniec')),
    after: P(S, run('Umowa '), E, R, run(' dalej'), run(' koniec')), resolved: [key('w:ins', 2), key('w:ins', 3)] },
  { name: 'a new paragraph inserted before the commented paragraph (own paragraph mark)',
    before: P(run('Wstęp')) + P(S, run('Umowa'), E, R),
    after: P(run('Wstęp')) + `<w:p><w:pPr><w:rPr><w:ins w:id="7" w:author="Asystent" w:date="2024-02-01T00:00:00Z"/></w:rPr></w:pPr>${ins(8, 'Nowy')}</w:p>` + P(S, run('Umowa'), E, R) },
  { name: 'a new paragraph of own insertions only, its mark without a change (ooxml writes it so)',
    before: P(run('Wstęp')) + P(S, run('Umowa'), E, R), after: P(run('Wstęp')) + P(ins(8, 'Nowy')) + P(S, run('Umowa'), E, R) },
  { name: 'such a paragraph edited again, then its text partly accepted',
    before: P(S, run('Umowa'), E, R) + P(ins(8, 'Nowy akapit')),
    after: P(S, run('Umowa'), E, R) + P(run('Nowy'), del(9, ' akapit'), ins(10, ' tekst')), resolved: [key('w:ins', 8)] },
  { name: 'R5b-E (E3): a foreign deletion inside an open own insertion at the range end accepted',
    before: P(S, run('Umowa '), `<w:ins w:id="2" w:author="Asystent" w:date="2024-02-01T00:00:00Z">${run('nowa ')}${fdel(6, 'stara')}</w:ins>`, E, R, run(' koniec')),
    after: P(S, run('Umowa '), ins(2, 'nowa '), E, R, run(' koniec')), resolved: [key('w:del', 6, 'Kontrahent')] },
  { name: 'R5b-E (E3): the same deletion rejected', before: P(S, run('Umowa '), `<w:ins w:id="2" w:author="Asystent" w:date="2024-02-01T00:00:00Z">${run('nowa ')}${fdel(6, 'stara')}</w:ins>`, E, R),
    after: P(S, run('Umowa '), ins(2, 'nowa stara'), E, R), resolved: [key('w:del', 6, 'Kontrahent')] },
  { name: 'R5b-E (E1): a proposed paragraph (its mark an own insertion) right before a range at offset 0 rejected',
    before: P(run('Wstęp')) + `<w:p><w:pPr><w:rPr><w:ins w:id="7" w:author="Asystent" w:date="2024-02-01T00:00:00Z"/></w:rPr></w:pPr>${ins(8, 'Nowy')}</w:p>` + P(S, run('Umowa'), E, R),
    after: P(run('Wstęp')) + P(S, run('Umowa'), E, R), resolved: [key('w:ins', 7), key('w:ins', 8)] },
  { name: 'R5b-E (E4): a tracked proposal in a paragraph between the start and the end of a range',
    before: P(S, run('Umowa')) + P(run('środek')) + P(run('koniec'), E, R),
    after: P(S, run('Umowa')) + P(run('środ'), del(3, 'ek'), ins(4, 'kowy')) + P(run('koniec'), E, R) },
];

const VIOLATIONS: Row[] = [
  { name: 'G1: the range end moved to another paragraph with identical text (no paraId)',
    before: P(S, run('Umowa'), E, R) + P(run('Umowa')), after: P(S, run('Umowa')) + P(run('Umowa'), E, R) },
  { name: 'G1: the whole range moved to another paragraph with identical text (no paraId)',
    before: P(S, run('Umowa'), E, R) + P(run('Umowa')), after: P(run('Umowa')) + P(S, run('Umowa'), E, R) },
  { name: 'G1: the whole range moved into a table cell with identical text',
    before: P(S, run('Umowa'), E, R) + cell(P(run('Umowa'))), after: P(run('Umowa')) + cell(P(S, run('Umowa'), E, R)) },
  { name: 'G1: a start standing between paragraphs moved to between the next two',
    before: S + P(run('Umowa')) + P(run('Umowa')) + P(run('koniec'), E, R), after: P(run('Umowa')) + S + P(run('Umowa')) + P(run('koniec'), E, R) },
  { name: 'G1: a start standing between paragraphs moved into the next paragraph',
    before: P(run('Wstęp')) + S + P(run('Umowa'), E, R), after: P(run('Wstęp')) + P(S, run('Umowa'), E, R) },
  { name: 'G1: the whole range moved to another footnote with identical text',
    before: P(run('Umowa')), after: P(run('Umowa')),
    notesBefore: notes(P(S, run('Uwaga'), E, R), P(run('Uwaga'))), notesAfter: notes(P(run('Uwaga')), P(S, run('Uwaga'), E, R)) },
  { name: 'G3: range markers of a comment referenced in the body added in the footnotes',
    before: P(S, run('Umowa'), E, R), after: P(S, run('Umowa'), E, R),
    notesBefore: notes(P(run('Uwaga'))), notesAfter: notes(P(S, run('Uwaga'), E)) },
  { name: 'R5b-E (E4): an untracked change of a paragraph between the start and the end of a range',
    before: P(S, run('Umowa')) + P(run('środek')) + P(run('koniec'), E, R), after: P(S, run('Umowa')) + P(run('środkowy')) + P(run('koniec'), E, R) },
  { name: 'R5b-E (E4): an untracked change of a paragraph between a start and an end standing between paragraphs',
    before: S + P(run('środek')) + E + P(run('koniec'), R), after: S + P(run('zmiana')) + E + P(run('koniec'), R) },
];

/** Draft mode: the operation's untracked edit, in the visible text of `anchorId`. */
const edit = (anchorId: string, start: number, end: number, delta = 0): OperationEdit => ({ anchorId, start, end, delta });
const DRAFT_VIOLATIONS: Row[] = [
  { name: 'G2: a start moved past a deletion in a paragraph the edit does not touch',
    before: P(run('A'), del(3, 'xx'), S, run('B'), E, R) + P(run('Inny tekst')),
    after: P(run('A'), S, del(3, 'xx'), run('B'), E, R) + P(run('Inny tekst!')), edit: edit('p_002', 10, 10, 1) },
  { name: 'G2: a start moved past a deletion in the paragraph the edit touches',
    before: P(run('A'), del(3, 'xx'), S, run('B'), E, R, run(' z')), after: P(run('A'), S, del(3, 'xx'), run('B'), E, R, run(' y')),
    edit: edit('p_001', 3, 4) },
  { name: 'G2: the whole range moved to another paragraph of the same length (no paraId)',
    before: P(S, run('Ab'), E, R) + P(run('Cd')) + P(run('z')), after: P(run('Ab')) + P(S, run('Cd'), E, R) + P(run('y')),
    edit: edit('p_003', 0, 1) },
  { name: 'R5b-F (F3): typography without tracking shortens the covered text ("..." to "…")',
    before: P(S, run('Umowa...'), E, R, run(' koniec')), after: P(S, run('Umowa…'), E, R, run(' koniec')), edit: TYPOGRAPHY_SUBSTITUTIONS },
  { name: 'R5b-F (F3): typography without tracking moves the range end by one character (same length overall)',
    before: P(S, run('Umowa - ab'), E, R, run(' koniec')), after: P(S, run('Umowa - a'), E, R, run('b koniec')), edit: TYPOGRAPHY_SUBSTITUTIONS },
  { name: 'R5b-F (F3): typography without tracking moves the range to another paragraph of the same length',
    before: P(S, run('Ab'), E, R) + P(run('Cd')), after: P(run('Ab')) + P(S, run('Cd'), E, R), edit: TYPOGRAPHY_SUBSTITUTIONS },
  { name: 'R5b-F (F3): typography without tracking changes a foreign deletion',
    before: P(S, run('Umowa '), fdel(6, 'a - b'), E, R), after: P(S, run('Umowa '), fdel(6, 'a – b'), E, R), edit: TYPOGRAPHY_SUBSTITUTIONS },
];
const DRAFT_LEGITIMATE: Row[] = [
  { name: 'draft: an edit after the range in the same paragraph', before: P(S, run('Umowa'), E, R, run(' z')), after: P(S, run('Umowa'), E, R, run(' yy')),
    edit: edit('p_001', 6, 7, 1) },
  { name: 'draft: an edit inside the range, away from its boundaries', before: P(S, run('Umowa o dzieło'), E, R), after: P(S, run('Umowa z dzieło'), E, R),
    edit: edit('p_001', 6, 7) },
  { name: 'draft: an edit in another paragraph', before: P(S, run('Umowa'), E, R) + P(run('z')), after: P(S, run('Umowa'), E, R) + P(run('yy')),
    edit: edit('p_002', 0, 1, 1) },
  { name: 'R5b-E (E2): draft mode, a new untracked paragraph after the commented one', before: P(S, run('Umowa'), E, R) + P(run('z')),
    after: P(S, run('Umowa'), E, R) + P(run('Nowy')) + P(run('z')), edit: { anchorId: 'p_002', start: 0, end: 0, delta: 0, newParagraph: true } },
  { name: 'R5b-F (F3): typography without tracking replaces characters one for one inside, at and outside a range',
    before: P(run('w domu - 5 '), S, run('"zł" - ok'), E, R, run(' z dnia 1 - 2')) + P(run('a - b')),
    after: P(run('w\u00a0domu \u2013 5\u00a0'), S, run('\u201ezł\u201d \u2013 ok'), E, R, run(' z\u00a0dnia 1 \u2013 2')) + P(run('a \u2013 b')), edit: TYPOGRAPHY_SUBSTITUTIONS },
];

for (const canonical of [true, false]) {
  const label = canonical ? 'canonical (folio)' : 'byte (ooxml)';
  for (const row of [...VIOLATIONS, ...DRAFT_VIOLATIONS]) {
    test(`R5b-D guard ${label}: violation — ${row.name}`, () => {
      assert.notEqual(guard(row, canonical), null);
    });
  }
  for (const row of [...LEGITIMATE, ...DRAFT_LEGITIMATE]) {
    test(`R5b-D guard ${label}: allowed — ${row.name}`, () => {
      assert.equal(guard(row, canonical), null);
    });
  }
}

async function open(t: TestContext, engine: EngineKind, body: string) {
  const zip = new JSZip();
  zip.file('word/document.xml', doc(body));
  zip.file('word/comments.xml', COMMENTS);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5d-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Zakres.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const opened = await hub.openDocument('Zakres.docx');
  return { hub, docId: opened.docId, dir };
}

const inspect = async (hub: LexDocxHubService, docId: string) => await hub.executeMcpTool('inspect_document', { docId }) as DocumentSnapshot;

/** The text between the comment's range start and end in the saved working copy (inserted text included, deleted not). */
async function coveredText(dir: string, original = false): Promise<string> {
  const zip = await JSZip.loadAsync(await fs.readFile(path.join(dir, 'Zakres.asystent.docx')));
  const xml = await zip.file('word/document.xml')!.async('string');
  const start = xml.search(/<w:commentRangeStart\b[^>]*w:id="1"/);
  const end = xml.search(/<w:commentRangeEnd\b[^>]*w:id="1"/);
  assert.ok(start >= 0 && end > start, 'the range is still there');
  // `original`: the text without the own insertions, deleted text included (what rejecting all own proposals gives).
  const covered = original ? xml.slice(start, end).replace(/<w:ins\b[^>]*w:author="Asystent"[^>]*>[\s\S]*?<\/w:ins>/g, '') : xml.slice(start, end);
  return [...covered.matchAll(original ? /<w:(?:t|delText)(?:\s[^>]*)?>([^<]*)<\/w:(?:t|delText)>/g : /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((match) => match[1]).join('');
}

async function decide(t: TestContext, engine: EngineKind, body: string, pick: (change: DocumentSnapshot['trackedChanges'][number]) => boolean, action: 'accept' | 'reject') {
  const { hub, docId, dir } = await open(t, engine, body);
  const target = (await inspect(hub, docId)).trackedChanges.find(pick);
  assert.ok(target, 'the change is listed');
  const result = await hub.resolveChange(docId, target.changeId, action);
  assert.equal(result.result.status, 'applied', result.result.reason);
  return coveredText(dir);
}

async function propose(t: TestContext, engine: EngineKind, body: string, oldText: string, newText: string) {
  const { hub, docId, dir } = await open(t, engine, body);
  const result = await hub.executeMcpTool('propose_edit', { docId, anchorId: 'p_001', oldText, newText, reason: 'Próba' }) as { status: string; reason?: string };
  assert.equal(result.status, 'applied', result.reason);
  return coveredText(dir, true);
}

for (const engine of ENGINE_KINDS) {
  test(`[${engine}] R5b-D F1: rejecting a foreign insertion between an own insertion and the range end is applied`, async (t) => {
    const covered = await decide(t, engine, P(S, run('Umowa '), ins(2, 'nowa'), fins(5, 'X'), E, R, run(' koniec.')),
      (change) => change.author === 'Kontrahent', 'reject');
    assert.equal(covered, 'Umowa nowa');
  });
  test(`[${engine}] R5b-D F2: rejecting a foreign deletion between an own insertion and the range end is applied`, async (t) => {
    const covered = await decide(t, engine, P(S, run('Umowa '), ins(2, 'nowa'), fdel(6, ' stara'), E, R, run(' koniec.')),
      (change) => change.author === 'Kontrahent', 'reject');
    assert.equal(covered, 'Umowa nowa stara');
  });
  test(`[${engine}] R5b-D F3: a second proposal right after an own insertion at the range start is applied`, async (t) => {
    const covered = await propose(t, engine, P(S, ins(2, 'Nowa'), run(' treść'), E, R, run(' koniec.')), 'treść', 'zmiana');
    // ooxml writes the new text inside the range, folio right after the range end; either way the range covers the
    // same original text.
    assert.equal(covered, ' treść');
  });
  test(`[${engine}] R5b-D F4: deleting the plain text between an own insertion and the range start is applied`, async (t) => {
    const covered = await propose(t, engine, P(ins(2, 'Nowa '), run('stara '), S, run('umowa'), E, R, run(' koniec.')), 'stara umowa', 'umowa');
    // ooxml rewrites "umowa" too (deleted inside the range, inserted before it); the range covers the same original text.
    assert.equal(covered, 'umowa');
  });
}

// R5b-F (F2): the D2 workflow: a deletion (the lawyer's or a foreign one) inside the Assistant's open insertion at a
// comment marker, then accepted or rejected; folio shortens the outer insertion and its w:id may be renumbered.
const nested = (author: string, at: 'inside' | 'end') => {
  const inner = `<w:del w:id="6" w:author="${author}" w:date="2024-02-01T00:00:00Z"><w:r><w:delText xml:space="preserve">stara </w:delText></w:r></w:del>`;
  const own = `<w:ins w:id="2" w:author="Asystent" w:date="2024-02-01T00:00:00Z">${run('nowa ')}${inner}${run('treść')}</w:ins>`;
  return at === 'inside' ? P(S, run('Umowa '), own, run(' dalej'), E, R, run(' koniec.')) : P(S, run('Umowa '), own, E, R, run(' koniec.'));
};
for (const engine of ENGINE_KINDS) {
  for (const author of ['Mecenas Testowy', 'Kontrahent']) {
    for (const at of ['inside', 'end'] as const) {
      for (const action of ['accept', 'reject'] as const) {
        test(`[${engine}] R5b-F (F2): a deletion by ${author} inside an open own insertion ${at === 'inside' ? 'inside the range' : 'at the range end'}, ${action}ed`, async (t) => {
          const covered = await decide(t, engine, nested(author, at), (change) => change.author === author, action);
          const kept = action === 'accept' ? 'nowa treść' : 'nowa stara treść';
          assert.equal(covered, `Umowa ${kept}${at === 'inside' ? ' dalej' : ''}`);
        });
      }
      test(`[${engine}] R5b-F (F2): a deletion by ${author} inside an open own insertion ${at === 'inside' ? 'inside the range' : 'at the range end'}, accept_all by author`, async (t) => {
        const { hub, docId, dir } = await open(t, engine, nested(author, at));
        const result = await hub.acceptAllChanges(docId, author) as { acceptedCount?: number; decisionMessage?: string };
        assert.equal(result.acceptedCount, 1, result.decisionMessage);
        assert.equal(await coveredText(dir), `Umowa nowa treść${at === 'inside' ? ' dalej' : ''}`);
      });
    }
  }
}

// R5b-G (G1): the reviewer's scenario: P1 ends with a deleted paragraph mark and holds the Assistant's insertion with two
// nested deletions of the lawyer; P2 holds another Assistant insertion. One nested deletion accepted, then everything
// accepted: the merge of P1 into P2 must not make P1's insertion take the w:id of P2's (decided) one, and what the
// bulk decision reports is what the file holds.
const lawyerDel = (id: number, text: string) => `<w:del w:id="${id}" w:author="Mecenas Testowy" w:date="2024-02-01T00:00:00Z"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
/** The working copy edited "in Word" (the XML changed), then the case reopened by a new hub (with its .session.json). */
async function reopenEdited(dir: string, edit: (xml: string) => string) {
  const working = path.join(dir, 'Zakres.asystent.docx');
  const zip = await JSZip.loadAsync(await fs.readFile(working));
  zip.file('word/document.xml', edit(await zip.file('word/document.xml')!.async('string')));
  await fs.writeFile(working, await zip.generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const opened = await hub.openDocument('Zakres.docx');
  return { hub, docId: opened.docId };
}
/** The run with exactly `text` replaced by pieces: a plain piece stays inserted text, `[piece]` becomes a nested deletion. */
function splitRun(xml: string, text: string, pieces: string[], firstId: number): string {
  const runWith = new RegExp(`<w:r>((?:<w:rPr>(?:(?!<\\/w:rPr>)[\\s\\S])*<\\/w:rPr>)?)<w:t(?:\\s[^>]*)?>${text}<\\/w:t><\\/w:r>`);
  assert.match(xml, runWith, `one run "${text}"`);
  let id = firstId;
  return xml.replace(runWith, (_w, rPr: string) => pieces.map((piece) => (piece.startsWith('[')
    ? lawyerDel(id++, piece.slice(1, -1)).replace('<w:r>', `<w:r>${rPr}`)
    : `<w:r>${rPr}<w:t xml:space="preserve">${piece}</w:t></w:r>`)).join(''));
}
const MARK_DELETED = '<w:rPr><w:del w:id="9100" w:author="Mecenas Testowy" w:date="2024-02-01T00:00:00Z"/></w:rPr>';
test('[folio] R5b-G (G1): one nested deletion accepted, then all changes accepted: no change decided under another one\'s w:id', async (t) => {
  const { hub, docId, dir } = await open(t, 'folio', P(run('Umowa o karze.')) + P(run('Druga umowa.')));
  for (const [anchorId, oldText, newText] of [['p_001', 'karze', 'kara umowna 20% brutto'], ['p_002', 'umowa', 'kara umowna 10%']]) {
    const proposed = await hub.executeMcpTool('propose_edit', { docId, anchorId, oldText, newText, reason: 'Próba' }) as { status: string; reason?: string };
    assert.equal(proposed.status, 'applied', proposed.reason);
  }
  const again = await reopenEdited(dir, (xml) => {
    const split = splitRun(xml, 'kara umowna 20% brutto', ['kara', '[ umowna]', ' 20%', '[ brutto]'], 9001);
    // The first paragraph's mark deleted by the lawyer (P1 joins P2 when it is accepted).
    const body = split.indexOf('<w:body>');
    const first = /<w:p\b[^>]*>(<w:pPr>)?/.exec(split.slice(body))!;
    const at = body + first.index + first[0].length;
    return first[1] ? `${split.slice(0, at)}${MARK_DELETED}${split.slice(at)}` : `${split.slice(0, at)}<w:pPr>${MARK_DELETED}</w:pPr>${split.slice(at)}`;
  });
  const nested = (await inspect(again.hub, again.docId)).trackedChanges.find((change) => change.author === 'Mecenas Testowy' && /umowna/.test(change.oldText));
  assert.ok(nested, 'the first nested deletion is listed');
  const one = await again.hub.resolveChange(again.docId, nested.changeId, 'accept');
  assert.equal(one.result.status, 'applied', one.result.reason);
  const listed = (await inspect(again.hub, again.docId)).trackedChanges;
  const all = await again.hub.acceptAllChanges(again.docId) as { acceptedCount?: number; decisionMessage?: string };
  const left = (await inspect(again.hub, again.docId)).trackedChanges;
  const xml = await (await JSZip.loadAsync(await fs.readFile(path.join(dir, 'Zakres.asystent.docx')))).file('word/document.xml')!.async('string');
  const text = [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
  // What the bulk decision reports is what happened: each change counted is gone, each change left is not counted.
  assert.equal(all.acceptedCount, listed.length - left.length, all.decisionMessage);
  if (left.length === 0) assert.equal(text, 'Umowa o kara 20%.Druga kara umowna 10%.');
  else assert.ok(left.some((change) => change.author === 'Asystent' && /20%/.test(change.newText)), 'the refused proposal of P1 is still listed');
});

// R5b-G (G2): a proposal made in LexDocx (its record in .asystent.session.json), a deletion of the lawyer inside it made
// in Word, the case reopened: the deletion accepted, then the proposal accepted and (in another run) rejected.
for (const action of ['accept', 'reject'] as const) {
  test(`[folio] R5b-G (G2): after reopening with the case file, a proposal that lost text to an accepted nested deletion is ${action}ed`, async (t) => {
    const { hub, docId, dir } = await open(t, 'folio', P(S, run('Umowa o dzieło'), E, R, run(' koniec.')));
    const proposed = await hub.executeMcpTool('propose_edit', { docId, anchorId: 'p_001', oldText: 'dzieło', newText: 'NOWY STARY TEKST', reason: 'Próba' }) as { status: string; reason?: string; changeId?: string };
    assert.equal(proposed.status, 'applied', proposed.reason);
    const working = path.join(dir, 'Zakres.asystent.docx');
    const zip = await JSZip.loadAsync(await fs.readFile(working));
    const xml = await zip.file('word/document.xml')!.async('string');
    const runWith = /<w:r>((?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?)<w:t(?:\s[^>]*)?>NOWY STARY TEKST<\/w:t><\/w:r>/;
    assert.match(xml, runWith);
    zip.file('word/document.xml', xml.replace(runWith, (_w, rPr: string) =>
      `<w:r>${rPr}<w:t xml:space="preserve">NOWY </w:t></w:r>${lawyerDel(9001, 'STARY ').replace('<w:r>', `<w:r>${rPr}`)}<w:r>${rPr}<w:t>TEKST</w:t></w:r>`));
    await fs.writeFile(working, await zip.generateAsync({ type: 'nodebuffer' }));
    const again = new LexDocxHubService(dir, 'Mecenas Testowy');
    const reopened = await again.openDocument('Zakres.docx');
    const changes = (await inspect(again, reopened.docId)).trackedChanges;
    const nested = changes.find((change) => change.author === 'Mecenas Testowy');
    assert.ok(nested, 'the nested deletion is listed after reopening');
    const first = await again.resolveChange(reopened.docId, nested.changeId, 'accept');
    assert.equal(first.result.status, 'applied', first.result.reason);
    const own = (await inspect(again, reopened.docId)).trackedChanges.find((change) => change.author === 'Asystent');
    assert.ok(own, 'the proposal is still listed');
    const decided = await again.resolveChange(reopened.docId, own.changeId, action);
    assert.equal(decided.result.status, 'applied', decided.result.reason);
    const after = await inspect(again, reopened.docId);
    assert.equal(after.trackedChanges.length, 0, 'nothing is left open');
    // folio writes the new text right after the range end; the paragraph reads as decided.
    assert.equal(after.anchors.find((anchor) => anchor.anchorId === 'p_001')!.visibleText, action === 'accept' ? 'Umowa o NOWY TEKST koniec.' : 'Umowa o dzieło koniec.');
    // The comment covers the same original text as before the proposal ("o dzieło" with the proposal rejected).
    if (action === 'reject') assert.equal(await coveredText(dir), 'Umowa o dzieło');
  });
}

// R5b-H: the isolated G1 case: P1's proposal cannot be decided (its text was changed in Word, so it is not the one
// recorded), P1's mark deleted by the lawyer, P2 holds another proposal. Accepting everything joins P1 and P2 and
// folio renumbers P1's open insertion. What the bulk decision reports (count, unresolved) must be what the saved file
// holds, read with our own parser.
for (const engine of ENGINE_KINDS) {
  test(`[${engine}] R5b-H: a bulk decision reports as resolved only what left the file (a refused proposal renumbered by a paragraph join)`, async (t) => {
    const { hub, docId, dir } = await open(t, engine, P(run('Umowa o karze.')) + P(run('Druga umowa.')));
    for (const [anchorId, oldText, newText] of [['p_001', 'karze.', 'karze. Kara umowna 20% brutto'], ['p_002', 'umowa', 'kara umowna 10%']]) {
      const proposed = await hub.executeMcpTool('propose_edit', { docId, anchorId, oldText, newText, reason: 'Próba' }) as { status: string; reason?: string };
      assert.equal(proposed.status, 'applied', proposed.reason);
    }
    const working = path.join(dir, 'Zakres.asystent.docx');
    const zip = await JSZip.loadAsync(await fs.readFile(working));
    let xml = await zip.file('word/document.xml')!.async('string');
    // folio inserts " Kara…" alone, the old engine rewrites "karze. Kara…" as one insertion.
    assert.match(xml, />(?:karze\. | ?)Kara umowna 20% brutto</, 'the proposal is one run');
    // In Word: the inserted text changed without tracking and its end deleted with tracking, the first paragraph's mark deleted with tracking.
    xml = splitRun(xml.replace(/>((?:karze\. | ?))Kara umowna 20% brutto</, '>$1Kara umowna 25% brutto<'), '(?:karze\\. | ?)Kara umowna 25% brutto', [' Kara umowna 25%', '[ brutto]'], 9001);
    const body = xml.indexOf('<w:body>');
    const first = /<w:p\b[^>]*>(<w:pPr>)?/.exec(xml.slice(body))!;
    const at = body + first.index + first[0].length;
    xml = first[1] ? `${xml.slice(0, at)}${MARK_DELETED}${xml.slice(at)}` : `${xml.slice(0, at)}<w:pPr>${MARK_DELETED}</w:pPr>${xml.slice(at)}`;
    zip.file('word/document.xml', xml);
    await fs.writeFile(working, await zip.generateAsync({ type: 'nodebuffer' }));
    const again = new LexDocxHubService(dir, 'Mecenas Testowy');
    const reopened = await again.openDocument('Zakres.docx');
    const listed = (await inspect(again, reopened.docId)).trackedChanges.length;
    const all = await again.acceptAllChanges(reopened.docId) as { acceptedCount: number; unresolved: Array<{ changeId: string }>; decisionMessage: string };
    const saved = await (await JSZip.loadAsync(await fs.readFile(working))).file('word/document.xml')!.async('string');
    const openInFile = new Set([...saved.matchAll(/<w:(?:ins|del)\b[^>]*\bw:id="(\d+)"/g)].map((m) => m[1])).size;
    assert.equal(all.acceptedCount + all.unresolved.length, listed, all.decisionMessage);
    if (openInFile > 0) assert.ok(all.unresolved.length > 0, `${openInFile} revision(s) still open in the file, but the report says: ${all.decisionMessage}`);
    else assert.equal(all.unresolved.length, 0, all.decisionMessage);
  });
}
