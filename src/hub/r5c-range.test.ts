/**
 * R5b-C: what a foreign comment range covers is an invariant of every operation, independent of how the document is
 * read (without own insertions, with them accepted). Table-driven over the moves of a range boundary: into, out of and
 * within an own insertion, across plain text left and right, a whole range shifted by the length an own insertion
 * lost, duplicated comment ids, a rewrite of an own insertion with a boundary at it or inside it: each a violation.
 * The legitimate cases (a rewrite of an own insertion fully inside a range, away from its boundaries; accepting or
 * rejecting a covered own change, one or in bulk; a proposal elsewhere or inside the range away from its boundaries):
 * none is a violation. Both the canonical (folio) and the byte (ooxml) comparison. Then typography on both engines with
 * the reviewer's examples: a boundary at or inside the insertion means a refusal, never a changed range.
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
import { collectForeignElements, describeForeignInvariantViolation } from '../core/foreign-invariant';
import type { ForeignChangeKey } from '../core/ooxml-engine';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const OWN = new Set(['Asystent']);
const COMMENTS = `<?xml version="1.0"?><w:comments ${W}><w:comment w:id="1" w:author="Kontrahent" w:date="2024-01-01T00:00:00Z" w:initials="K"><w:p><w:r><w:t>Uwaga kontrahenta</w:t></w:r></w:p></w:comment></w:comments>`;
const doc = (body: string) => `<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (id: number, text: string) => `<w:ins w:id="${id}" w:author="Asystent" w:date="2024-02-01T00:00:00Z">${run(text)}</w:ins>`;
const del = (id: number, text: string) =>
  `<w:del w:id="${id}" w:author="Asystent" w:date="2024-02-01T00:00:00Z"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const P = (...parts: string[]) => `<w:p>${parts.join('')}</w:p>`;
const S = '<w:commentRangeStart w:id="1"/>';
const E = '<w:commentRangeEnd w:id="1"/>';
const R = '<w:r><w:commentReference w:id="1"/></w:r>';
const key = (name: 'w:ins' | 'w:del', id: number): ForeignChangeKey => ({ part: 'word/document.xml', name, revisionId: String(id), author: 'Asystent' });

const guard = (before: string, after: string, resolved: ForeignChangeKey[], canonical: boolean) =>
  describeForeignInvariantViolation(
    collectForeignElements(new Map([['word/document.xml', doc(before)], ['word/comments.xml', COMMENTS]]), OWN),
    collectForeignElements(new Map([['word/document.xml', doc(after)], ['word/comments.xml', COMMENTS]]), OWN),
    resolved,
    { canonical },
  );

interface Row { name: string; before: string; after: string; resolved?: ForeignChangeKey[] }

const VIOLATIONS: Row[] = [
  { name: 'typography puts the last character of a covered insertion after the range end (reviewer)',
    before: P(S, run('Umowa '), ins(2, '"tekst"'), E, R, run(' koniec.')),
    after: P(S, run('Umowa '), ins(9, '„tekst'), E, ins(9, '”'), R, run(' koniec.')) },
  { name: 'end moved from after an own insertion to before it', before: P(S, run('Umowa '), ins(2, 'w domu'), E, R, run(' koniec.')),
    after: P(S, run('Umowa '), E, R, ins(2, 'w domu'), run(' koniec.')) },
  { name: 'start moved from before an own insertion to after it', before: P(run('Umowa '), S, ins(2, 'w domu'), run(' koniec.'), E, R),
    after: P(run('Umowa '), ins(2, 'w domu'), S, run(' koniec.'), E, R) },
  { name: 'start moved into an own insertion (plain|ins -> ins|ins)', before: P(run('Umowa '), S, ins(2, 'w domu'), run(' koniec.'), E, R),
    after: P(run('Umowa '), ins(2, 'w '), S, ins(2, 'domu'), run(' koniec.'), E, R) },
  { name: 'end moved into an own insertion (ins|plain -> ins|ins)', before: P(S, run('Umowa '), ins(2, 'w domu'), E, R, run(' koniec.')),
    after: P(S, run('Umowa '), ins(2, 'w do'), E, R, ins(2, 'mu'), run(' koniec.')) },
  { name: 'end moved within an own insertion', before: P(S, run('Umowa '), ins(2, 'w do'), E, R, ins(2, 'mu'), run(' k.')),
    after: P(S, run('Umowa '), ins(2, 'w '), E, R, ins(2, 'domu'), run(' k.')) },
  { name: 'start moved from inside an own insertion to its edge', before: P(run('Umowa '), ins(2, 'w domu '), S, ins(2, '- 5 zł'), run(' koniec.'), E, R),
    after: P(run('Umowa '), S, ins(2, 'w domu - 5 zł'), run(' koniec.'), E, R) },
  { name: 'start moved left across plain text', before: P(run('Umowa '), S, run('koniec'), E, R), after: P(run('Umow'), S, run('a koniec'), E, R) },
  { name: 'end moved right across plain text', before: P(S, run('Umowa '), E, R, run('koniec')), after: P(S, run('Umowa k'), E, R, run('oniec')) },
  { name: 'whole range shifted right by the length an own insertion before it lost', before: P(ins(2, 'xyz'), S, run('ab'), E, R, run('ab')),
    after: P(ins(2, 'x'), run('ab'), S, run('ab'), E, R) },
  { name: 'whole range shifted right by the length of a rejected own insertion before it', before: P(ins(2, 'ab'), S, run('ab'), E, R, run('ab')),
    after: P(run('ab'), S, run('ab'), E, R), resolved: [key('w:ins', 2)] },
  { name: 'whole range shifted left by the length of an accepted own insertion before it', before: P(run('ab'), ins(2, 'ab'), S, run('ab'), E, R),
    after: P(run('ab'), S, run('ab'), E, R, run('ab')), resolved: [key('w:ins', 2)] },
  { name: 'one of two starts with the same id moved', before: P(S, run('Umowa '), S, run('koniec'), E, R),
    after: P(S, S, run('Umowa koniec'), E, R) },
  { name: 'a range written for a comment that had only a reference (R5b-6)', before: P(run('Umowa koniec'), R),
    after: P(S, run('Umowa koniec'), E, R) },
  { name: 'a start with the same id added',before: P(S, run('Umowa koniec'), E, R), after: P(S, run('Umowa '), S, run('koniec'), E, R) },
  { name: 'a start with the same id removed', before: P(S, run('Umowa '), S, run('koniec'), E, R), after: P(S, run('Umowa koniec'), E, R) },
  { name: 'an own insertion at the range end rewritten (another id and text)', before: P(S, run('Umowa '), ins(2, 'w domu - 5 zł'), E, R, run(' koniec.')),
    after: P(S, run('Umowa '), ins(9, 'w domu – 5 zł'), E, R, run(' koniec.')) },
  { name: 'an own insertion with the range start inside it rewritten', before: P(run('U '), ins(2, '"te'), S, ins(2, 'kst"'), run(' k'), E, R),
    after: P(run('U '), ins(9, '„te'), S, ins(9, 'kst”'), run(' k'), E, R) },
  { name: 'covered own insertion rejected, but the end moved onto the plain text before it', before: P(S, run('Umowa '), ins(2, 'nowa'), E, R, run(' koniec')),
    after: P(S, run('Umowa'), E, R, run(' koniec')), resolved: [key('w:ins', 2)] },
];

const LEGITIMATE: Row[] = [
  { name: 'nothing changes', before: P(S, run('Umowa '), ins(2, 'w domu'), E, R), after: P(S, run('Umowa '), ins(2, 'w domu'), E, R) },
  { name: 'an own insertion fully inside the range, away from its boundaries, rewritten (typography)',
    before: P(S, run('Umowa '), ins(2, 'w domu - 5 zł'), run(' koniec'), E, R, run('.')),
    after: P(S, run('Umowa '), ins(9, 'w domu – 5 zł'), run(' koniec'), E, R, run('.')) },
  { name: 'a covered own insertion at the range end rejected', before: P(S, run('Umowa '), ins(2, 'w domu'), E, R, run(' koniec.')),
    after: P(S, run('Umowa '), E, R, run(' koniec.')), resolved: [key('w:ins', 2)] },
  { name: 'a covered own insertion at the range end accepted', before: P(S, run('Umowa '), ins(2, 'w domu'), E, R, run(' koniec.')),
    after: P(S, run('Umowa '), run('w domu'), E, R, run(' koniec.')), resolved: [key('w:ins', 2)] },
  { name: 'a covered own deletion accepted', before: P(S, run('Umowa '), del(3, 'stara '), run('koniec'), E, R),
    after: P(S, run('Umowa '), run('koniec'), E, R), resolved: [key('w:del', 3)] },
  { name: 'a covered own deletion rejected', before: P(S, run('Umowa '), del(3, 'stara '), run('koniec'), E, R),
    after: P(S, run('Umowa '), run('stara '), run('koniec'), E, R), resolved: [key('w:del', 3)] },
  { name: 'an own insertion before the range rejected', before: P(ins(2, 'ab'), S, run('ab'), E, R), after: P(S, run('ab'), E, R), resolved: [key('w:ins', 2)] },
  { name: 'an own insertion before the range accepted', before: P(ins(2, 'ab'), S, run('ab'), E, R), after: P(run('ab'), S, run('ab'), E, R), resolved: [key('w:ins', 2)] },
  { name: 'a proposal elsewhere in the paragraph', before: P(S, run('Umowa '), ins(2, 'w domu'), E, R, run(' koniec.')),
    after: P(S, run('Umowa '), ins(2, 'w domu'), E, R, run(' koniec'), ins(3, ' nowy'), run('.')) },
  { name: 'a proposal inside the range, away from its boundaries', before: P(S, run('Umowa o dzieło'), E, R),
    after: P(S, run('Umowa '), del(3, 'o'), ins(4, 'z'), run(' dzieło'), E, R) },
  { name: 'bulk acceptance of own insertions before and inside the range', before: P(ins(2, 'Na '), S, run('Umowa '), ins(3, 'nowa'), run(' koniec'), E, R),
    after: P(run('Na '), S, run('Umowa '), run('nowa'), run(' koniec'), E, R), resolved: [key('w:ins', 2), key('w:ins', 3)] },
  { name: 'a bulk decision that lists a covered own insertion at the boundary but leaves it open',
    before: P(S, run('Umowa '), ins(2, 'nowa'), E, R, run(' koniec')), after: P(S, run('Umowa '), ins(2, 'nowa'), E, R, run(' koniec')),
    resolved: [key('w:ins', 2)] },
  { name: 'bulk rejection of own insertions before and inside the range', before: P(ins(2, 'Na '), S, run('Umowa '), ins(3, 'nowa'), run(' koniec'), E, R),
    after: P(S, run('Umowa '), run(' koniec'), E, R), resolved: [key('w:ins', 2), key('w:ins', 3)] },
];

for (const canonical of [true, false]) {
  const label = canonical ? 'canonical (folio)' : 'byte (ooxml)';
  for (const row of VIOLATIONS) {
    test(`R5b-C guard ${label}: violation — ${row.name}`, () => {
      assert.notEqual(guard(row.before, row.after, row.resolved ?? [], canonical), null);
    });
  }
  for (const row of LEGITIMATE) {
    test(`R5b-C guard ${label}: allowed — ${row.name}`, () => {
      assert.equal(guard(row.before, row.after, row.resolved ?? [], canonical), null);
    });
  }
}

async function open(t: TestContext, engine: EngineKind, body: string) {
  const zip = new JSZip();
  zip.file('word/document.xml', doc(body));
  zip.file('word/comments.xml', COMMENTS);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5c-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Zakres.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const opened = await hub.openDocument('Zakres.docx');
  return { hub, docId: opened.docId, dir };
}

const inspect = async (hub: LexDocxHubService, docId: string) => await hub.executeMcpTool('inspect_document', { docId }) as DocumentSnapshot;

/** The text between the comment's range start and end in the saved working copy (all text, inserted included). */
async function coveredText(dir: string): Promise<string> {
  const zip = await JSZip.loadAsync(await fs.readFile(path.join(dir, 'Zakres.asystent.docx')));
  const xml = await zip.file('word/document.xml')!.async('string');
  const start = xml.search(/<w:commentRangeStart\b[^>]*w:id="1"/);
  const end = xml.search(/<w:commentRangeEnd\b[^>]*w:id="1"/);
  assert.ok(start >= 0 && end > start, 'the range is still there');
  return [...xml.slice(start, end).matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((match) => match[1]).join('');
}

const AT_BOUNDARY: Record<string, string> = {
  'the range covers „Umowa "tekst"” and ends right after the insertion (reviewer)': P(S, run('Umowa '), ins(2, '"tekst"'), E, R, run(' koniec.')),
  'the range covers only "tekst" inside the insertion (reviewer)': P(run('Umowa '), ins(2, '"'), S, ins(2, 'tekst'), E, R, ins(2, '"'), run(' koniec.')),
  'the range covers only „a” inside the insertion (reviewer)': P(run('Umowa '), ins(2, '"x" '), S, ins(2, 'a'), E, R, ins(2, ' w domu'), run(' koniec.')),
  'the markers stand inside the w:ins element around "tekst"': P(run('Umowa '),
    `<w:ins w:id="2" w:author="Asystent" w:date="2024-02-01T00:00:00Z">${run('"')}${S}${run('tekst')}${E}${R}${run('"')}</w:ins>`, run(' koniec.')),
  'the markers stand inside the w:ins element around „a”': P(run('Umowa '),
    `<w:ins w:id="2" w:author="Asystent" w:date="2024-02-01T00:00:00Z">${run('"x" ')}${S}${run('a')}${E}${R}${run(' w domu')}</w:ins>`, run(' koniec.')),
  'the range covers the insertion and the text before it': P(S, run('Umowa '), ins(2, 'w domu - 5 zł'), E, R, run(' koniec.')),
  'the range starts right before the insertion': P(run('Umowa '), S, ins(2, 'w domu - 5 zł'), run(' koniec.'), E, R),
};

for (const engine of ENGINE_KINDS) {
  for (const [name, body] of Object.entries(AT_BOUNDARY)) {
    test(`[${engine}] R5b-C typography of an insertion with a foreign comment boundary at it or inside it is refused: ${name}`, async (t) => {
      const { hub, docId } = await open(t, engine, body);
      const before = (await inspect(hub, docId)).anchors.map((anchor) => anchor.visibleText);
      const result = await hub.executeMcpTool('apply_typography', { docId, scope: 'new_changes_only' }) as { status: string; reason?: string; updatedSegments?: number };
      // A refusal with a reason, or nothing to change (the projection splits the insertion at the markers, and a lone
      // quote is not a pair): a silent change of what the comment covers is never allowed.
      if (result.status === 'applied') assert.equal(result.updatedSegments, 0, 'applied only when there was nothing to change');
      else assert.ok(result.reason && result.reason.length > 20, result.reason);
      // folio says why before it touches the insertion (folio's replaceRange would move the boundary).
      if (engine === 'folio' && result.status === 'rejected') assert.match(result.reason!, /granica komentarza stoi we wstawce Asystenta/);
      assert.deepEqual((await inspect(hub, docId)).anchors.map((anchor) => anchor.visibleText), before);
    });
  }

  test(`[${engine}] R5b-C typography of an insertion inside a foreign comment range, away from its boundaries, is applied and the range covers the same`, async (t) => {
    const { hub, docId, dir } = await open(t, engine, P(S, run('Umowa '), ins(2, 'w domu - 5 zł'), run(' koniec'), E, R, run('.')));
    const result = await hub.executeMcpTool('apply_typography', { docId, scope: 'new_changes_only' }) as { status: string; reason?: string };
    assert.equal(result.status, 'applied', result.reason);
    assert.equal(await coveredText(dir), 'Umowa w domu – 5 zł koniec');
  });
}
