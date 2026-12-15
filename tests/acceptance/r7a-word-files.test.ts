/**
 * R7a (B8, D12 punkt 2): publiczne pliki zapisane przez Microsoft Word przechodza cala droge: otwarcie, edycja
 * (zmiana sladzona, nowy akapit, komentarz), decyzje (przyjecie, odrzucenie), zapis kopii roboczej, eksport
 * X.klient.docx i X.final.docx prawdziwa sciezka eksportu, ponowne otwarcie kazdego wyniku w hubie.
 *
 * CZEGO TEN TEST NIE DOWODZI: ze Word otworzy wynik bez komunikatu naprawy. Tego nie da sie sprawdzic bez Worda
 * (to R7b, recznie). Tytuly testow i dokument docs/review/runda-r7a.md nazywaja dokladnie to, co jest sprawdzane:
 *   (a) kazda czesc XML jest poprawnie zbudowana;
 *   (b) cele relacji istnieja, [Content_Types].xml obejmuje kazda czesc;
 *   (c) identyfikatory, ktore Word chce miec unikalne, sa unikalne (zmiany, zakladki, komentarze, przypisy, w14:paraId < 0x80000000, durableId);
 *   (d) odwolania do komentarzy i przypisow rozwiazuja sie w obie strony;
 *   (e) prefiksy z mc:Ignorable sa zadeklarowane na korzeniu czesci, a atrybuty rozszerzen sa nimi objete;
 *   (f) LibreOffice (jesli jest na maszynie) konwertuje kazdy wynik bez bledu;
 *   (g) w pliku klienta i finalnym nie ma sladu Asystenta, plik finalny nie ma zmian ani komentarzy;
 *   (h) cudze zmiany i komentarze oryginalu przezyly bez zmian w kopii roboczej i w pliku klienta.
 * Kontrole (a)-(e) sa liczone WZGLEDEM ORYGINALU: wynik nie moze miec zadnego znaleziska, ktorego nie mial oryginal
 * (znane osobliwosci plikow z Worda sa w tests/helpers/ooxml-integrity.test.ts).
 * Dane: tylko publiczne (tests/fixtures/word/OPIS.md).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, inspect, occurrenceOf, openCase, reopenCase, type Case, type InspectedAnchor } from './helpers';
import { confirmationOf, traceCount, zipTexts } from './r4-helpers';
import { SOFFICE, convertToPdf } from './soffice';
import { checkPackage, describeFindings, newFindings, type Finding } from '../helpers/ooxml-integrity';
import { assistantTraces, foreignContent } from '../helpers/word-output-checks';

const NAME = 'mec. Anna Nowak';
const dir = path.join(import.meta.dirname, '..', 'fixtures', 'word');
const FIXTURES = fs.readdirSync(dir).filter((file) => file.endsWith('.docx')).map((file) => file.replace(/\.docx$/, '')).sort();
const bytesOf = (fixture: string): Buffer => fs.readFileSync(path.join(dir, `${fixture}.docx`));
const sha256 = (bytes: Uint8Array): string => crypto.createHash('sha256').update(bytes).digest('hex');

const LO_AVAILABLE = spawnSync(SOFFICE, ['--version'], { timeout: 60_000 }).status === 0;
const LO_SKIP = LO_AVAILABLE ? false : 'LibreOffice nie jest zainstalowany na tej maszynie (brak /Applications/LibreOffice.app i polecenia soffice); kontrola (f) pominięta.';

// Fixtures whose foreign tracked changes are of kinds the hub cannot decide (paragraph/table property changes): the clean export is refused by design.
const FOREIGN_BLOCKS_CLEAN: Record<string, RegExp> = { 'zmiany-sledzone-oxpt': /Eksport czysty .* zablokowany/ };

interface Snapshot {
  docRevision: number;
  anchors: InspectedAnchor[];
  trackedChanges: Array<{ changeId: string; author: string; anchorId: string; oldText: string; newText: string; needsVerification?: boolean; fingerprint?: string }>;
  comments: Array<{ id: string; author: string; body?: string }>;
  clientExportBlockers: string[];
  cleanExportBlockers: string[];
  hiddenText?: { fingerprint: string };
}
const snapshotOf = async (c: Case): Promise<Snapshot> => await inspect(c) as unknown as Snapshot;

/** Words of at least `min` letters, in order. */
const wordsOf = (text: string, min: number): string[] => [...text.matchAll(new RegExp(`\\p{L}{${min},}`, 'gu'))].map((match) => match[0]);

/** Anchors without foreign tracked changes that hold a word of five letters (text inside text boxes is not an anchor: see OPIS and runda-r7a). */
const usableAnchors = (snapshot: Snapshot): InspectedAnchor[] => snapshot.anchors.filter((anchor) => !anchor.hasTrackedChanges && wordsOf(anchor.visibleText, 5).length > 0);

/**
 * A tracked replacement of the first word that the engine accepts: a word inside a range of a foreign comment is refused
 * on purpose (it would change the comment's anchor), so the next word is tried.
 */
async function replaceFirstWord(c: Case, anchorId: string, suffix: string, coveredByForeign: string): Promise<{ word: string; changeId: string }> {
  const refusals: string[] = [];
  const anchor = (await snapshotOf(c)).anchors.find((candidate) => candidate.anchorId === anchorId)!;
  // A word that a foreign comment covers is left alone: replacing it is a legitimate change of the commented text (the range
  // then covers the new text), and check (h) compares what the ranges cover.
  for (const word of wordsOf(anchor.visibleText, 5).filter((candidate) => !coveredByForeign.includes(candidate))) {
    const answer = await call(c, 'propose_edit', {
      anchorId, ...occurrenceOf(anchor.visibleText, anchor.visibleText.indexOf(word), word.length), newText: `${word} ${suffix}`, reason: 'Zmiana testowa R7a.',
    });
    if (answer.status === 'applied') return { word, changeId: answer.changeId! };
    refusals.push(`${word}: ${answer.reason}`);
  }
  assert.fail(`no word of ${anchorId} could be replaced:\n${refusals.join('\n')}`);
}

async function commentOnFirstWord(c: Case, anchorId: string, avoid: string): Promise<string> {
  const refusals: string[] = [];
  const anchor = (await snapshotOf(c)).anchors.find((candidate) => candidate.anchorId === anchorId)!;
  // A quote must occur once in the paragraph (break-it 1.3: an ambiguous quote is refused), so words that repeat (signature
  // lines such as "data … podpis … data … podpis") are skipped; the whole paragraph is the last resort.
  const once = (quote: string) => anchor.visibleText.split(quote).length === 2;
  const candidates = [...wordsOf(anchor.visibleText, 3).filter((candidate) => candidate !== avoid && once(candidate)), anchor.visibleText.trim()];
  for (const word of candidates.filter((candidate) => candidate && once(candidate))) {
    const answer = await call(c, 'propose_comment', { anchorId, quote: word, body: 'Uwaga testowa do tej klauzuli.', category: 'question' });
    if (answer.status === 'applied') return word;
    refusals.push(`${word}: ${answer.reason}`);
  }
  assert.fail(`no word of ${anchorId} could be commented:\n${refusals.join('\n')}`);
}

const exportOptions = (snapshot: Snapshot): Record<string, unknown> => (snapshot.hiddenText ? { hiddenText: { action: 'keep', fingerprint: snapshot.hiddenText.fingerprint } } : {});

async function liveFindings(bytes: Uint8Array): Promise<Finding[]> {
  return checkPackage(bytes);
}

function assertNoNewFindings(label: string, original: Finding[], output: Uint8Array | Finding[]): Promise<void> | void {
  const check = (found: Finding[]): void => {
    const added = newFindings(original, found);
    assert.deepEqual(added.map((finding) => finding.code), [], `${label}: structural findings the original did not have:\n${describeFindings(added)}`);
  };
  return Array.isArray(output) ? check(output) : liveFindings(output).then(check);
}

function assertLibreOfficeConverts(label: string, file: string): void {
  const out = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-r7a-pdf-'));
  try {
    const converted = convertToPdf(file, out);
    assert.equal(converted.status, 0, `${label}: LibreOffice conversion failed: ${converted.stderr.slice(0, 300)}`);
    assert.ok(fs.readdirSync(out).some((name) => name.endsWith('.pdf')), `${label}: LibreOffice wrote a PDF`);
  } finally {
    fs.rmSync(out, { recursive: true, force: true });
  }
}

test('R7a provenance: every fixture is the file recorded in tests/fixtures/word/OPIS.md, saved by Microsoft Word', async () => {
  const opis = fs.readFileSync(path.join(dir, 'OPIS.md'), 'utf8');
  assert.ok(FIXTURES.length >= 5, `at least five Word files (have ${FIXTURES.length})`);
  for (const fixture of FIXTURES) {
    const row = opis.split('\n').find((line) => line.startsWith(`| \`${fixture}.docx\``));
    assert.ok(row, `${fixture} has a row in OPIS.md`);
    assert.ok(row.includes(`\`${sha256(bytesOf(fixture))}\``), `${fixture}: the sha256 in OPIS.md is the file's`);
    const zip = await JSZip.loadAsync(bytesOf(fixture));
    assert.match(await zip.file('docProps/app.xml')!.async('string'), /<Application>Microsoft Office Word<\/Application>/, fixture);
    assert.doesNotMatch(await zip.file('docProps/core.xml')!.async('string'), /<dc:creator>(?!Autor<|<\/)[^<]+/, `${fixture}: no personal name in dc:creator`);
  }
});

for (const engine of ENGINES) {
  for (const fixture of FIXTURES) {
    test(`[${engine}] R7a ${fixture}: open, edit, decide, save, export klient and final, reopen; structural checks (a)-(e), no assistant trace, foreign content kept`, async (t) => {
      const original = bytesOf(fixture);
      const originalFindings = await checkPackage(original);
      const c = await openCase(engine, fixture, LAWYER, original);
      t.after(c.cleanup);
      const before = await snapshotOf(c);
      const foreignBefore = await foreignContent(original, ['Asystent', NAME]);
      const usable = usableAnchors(before);
      const editable = usable.length > 0;
      if (!editable) assert.equal(fixture, 'pole-tekstowe-mammoth', 'only the file whose text is in a text box has nothing to edit');
      const insertAfter = (before.anchors.find((anchor) => anchor.hasAutoNumbering && !anchor.hasTrackedChanges) ?? before.anchors[0]).anchorId;

      // edit: a tracked replacement, a comment (on another paragraph when the file has enough of them), two new paragraphs after a numbered item.
      // The paragraph insertions come last: they renumber the anchors behind them.
      let edited: { word: string; changeId: string } | undefined;
      if (editable) {
        edited = await replaceFirstWord(c, usable[0].anchorId, 'zmieniony', foreignBefore.comments.map((entry) => entry.split('|').slice(3).join('|')).join(' '));
        const target = usable.length >= 4 ? usable[usable.length - 1] : usable[0];
        await commentOnFirstWord(c, target.anchorId, edited.word);
      }
      // A file whose only text is in a text box has no paragraph the Assistant can address: it goes through open, save, export and reopen only.
      let dropped: Awaited<ReturnType<typeof call>> | undefined;
      if (editable) {
        dropped = await call(c, 'propose_insert_paragraph', { afterAnchorId: insertAfter, text: 'Nowy ustęp do odrzucenia, wstawiony na potrzeby próby.', reason: 'Próba R7a.' });
        assert.equal(dropped.status, 'applied', dropped.reason);
        const kept = await call(c, 'propose_insert_paragraph', { afterAnchorId: insertAfter, text: 'Nowy ustęp do pozostawienia, wstawiony na potrzeby próby.', reason: 'Próba R7a.' });
        assert.equal(kept.status, 'applied', kept.reason);
      }

      // decisions: accept the replacement, reject one paragraph, leave the other pending
      if (edited) {
        const accepted = await c.hub.resolveChange(c.docId, edited.changeId, 'accept');
        assert.equal(accepted.result.status, 'applied', accepted.result.reason);
      }
      if (dropped) {
        const rejected = await c.hub.resolveChange(c.docId, dropped.changeId!, 'reject');
        assert.equal(rejected.result.status, 'applied', rejected.result.reason);
      }

      await c.hub.saveWorkingCopy(c.docId);
      const workingBytes = fs.readFileSync(c.workingPath);
      await assertNoNewFindings(`${fixture} working copy`, originalFindings, workingBytes);
      const foreignWorking = await foreignContent(workingBytes, ['Asystent', NAME]);
      assert.deepEqual(foreignWorking.revisions, foreignBefore.revisions, '(h) the foreign tracked changes of the original are in the working copy, unchanged');
      assert.deepEqual(foreignWorking.comments, foreignBefore.comments, '(h) the foreign comments of the original are in the working copy, unchanged');

      // reopen the working copy as after a restart of the hub
      const restarted = await reopenCase(c);
      const afterRestart = await snapshotOf(restarted);
      // folio lists a new paragraph as two entries (the paragraph and its paragraph mark), so the pending change is found by its text
      const pending = afterRestart.trackedChanges.filter((change) => change.author === 'Asystent');
      assert.equal(pending.some((change) => change.newText.includes('do pozostawienia')), editable, 'the paragraph left pending is still pending after the restart');
      assert.equal(pending.some((change) => change.newText.includes('do odrzucenia')), false, 'the rejected paragraph is gone');
      assert.equal(afterRestart.comments.filter((comment) => comment.author === 'Asystent').length, editable ? 1 : 0, 'the assistant comment is still there after the restart');

      const outputs: Array<{ label: string; file: string }> = [];
      const keep = (label: string, file: string): string => {
        const copy = path.join(c.dir, `kopia-${label}.docx`);
        fs.copyFileSync(file, copy);
        outputs.push({ label, file: copy });
        return copy;
      };

      // export klient (the redline): assistant comment excluded by default, then included (the path that writes comment identities)
      const snapshot = await snapshotOf(c);
      const redline = await c.hub.exportForClient(c.docId, 'redline', NAME, exportOptions(snapshot) as never);
      const klient = keep('klient', redline.outputPath);
      const redlineWithComment = await c.hub.exportForClient(c.docId, 'redline', NAME, { ...exportOptions(snapshot), assistantComments: 'include' } as never);
      const klientComment = keep('klient-z-komentarzem', redlineWithComment.outputPath);

      for (const [label, file, withComment] of [['klient', klient, false], ['klient-z-komentarzem', klientComment, true]] as const) {
        const bytes = fs.readFileSync(file);
        await assertNoNewFindings(`${fixture} ${label}`, originalFindings, bytes);
        const texts = await zipTexts(bytes);
        assert.equal(traceCount(texts), 0, `(g) ${label}: no folio trace`);
        assert.deepEqual(await assistantTraces(bytes), [], `(g) ${label}: no "Asystent" in any part`);
        const foreign = await foreignContent(bytes, ['Asystent', NAME]);
        assert.deepEqual(foreign.revisions, foreignBefore.revisions, `(h) ${label}: the foreign tracked changes (kind, author, date, text) are unchanged`);
        assert.deepEqual(foreign.comments, foreignBefore.comments, `(h) ${label}: the foreign comments (author, date, body, the text the range covers) are unchanged`);
        const reopened = await openCase(engine, `${fixture}-${label}`, LAWYER, Buffer.from(bytes));
        try {
          const shown = await snapshotOf(reopened);
          assert.equal(shown.trackedChanges.some((change) => change.author === 'Asystent'), false, `${label}: reopened, no change of the assistant`);
          if (editable) assert.ok(shown.trackedChanges.some((change) => change.author === NAME), `${label}: the pending change of the assistant went out under the lawyer's name`);
          assert.equal(shown.comments.some((comment) => comment.author === 'Asystent'), false, `${label}: reopened, no comment of the assistant`);
          if (withComment && editable) assert.ok(shown.comments.some((comment) => comment.author === NAME), `${label}: the comment went out under the lawyer's name`);
          else if (!withComment) assert.equal(shown.comments.length, foreignBefore.comments.length, `${label}: without the assistant comment only the foreign comments are left`);
        } finally {
          reopened.cleanup();
        }
      }

      // export final (clean): refused by design where foreign changes cannot be decided, otherwise zero changes and zero comments
      const cleanBlockers = (await snapshotOf(c)).cleanExportBlockers;
      if (FOREIGN_BLOCKS_CLEAN[fixture]) {
        assert.ok(cleanBlockers.length > 0, 'the list of blockers says before the click that the clean export is blocked');
        assert.match(cleanBlockers.join(' '), FOREIGN_BLOCKS_CLEAN[fixture]);
        await assert.rejects(() => c.hub.exportForClient(c.docId, 'clean', NAME, { ...exportOptions(snapshot), ...confirmationOf(snapshot as never) } as never), FOREIGN_BLOCKS_CLEAN[fixture]);
      } else {
        assert.deepEqual(cleanBlockers, [], 'nothing blocks the clean export');
        const clean = await c.hub.exportForClient(c.docId, 'clean', NAME, { ...exportOptions(snapshot), ...confirmationOf(snapshot as never) } as never);
        const final = keep('final', clean.outputPath);
        const bytes = fs.readFileSync(final);
        await assertNoNewFindings(`${fixture} final`, originalFindings, bytes);
        const texts = await zipTexts(bytes);
        assert.equal(traceCount(texts), 0, '(g) final: no folio trace');
        assert.deepEqual(await assistantTraces(bytes), [], `(g) final: no "Asystent" in any part`);
        const left = await foreignContent(bytes, []);
        assert.deepEqual(left.revisions, [], '(g) final: no tracked change is left');
        assert.deepEqual(left.comments, [], '(g) final: no comment is left');
        const reopened = await openCase(engine, `${fixture}-final`, LAWYER, Buffer.from(bytes));
        try {
          const shown = await snapshotOf(reopened);
          assert.deepEqual([shown.trackedChanges.length, shown.comments.length], [0, 0], 'final reopened: zero changes, zero comments');
          if (editable) assert.ok(shown.anchors.some((anchor) => anchor.visibleText.includes('Nowy ustęp do pozostawienia')), 'final: the pending paragraph was accepted by the clean export');
          if (edited) assert.ok(shown.anchors.some((anchor) => anchor.visibleText.includes(`${edited.word} zmieniony`)), 'final: the accepted replacement is in the text');
          assert.equal(shown.anchors.some((anchor) => anchor.visibleText.includes('Nowy ustęp do odrzucenia')), false, 'final: the rejected paragraph is not in the text');
        } finally {
          reopened.cleanup();
        }
      }

      if (!editable) {
        for (const output of outputs) {
          const zip = await JSZip.loadAsync(fs.readFileSync(output.file));
          assert.match(await zip.file('word/document.xml')!.async('string'), /Datum plane/, `${output.label}: the text of the text box is still in the file`);
        }
      }

      // (f) LibreOffice converts every output
      // (the plain klient file differs from klient-z-komentarzem only by the comment parts; one conversion each of the two richer outputs keeps the run short)
      if (LO_AVAILABLE) for (const output of outputs.filter((candidate) => candidate.label !== 'klient')) assertLibreOfficeConverts(`${fixture} ${output.label}`, output.file);
    });
  }
}

for (const engine of ENGINES) {
  test(`[${engine}] R7a known limit: the text in a text box is not an anchor, so it cannot be edited or commented${engine === 'folio' ? ', and a paragraph cannot be inserted after the paragraph that holds the box' : ''}`, async (t) => {
    const c = await openCase(engine, 'pole-tekstowe-mammoth', LAWYER, bytesOf('pole-tekstowe-mammoth'));
    t.after(c.cleanup);
    const { anchors } = await snapshotOf(c);
    assert.deepEqual(anchors.map((anchor) => anchor.visibleText), [''], 'one paragraph, no visible text: the text of the box is not shown');
    if (engine === 'folio') {
      const answer = await call(c, 'propose_insert_paragraph', { afterAnchorId: anchors[0].anchorId, text: 'Nowy ustęp.', reason: 'Próba.' });
      assert.equal(answer.status, 'rejected');
      assert.match(answer.reason ?? '', /nie powiązano z akapitem silnika folio/);
    }
  });
}

test('R7a (f) LibreOffice check ran or was skipped with a stated reason', { skip: LO_SKIP }, () => {
  assert.equal(LO_AVAILABLE, true);
});
