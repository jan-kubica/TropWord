/**
 * R2b (finding 5): every refusal sentence of the folio engine, word for word, with the condition that triggers it.
 * Conditions that a real document cannot reach are produced by stubbing the engine (folio's reviewer or the
 * session's own range builder); the sentence must say only what the code checked.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, openCase } from '../../tests/acceptance/helpers';
import type { EngineSession } from './engine-session';
import type { ValidatedCommentCommand, ValidatedEditCommand } from './types';

type Stubbable = EngineSession & {
  reviewer: Record<string, unknown>;
  anchorBlocks: Map<string, string>;
  rangeHandle: (input: unknown) => unknown;
};

async function folio(t: { after: (fn: () => void) => void }, fixture = 'umowa-lo') {
  const c = await openCase('folio', fixture);
  t.after(c.cleanup);
  const session = (c.hub as unknown as { sessions: Map<string, Stubbable> }).sessions.get(c.docId)!;
  return { c, session };
}

const editArgs = { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' };

function editCommand(anchorId: string, oldText: string, matchStart: number): ValidatedEditCommand {
  return {
    docId: 'x', anchorId, oldText, newText: 'X', matchStart, matchEnd: matchStart + oldText.length, reason: 'Test.',
    legalBasis: [], author: 'Asystent', needsVerification: false, detectedCitations: [], verifications: [],
  };
}

test('R2b sentence: an anchor that is not paired with a folio paragraph (edit, insertion, comment)', async (t) => {
  const { c, session } = await folio(t);
  session.anchorBlocks.delete('p_003');
  const sentence = 'nie zastosowano: kotwicy p_003 nie powiązano z akapitem silnika folio (sprawdzono w14:paraId akapitu kotwicy w word/document.xml wśród akapitów folio); dokument się nie zmienił.';
  assert.equal((await call(c, 'propose_edit', editArgs)).reason, sentence);
  assert.equal((await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_003', text: 'Nowy.', reason: 'Test.' })).reason, sentence);
  assert.equal((await call(c, 'propose_comment', { anchorId: 'p_003', quote: 'Wykonawca', body: 'Uwaga.' })).reason, sentence);
});

test('R2b sentence: folio builds no text range (edit and comment)', async (t) => {
  const { c, session } = await folio(t);
  session.rangeHandle = () => null;
  const sentence = 'nie zastosowano: silnik folio nie zbudował zakresu tekstu dla tej operacji (createFolioAITextRangeHandle nie zwrócił zakresu); dokument się nie zmienił.';
  assert.equal((await call(c, 'propose_edit', editArgs)).reason, sentence);
  assert.equal((await call(c, 'propose_comment', { anchorId: 'p_003', quote: 'Wykonawca', body: 'Uwaga.' })).reason, sentence);
});

test('R2b sentence: folio refuses to write the package, also with a full repack', async (t) => {
  const { c, session } = await folio(t);
  session.reviewer.save = async () => ({ type: 'repackRefused', reason: 'selectiveDeclined' });
  assert.equal(
    (await call(c, 'propose_edit', editArgs)).reason,
    'nie zastosowano: silnik folio odmówił zapisu pakietu (także z pełnym przepakowaniem); kopia robocza się nie zmieniła.',
  );
});

test('R2b sentence: folio skips an operation with a code; a cross-author range is named', async (t) => {
  const { c, session } = await folio(t, 'recenzja-lo');
  const real = session.reviewer.applyDocumentOperations as (...args: unknown[]) => unknown;
  session.reviewer.applyDocumentOperations = () => ({ applied: [], skipped: [{ reason: 'blockTextHashMismatch' }] });
  assert.equal(
    (await call(c, 'propose_edit', editArgs)).reason,
    'nie zastosowano: silnik folio odmówił operacji (kod: blockTextHashMismatch); dokument się nie zmienił.',
  );
  session.reviewer.applyDocumentOperations = real;
  // Bypassing the hub validator (which refuses first): the engine's own refuse-cross-author check.
  const anchor = session.projection.blocks.flatMap((b) => (b.kind === 'paragraph' ? [b] : []))
    .find((p) => p.segments.some((s) => s.type === 'ins' && s.author === 'Jan Kowalski'))!;
  const text = anchor.segments.filter((s) => s.type !== 'del').map((s) => s.text).join('');
  const at = text.indexOf('łącznie');
  const result = await session.proposeEdit(editCommand(anchor.anchorId, text.slice(at - 2, at + 3), at - 2));
  assert.equal(result.reason, 'nie zastosowano: zakres przecina zmianę innego autora albo leży wewnątrz niej (sprawdził silnik folio, opcja refuse-cross-author); dokument się nie zmienił.');
});

test('R2b sentence: a reply to a thread that folio does not know, and a reply folio does not add', async (t) => {
  const { session } = await folio(t, 'recenzja-lo');
  const reply = (replyToCommentId: string): ValidatedCommentCommand => ({
    docId: 'x', anchorId: 'p_002', quote: '', body: 'Odpowiedź.', replyToCommentId, category: 'question',
    legalBasis: [], author: 'Asystent', needsVerification: false, detectedCitations: [], verifications: [],
  });
  assert.equal((await session.proposeComment(reply('c_999'))).reason, 'nie zastosowano: w dokumencie nie ma wątku c_999 (sprawdzono komentarze silnika folio).');
  session.reviewer.replyTo = () => null;
  assert.equal(
    (await session.proposeComment(reply('c_0'))).reason,
    'nie zastosowano: silnik folio nie dodał odpowiedzi w wątku c_0 (replyTo nie zwrócił odpowiedzi); dokument się nie zmienił.',
  );
});

test('R2b sentence: a change folio does not list, and a decision folio does not carry out', async (t) => {
  const { c, session } = await folio(t, 'recenzja-lo');
  assert.equal(
    (await session.acceptChange('chg_9999', 'r.pr. Jan Kowalski')).reason,
    'nie zastosowano: zmiany chg_9999 nie ma na liście zmian, które silnik folio rozstrzyga pojedynczo (sprawdzono w:id 9999 w getChanges()); decyzji nie zapisano.',
  );
  const edit = await call(c, 'propose_edit', editArgs);
  assert.equal(edit.status, 'applied', edit.reason);
  session.reviewer.rejectChange = () => false;
  const { result } = await c.hub.resolveChange(c.docId, edit.changeId!, 'reject');
  assert.match(result.reason ?? '', new RegExp(`^nie zastosowano: silnik folio nie odrzucił zmiany ${edit.changeId} \\(w:id \\d+ nadal jest na liście getChanges\\(\\)\\); decyzji nie zapisano\\.`));
});

test('R2c/R2d sentence: insertion after a table not followed by a body paragraph', async (t) => {
  const { session } = await folio(t);
  // In the session's word/document.xml the element right after the table is a bookmark, not a paragraph.
  const held = session as unknown as { documentXml: string };
  held.documentXml = held.documentXml.replace('</w:tbl>', '</w:tbl><w:bookmarkStart w:id="99" w:name="po_tabeli"/>');
  const result = await session.proposeInsertParagraph({
    docId: 'x', afterAnchorId: 'tbl_0', text: 'Nowy.', style: 'Normal', reason: 'Test.',
    legalBasis: [], author: 'Asystent', needsVerification: false, detectedCitations: [], verifications: [],
  });
  assert.equal(result.reason, 'nie zastosowano: bezpośrednio po tabeli tbl_0 nie stoi zwykły akapit treści głównej (sprawdzono element po tabeli w word/document.xml), a silnik folio wstawia nowy akapit tylko przed albo po akapicie; dokument się nie zmienił.');
});

test('R5b-1: typography is available on folio', async (t) => {
  const { c } = await folio(t);
  const typography = await call(c, 'apply_typography', { scope: 'new_changes_only' });
  assert.equal(typography.status, 'applied', JSON.stringify(typography));
});
