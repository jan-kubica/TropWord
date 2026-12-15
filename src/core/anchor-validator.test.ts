import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {
  validateInsertParagraph,
  validateProposeComment,
  validateProposeEdit,
} from './anchor-validator';
import { formatVerificationDisplay } from './legal-audit';
import { buildSampleItContractModel } from './sample-contracts';
import { LexDocxHubService } from '../hub/hub-service';

/** The live path: the hub opens the sample contract in folio, so edits go through the same validators and the engine. */
async function withSampleHub(run: (hub: LexDocxHubService, docId: string) => Promise<void>): Promise<void> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-anchor-validator-'));
  try {
    const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski');
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    await run(hub, opened.docId);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

test('validates and applies tracked edit inside a table cell anchor', async () => {
  const model = buildSampleItContractModel();
  const validation = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'tbl_0.r_1.c_3.p_0',
    oldText: '65 000 zł',
    newText: '60 000 zł',
    reason: 'Obniżenie zaliczki Etapu I',
  });
  assert.equal(validation.ok, true);

  await withSampleHub(async (hub, docId) => {
    const result = await hub.executeMcpTool('propose_edit', {
      docId, anchorId: 'tbl_0.r_1.c_3.p_0', oldText: '65 000 zł', newText: '60 000 zł', reason: 'Obniżenie zaliczki Etapu I',
    }) as { status: string };
    assert.equal(result.status, 'applied');

    const snap = await hub.executeMcpTool('inspect_document', { docId }) as {
      anchors: Array<{ anchorId: string; visibleText: string; hasTrackedChanges: boolean }>;
    };
    const cell = snap.anchors.find((a) => a.anchorId === 'tbl_0.r_1.c_3.p_0');
    assert.ok(cell);
    assert.ok(cell.visibleText.includes('60'));
    assert.equal(cell.hasTrackedChanges, true);
  });
});

test('rejects ambiguous oldText without occurrence or prefix/suffix, then accepts when disambiguated', () => {
  const model = buildSampleItContractModel();
  // p_002 contains "zwaną dalej" twice
  const ambiguous = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_002',
    oldText: 'zwaną dalej',
    newText: 'określaną dalej jako',
    reason: 'Test wielokrotnego dopasowania',
  });
  assert.equal(ambiguous.ok, false);
  if (!ambiguous.ok) {
    assert.match(ambiguous.reason, /niejednoznaczne dopasowanie \(znaleziono 2 wystąpienia\)/);
  }

  const byOccurrence = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_002',
    oldText: 'zwaną dalej',
    newText: 'określaną dalej jako',
    occurrence: 2,
    reason: 'Zmiana wyłącznie drugiego wystąpienia',
  });
  assert.equal(byOccurrence.ok, true);

  const bySuffix = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_002',
    oldText: 'zwaną dalej',
    newText: 'określaną dalej jako',
    suffix: ' „Wykonawcą”',
    reason: 'Rozróżnienie przez suffix',
  });
  assert.equal(bySuffix.ok, true);
});

test('supports full deletion with newText="" and blocks newline paragraph splitting', async () => {
  const model = buildSampleItContractModel();

  const newlineBlocked = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego.\n2. Nowy akapit nielegalny.',
    reason: 'Próba podziału akapitu',
  });
  assert.equal(newlineBlocked.ok, false);
  if (!newlineBlocked.ok) {
    assert.match(newlineBlocked.reason, /podział akapitu/);
  }

  const delValidation = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: ' Spory rozstrzyga sąd właściwy dla siedziby Zamawiającego.',
    newText: '',
    reason: 'Usunięcie jednostronnej właściwości sądu',
  });
  assert.equal(delValidation.ok, true);
  if (!delValidation.ok) return;

  await withSampleHub(async (hub, docId) => {
    const res = await hub.executeMcpTool('propose_edit', {
      docId, anchorId: 'p_014', oldText: ' Spory rozstrzyga sąd właściwy dla siedziby Zamawiającego.', newText: '',
      reason: 'Usunięcie jednostronnej właściwości sądu',
    }) as { status: string };
    assert.equal(res.status, 'applied');
  });
});

test('rejects stale AI anchor after the paragraph text has changed', async () => {
  const model = buildSampleItContractModel();
  const stale = {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'sąd właściwy dla siedziby Zamawiającego',
    newText: 'sąd właściwy według przepisów k.p.c.',
    reason: 'Spóźniona propozycja AI',
  };
  assert.equal(validateProposeEdit(model, stale).ok, true);

  await withSampleHub(async (hub, docId) => {
    // The first proposal replaces the text the second one still quotes (the assistant's own tracked change).
    const first = await hub.executeMcpTool('propose_edit', { ...stale, docId }) as { status: string };
    assert.equal(first.status, 'applied', JSON.stringify(first));
    const second = await hub.executeMcpTool('propose_edit', {
      ...stale, docId, newText: 'sąd właściwy dla pozwanego',
    }) as { status: string; reason?: string };
    assert.equal(second.status, 'rejected');
    assert.match(second.reason ?? '', /nie zastosowano:/);
  });
});

test('validates and inserts tracked paragraph and threaded comment reply', async () => {
  const model = buildSampleItContractModel();
  const insVal = validateInsertParagraph(model, {
    docId: model.docId,
    afterAnchorId: 'p_012',
    text: '3. Odpowiedzialność Stron z tytułu utraconych korzyści jest wyłączona na podstawie art. 361 § 2 k.c.',
    style: 'ListParagraph',
    reason: 'Wyłączenie lucrum cessans',
    legalBasis: ['art. 361 § 2 k.c.'],
  });
  assert.equal(insVal.ok, true);
  if (!insVal.ok) return;
  assert.equal(insVal.command.needsVerification, true);


  const replyVal = validateProposeComment(model, {
    docId: model.docId,
    anchorId: 'p_007',
    quote: '265 000 zł netto',
    body: 'Potwierdzono z działem zakupów — akceptujemy.',
    replyToCommentId: 'c_1',
  });
  assert.equal(replyVal.ok, true);
  if (!replyVal.ok) return;

  await withSampleHub(async (hub, docId) => {
    const insRes = await hub.executeMcpTool('propose_insert_paragraph', {
      docId,
      afterAnchorId: 'p_012',
      text: '3. Odpowiedzialność Stron z tytułu utraconych korzyści jest wyłączona na podstawie art. 361 § 2 k.c.',
      style: 'ListParagraph',
      reason: 'Wyłączenie lucrum cessans',
      legalBasis: ['art. 361 § 2 k.c.'],
    }) as { status: string; anchorId?: string };
    assert.equal(insRes.status, 'applied');
    assert.ok(insRes.anchorId);

    const thread = hub.getDocument(docId)!.comments[0];
    assert.ok(thread, 'the sample contract has a comment thread to reply to');
    const replyRes = await hub.executeMcpTool('propose_comment', {
      docId, anchorId: thread.anchorId, quote: thread.quote, body: 'Potwierdzono z działem zakupów — akceptujemy.',
      replyToCommentId: thread.id,
    }) as { status: string };
    assert.equal(replyRes.status, 'applied');
    assert.equal(hub.getDocument(docId)!.comments.find((c) => c.id === thread.id)!.replies.length, thread.replies.length + 1);
  });
});

test('hard-rejects edit overlapping another author open Track Change', () => {
  const model = buildSampleItContractModel();
  // p_007 contains an open Track Change by "mec. Anna Nowak (Strona przeciwna)" for "265 000 zł netto"
  const blocked = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_007',
    oldText: '265 000 zł netto',
    newText: '250 000 zł netto',
    reason: 'Próba nadpisania cudzej otwartej zmiany',
  });

  assert.equal(blocked.ok, false);
  if (!blocked.ok) {
    assert.match(blocked.reason, /kotwica wewnątrz zmiany innego autora/i);
    assert.match(blocked.reason, /mec\. Anna Nowak/);
  }
});

test('merges Trop CitationVerification objects and clears needsVerification only when all checks pass', () => {
  const model = buildSampleItContractModel();

  // Case 1: citation without checks stays flagged needsVerification=true
  const unchecked = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego (art. 471 k.c.).',
    reason: 'Doprecyzowanie podstawy',
    legalBasis: ['art. 471 k.c.'],
  });
  assert.equal(unchecked.ok, true);
  if (!unchecked.ok) return;
  assert.equal(unchecked.command.needsVerification, true);
  assert.equal(unchecked.command.verifications[0].checks.length, 0);
  assert.equal(unchecked.command.verifications[0].words, '');
  assert.equal(
    formatVerificationDisplay(unchecked.command.verifications[0]),
    'do sprawdzenia: nic nie sprawdzono'
  );

  // Case 2: citation with found + checked_found clears needsVerification=false automatically
  const verified = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego (art. 471 k.c.).',
    reason: 'Doprecyzowanie podstawy zweryfikowanej w ELI',
    legalBasis: ['art. 471 k.c.'],
    verifications: [
      {
        citation: { kind: 'act', text: 'art. 471 k.c.' },
        checks: [
          { check: 'register', registry: 'ELI', status: 'found' },
          { check: 'quotation', status: 'checked_found' },
        ],
        words: 'przepis potwierdzony w ELI; treść zgodna z aktem obowiązującym',
      },
    ],
  });
  assert.equal(verified.ok, true);
  if (!verified.ok) return;
  assert.equal(verified.command.needsVerification, false);
});

test('L6 a verified citation matches the same citation written with a non-breaking space', () => {
  const model = buildSampleItContractModel();
  const result = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego (art.\u00A0471 k.c.).',
    reason: 'Doprecyzowanie',
    legalBasis: ['art.\u00A0471 k.c.'],
    verifications: [{
      citation: { kind: 'act', text: 'art. 471 k.c.' },
      checks: [{ check: 'in_force', status: 'in_force' }],
      words: 'Sprawdzono.',
    }],
  });
  assert.equal(result.ok, true);
  if (!result.ok) return;
  assert.equal(result.command.verifications.length, 1);
  assert.equal(result.command.needsVerification, false);
});

