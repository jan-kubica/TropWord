/**
 * R5b-1: `apply_typography` on both engines. The old engine rewrites the text of the assistant's own insertions
 * (`new_changes_only`, a tracked change of the assistant stays one) and, in draft mode only, the plain text of the
 * whole document (`full_clean_no_track_changes`, no tracking). folio must give the same observable result: the same
 * text, the same list of changes (author, text, reason), and a decision on the proposal resolves all of it. Another
 * author's change is never touched. Synthetic data only.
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

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const FOREIGN = '<w:p><w:ins w:id="7" w:author="Jan Kowalski" w:date="2024-01-01T00:00:00Z"><w:r>' +
  '<w:t xml:space="preserve">Cudze "w domu" 10 zł - koniec</w:t></w:r></w:ins></w:p>';

async function synthetic(body: string) {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W}><w:body>${body}</w:body></w:document>`);
  return (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
}

async function open(t: TestContext, engine: EngineKind, body: string, mode: 'review' | 'draft' = 'review') {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5b-typo-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Typografia.docx'), await synthetic(body));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const doc = await hub.openDocument('Typografia.docx', mode);
  return { hub, docId: doc.docId };
}

const call = async (hub: LexDocxHubService, tool: string, args: Record<string, unknown>) =>
  await hub.executeMcpTool(tool, args) as { status: string; reason?: string; changeId?: string; updatedSegments?: number };
const inspect = async (hub: LexDocxHubService, docId: string) =>
  await hub.executeMcpTool('inspect_document', { docId }) as DocumentSnapshot;
const texts = (snapshot: DocumentSnapshot) => snapshot.anchors.map((anchor) => anchor.visibleText);

for (const engine of ENGINE_KINDS) {
  test(`[${engine}] R5b-1 new_changes_only rewrites the assistant's insertion, keeps it one change with its reason, never touches another author's`, async (t) => {
    const { hub, docId } = await open(t, engine, '<w:p><w:r><w:t>Stary tekst umowy.</w:t></w:r></w:p>' + FOREIGN);
    const proposed = await call(hub, 'propose_edit', {
      docId, anchorId: 'p_001', oldText: 'tekst', newText: 'tekst "nowy" w domu - 10 zł', reason: 'Powód syntetyczny',
    });
    assert.equal(proposed.status, 'applied', JSON.stringify(proposed));
    const typography = await call(hub, 'apply_typography', { docId, scope: 'new_changes_only' });
    assert.equal(typography.status, 'applied', JSON.stringify(typography));
    // Folio writes a proposal's new text as the agent sent it (ADR-003, T10), so here it has something left to rewrite.
    assert.equal(typography.updatedSegments, 1);
    const snapshot = await inspect(hub, docId);
    assert.deepEqual(texts(snapshot), ['Stary tekst „nowy” w\u00a0domu – 10\u00a0zł umowy.', 'Cudze "w domu" 10 zł - koniec']);
    const own = snapshot.trackedChanges.filter((change) => change.author === 'Asystent');
    assert.equal(own.length, 1, JSON.stringify(own));
    // The old engine records the whole word as replaced (`tekst` -> `tekst „nowy”...`), folio only the added words.
    assert.ok(own[0].newText.endsWith(' „nowy” w\u00a0domu – 10\u00a0zł'), own[0].newText);
    assert.equal(own[0].reason, 'Powód syntetyczny');
    const foreign = snapshot.trackedChanges.filter((change) => change.author === 'Jan Kowalski');
    assert.deepEqual(foreign.map((change) => change.newText), ['Cudze "w domu" 10 zł - koniec']);
    const { result } = await hub.resolveChange(docId, own[0].changeId, 'reject');
    assert.equal(result.status, 'applied', JSON.stringify(result));
    const after = await inspect(hub, docId);
    assert.deepEqual(texts(after), ['Stary tekst umowy.', 'Cudze "w domu" 10 zł - koniec']);
    assert.deepEqual(after.trackedChanges.map((change) => change.author), ['Jan Kowalski']);
  });

  test(`[${engine}] R5b-1 an insertion of the assistant already in the file is rewritten the same way on both engines`, async (t) => {
    const { hub, docId } = await open(t, engine, '<w:p><w:r><w:t xml:space="preserve">Umowa </w:t></w:r>' +
      '<w:ins w:id="3" w:author="Asystent" w:date="2024-02-01T00:00:00Z"><w:r><w:t xml:space="preserve">dopisek "x" w domu - 5 zł</w:t></w:r></w:ins>' +
      '<w:r><w:t xml:space="preserve"> koniec.</w:t></w:r></w:p>' + FOREIGN);
    const typography = await call(hub, 'apply_typography', { docId, scope: 'new_changes_only' });
    assert.equal(typography.status, 'applied', JSON.stringify(typography));
    assert.equal(typography.updatedSegments, 1);
    const snapshot = await inspect(hub, docId);
    assert.deepEqual(texts(snapshot), ['Umowa dopisek „x” w\u00a0domu – 5\u00a0zł koniec.', 'Cudze "w domu" 10 zł - koniec']);
    const own = snapshot.trackedChanges.filter((change) => change.author === 'Asystent');
    assert.deepEqual(own.map((change) => change.newText), ['dopisek „x” w\u00a0domu – 5\u00a0zł']);
    const { result } = await hub.resolveChange(docId, own[0].changeId, 'reject');
    assert.equal(result.status, 'applied', JSON.stringify(result));
    assert.deepEqual(texts(await inspect(hub, docId)), ['Umowa  koniec.', 'Cudze "w domu" 10 zł - koniec']);
  });

  test(`[${engine}] R5b-1 an insertion that is the whole paragraph (no plain neighbour) is rewritten too`, async (t) => {
    const { hub, docId } = await open(t, engine,
      '<w:p><w:ins w:id="3" w:author="Asystent" w:date="2024-02-01T00:00:00Z"><w:r><w:t xml:space="preserve">Kara "umowna" w kwocie 5 zł</w:t></w:r></w:ins></w:p>' + FOREIGN);
    const typography = await call(hub, 'apply_typography', { docId, scope: 'new_changes_only' });
    assert.equal(typography.status, 'applied', JSON.stringify(typography));
    const snapshot = await inspect(hub, docId);
    assert.deepEqual(texts(snapshot), ['Kara „umowna” w kwocie 5 zł', 'Cudze "w domu" 10 zł - koniec']);
    const own = snapshot.trackedChanges.filter((change) => change.author === 'Asystent');
    assert.equal(own.map((change) => change.newText).join(''), 'Kara „umowna” w kwocie 5 zł');
    for (const change of own) {
      if ((await inspect(hub, docId)).trackedChanges.some((listed) => listed.changeId === change.changeId)) {
        assert.equal((await hub.resolveChange(docId, change.changeId, 'reject')).result.status, 'applied');
      }
    }
    // The old engine leaves no empty paragraph behind, folio keeps it empty.
    assert.deepEqual(texts(await inspect(hub, docId)).filter(Boolean), ['Cudze "w domu" 10 zł - koniec']);
  });

  test(`[${engine}] R5b-1 an accepted typographic insertion is the text of the document`, async (t) => {
    const { hub, docId } = await open(t, engine, '<w:p><w:r><w:t>Cena wynosi kwotę.</w:t></w:r></w:p>');
    const proposed = await call(hub, 'propose_edit', {
      docId, anchorId: 'p_001', oldText: 'kwotę', newText: 'kwotę 100 zł - netto', reason: 'Kwota',
    });
    assert.equal(proposed.status, 'applied', JSON.stringify(proposed));
    assert.equal((await call(hub, 'apply_typography', { docId, scope: 'new_changes_only' })).status, 'applied');
    const own = (await inspect(hub, docId)).trackedChanges.filter((change) => change.author === 'Asystent');
    assert.equal(own.length, 1, JSON.stringify(own));
    const { result } = await hub.resolveChange(docId, own[0].changeId, 'accept');
    assert.equal(result.status, 'applied', JSON.stringify(result));
    const after = await inspect(hub, docId);
    assert.deepEqual(texts(after), ['Cena wynosi kwotę 100\u00a0zł – netto.']);
    assert.equal(after.trackedChanges.length, 0);
  });

  test(`[${engine}] R5b-1 full_clean_no_track_changes in draft mode rewrites the plain text without tracking`, async (t) => {
    const { hub, docId } = await open(t, engine,
      '<w:p><w:r><w:t xml:space="preserve">Strony "Umowy" w domu - zgodnie z § 5 płacą 10 PLN.</w:t></w:r></w:p>' +
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>"Cena 10</w:t></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>' +
      '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">  PLN"</w:t></w:r></w:p>', 'draft');
    const typography = await call(hub, 'apply_typography', { docId, scope: 'full_clean_no_track_changes' });
    assert.equal(typography.status, 'applied', JSON.stringify(typography));
    const snapshot = await inspect(hub, docId);
    assert.deepEqual(texts(snapshot), [
      'Strony „Umowy” w\u00a0domu – zgodnie z\u00a0§\u00a05 płacą 10\u00a0PLN.',
      '„Cena 10\u00a0PLN”',
    ]);
    assert.equal(snapshot.trackedChanges.length, 0);
  });

  test(`[${engine}] R5b-1 typography with nothing to change is applied with zero segments and changes nothing`, async (t) => {
    const { hub, docId } = await open(t, engine, '<w:p><w:r><w:t>Tekst bez zmian.</w:t></w:r></w:p>' + FOREIGN);
    const typography = await call(hub, 'apply_typography', { docId, scope: 'new_changes_only' });
    assert.equal(typography.status, 'applied', JSON.stringify(typography));
    assert.equal(typography.updatedSegments, 0);
    assert.deepEqual(texts(await inspect(hub, docId)), ['Tekst bez zmian.', 'Cudze "w domu" 10 zł - koniec']);
  });
}
