/**
 * R4g D6, D9, B5: komentarze w eksporcie ze zmianami.
 *  - D6: prawnik wybiera, ktore komentarze Asystenta jadą do drugiej strony (domyslnie zaden); reszta jest usuwana
 *    istniejaca sciezka (czesci, relacje, znaczniki) i sprawdzana koncowa kontrola.
 *  - D9: watek komentarzy Asystenta (komentarz i wszystkie odpowiedzi) mozna usunac w edytorze po potwierdzeniu; na ekranie
 *    eksportu watek jest wlaczony albo wylaczony tylko w calosci, takze gdy odpowiedział inny autor (dawna odmowa znika).
 *  - B5: prawnik oznacza wlasny komentarz jako wewnetrzny; znacznik jest w metadanych sesji, nie w docx, i trzyma sie po restarcie.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ENGINES, LAWYER, call, inspect, loadParts, openCase, partText, reopenCase, workingParts, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
const commentCount = (xml: string): number => (xml.match(/<w:comment\b/g) ?? []).length;

interface Thread { id: string; stableId?: string; fingerprint?: string; author: string; body: string; internal?: boolean; replies: Array<{ id: string; author: string; body: string }> }
const threadsOf = async (c: Case): Promise<Thread[]> => (await inspect(c)).comments as unknown as Thread[];

async function addComments(c: Case, bodies: string[]): Promise<string[]> {
  const { anchors } = await inspect(c);
  const ids: string[] = [];
  for (const [index, body] of bodies.entries()) {
    const anchor = anchors[index];
    const answer = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body, category: 'risk' });
    assert.equal(answer.status, 'applied', answer.reason);
    ids.push(answer.commentId!);
  }
  return ids;
}

async function lawyerComment(c: Case, anchorIndex: number, body: string): Promise<void> {
  const { anchors } = await inspect(c);
  const anchor = anchors[anchorIndex];
  await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body, category: 'risk' });
}

async function lawyerReply(c: Case, parentId: string, body: string): Promise<void> {
  const answer = await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: 'p_001', quote: 'x', body, replyToCommentId: parentId }) as { status: string; reason?: string };
  assert.equal(answer.status, 'applied', answer.reason);
}

for (const engine of ENGINES) {
  test(`[${engine}] R4g D6 the lawyer picks which assistant comments go out; the rest are removed and none is sent by default`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await addComments(c, ['Strategia: ustąpić przy 15% (pierwszy).', 'Strategia: drugi komentarz wewnętrzny.']);
    const threads = await threadsOf(c);
    const [first, second] = threads.filter((thread) => thread.author === 'Asystent');
    assert.ok(first && second, 'two assistant threads');

    const none = await c.hub.exportForClient(c.docId, 'redline', NAME);
    assert.equal(commentCount(partText(await loadParts(fs.readFileSync(none.outputPath)), 'word/comments.xml')), 0, 'default: none included');

    const picked = await c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: [first.stableId!], includeAssistantCommentFingerprints: { [first.stableId!]: first.fingerprint! } } as never);
    const parts = await loadParts(fs.readFileSync(picked.outputPath));
    const comments = partText(parts, 'word/comments.xml');
    assert.equal(commentCount(comments), 1, 'one comment is in the file');
    assert.ok(comments.includes(first.body), 'the chosen comment is there');
    assert.equal(comments.includes(second.body), false, 'the other one is not');
    assert.equal((partText(parts, 'word/document.xml').match(/<w:commentReference\b/g) ?? []).length, 1);
    assert.equal(picked.assistantCommentsIncluded, 1);
    assert.equal(picked.assistantCommentsExcluded, 1);
    assert.doesNotMatch(comments, /w:author="Asystent"/, 'the chosen comment goes under the lawyer\'s name');

    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: ['c_9999'], includeAssistantCommentFingerprints: { c_9999: 'x' } } as never), /Nie ma komentarza Asystenta o identyfikatorze c_9999/);
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include', includeAssistantCommentIds: [first.id] } as never), /albo.*assistantComments.*albo.*includeAssistantCommentIds/);
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: 'c_1' } as never), /listą identyfikatorów/);
  });

  test(`[${engine}] R4g D9 a thread of the assistant with a reply of another author is left out as a whole and no longer refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const [rootId] = await addComments(c, ['Strategia: wątek z odpowiedzią.', 'Strategia: osobny wątek.']);
    await lawyerReply(c, rootId, 'Odpowiedź prawnika w wątku Asystenta.');
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const comments = partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/comments.xml');
    assert.equal(commentCount(comments), 0, 'the whole thread and the other comment are out');
    assert.equal(comments.includes('Odpowiedź prawnika'), false, 'a reply is not left without its comment');
    const rootThread = (await threadsOf(c)).find((thread) => thread.id === rootId)!;
    const kept = await c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: [rootThread.stableId!], includeAssistantCommentFingerprints: { [rootThread.stableId!]: rootThread.fingerprint! } } as never);
    const keptComments = partText(await loadParts(fs.readFileSync(kept.outputPath)), 'word/comments.xml');
    assert.equal(commentCount(keptComments), 2, 'included as a whole: the comment and its reply');
    assert.ok(keptComments.includes('Odpowiedź prawnika'));
  });

  test(`[${engine}] R4g D9 deleting a whole assistant thread in the editor needs the confirmation and writes a session log entry`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const [rootId] = await addComments(c, ['Strategia: do usunięcia.', 'Strategia: zostaje.']);
    await lawyerReply(c, rootId, 'Odpowiedź prawnika do usunięcia razem z wątkiem.');
    await assert.rejects(() => c.hub.deleteAssistantCommentThread(c.docId, rootId, false), /Usunięcie wątku komentarzy Asystenta: liczba komentarzy: 2, w tym odpowiedzi innych autorów: 1\. Potwierdź usunięcie\./);
    assert.equal(commentCount(partText(await workingParts(c), 'word/comments.xml')), 3, 'a refusal changes nothing');

    const before = (await inspect(c)).docRevision;
    await c.hub.deleteAssistantCommentThread(c.docId, rootId, true);
    const working = await workingParts(c);
    const comments = partText(working, 'word/comments.xml');
    assert.equal(commentCount(comments), 1, 'the thread is gone from the working copy, the other comment stays');
    assert.ok(comments.includes('Strategia: zostaje.'));
    assert.equal(comments.includes('do usunięcia'), false);
    assert.equal((partText(working, 'word/document.xml').match(/<w:commentReference\b/g) ?? []).length, 1);
    const after = await inspect(c);
    assert.ok(after.docRevision > before);
    assert.deepEqual((await threadsOf(c)).map((thread) => thread.body), ['Strategia: zostaje.'], 'the other thread is the only one left (its id may change when the package is read again)');
    const entry = c.hub.getSessionLogs(c.docId).find((log) => /Usunięto wątek komentarzy Asystenta/.test(log.summary));
    assert.ok(entry, 'a session log entry');
    assert.match(entry.summary, /liczba komentarzy: 2, w tym odpowiedzi innych autorów: 1/);
    await assert.rejects(() => c.hub.deleteAssistantCommentThread(c.docId, 'c_9999', true), /Nie ma komentarza Asystenta o identyfikatorze c_9999/);
  });

  test(`[${engine}] R4g B5 a comment of the lawyer marked internal stays out of the client export; the marker is in the session file, not in the docx`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await lawyerComment(c, 0, 'Prywatna notatka prawnika.');
    await lawyerComment(c, 1, 'Uwaga do przekazania drugiej stronie.');
    await addComments(c, ['Komentarz Asystenta.']);
    const threads = await threadsOf(c);
    const mine = threads.find((thread) => thread.body.includes('Prywatna'))!;
    const shared = threads.find((thread) => thread.body.includes('przekazania'))!;
    const assistant = threads.find((thread) => thread.author === 'Asystent')!;
    const workingBefore = partText(await workingParts(c), 'word/comments.xml');

    await assert.rejects(() => c.hub.setCommentInternal(c.docId, assistant.id, true), /Tylko własne komentarze prawnika/);
    await assert.rejects(() => c.hub.setCommentInternal(c.docId, 'c_9999', true), /Nie ma komentarza o identyfikatorze c_9999/);
    await c.hub.setCommentInternal(c.docId, mine.id, true);
    assert.equal((await threadsOf(c)).find((thread) => thread.id === mine.id)?.internal, true);
    assert.equal((await threadsOf(c)).find((thread) => thread.id === shared.id)?.internal, undefined);
    assert.equal(partText(await workingParts(c), 'word/comments.xml'), workingBefore, 'the docx is not touched by the marker');

    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
    const comments = partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/comments.xml');
    assert.equal(comments.includes('Prywatna notatka'), false, 'the internal comment is out');
    assert.ok(comments.includes('Uwaga do przekazania'), 'the other comment of the lawyer stays');
    assert.ok(comments.includes('Komentarz Asystenta'), 'the assistant comment the lawyer included stays');

    const sidecar = JSON.parse(fs.readFileSync(`${c.dir}/umowa-lo.asystent.session.json`, 'utf8')) as { internalComments?: Array<{ commentId: string }> };
    assert.equal((sidecar.internalComments ?? []).length, 1);
    assert.match(sidecar.internalComments![0].commentId, /^cm_[0-9a-f]+$/, 'keyed by the identity of the comment, not by its package number');

    const again = await reopenCase(c);
    assert.equal((await threadsOf(again)).find((thread) => thread.body.includes('Prywatna'))?.internal, true, 'the marker survives a restart');
    await c.hub.setCommentInternal(c.docId, mine.id, false);
    const open = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
    assert.ok(partText(await loadParts(fs.readFileSync(open.outputPath)), 'word/comments.xml').includes('Prywatna notatka'), 'unmarked: it goes out again');
    void LAWYER;
  });
}
