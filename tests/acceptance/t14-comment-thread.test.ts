/**
 * T-14 (KOM-02, KOM-03, audit A9): an existing comment thread (recenzja-lo, FX-2: comment of "Recenzent Testowy"
 * with a reply of Jan Kowalski in commentsExtended) is read as one thread, and propose_comment with
 * replyToCommentId writes a native Word reply: its own w:comment, a commentsExtended entry with
 * w15:paraIdParent pointing to the parent's paragraph, no `[reply:` marker, in the working copy and in .klient.docx.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ENGINES, call, inspect, loadParts, openCase, partText } from './helpers';

const PARENT = 'Czy 10% to właściwa wysokość kary?';
const JAN_REPLY = 'Odpowiedź: tak, uzgodniono z Zamawiającym.';

interface Thread { id: string; author: string; body: string; replies: Array<{ id: string; author: string; body: string }> }

function commentParaId(commentsXml: string, body: string): string | undefined {
  const comment = (commentsXml.match(/<w:comment\b[\s\S]*?<\/w:comment>/g) ?? []).find((c) => c.includes(body));
  return comment ? /w14:paraId="([^"]+)"/.exec(comment)?.[1] : undefined;
}

function assertNativeReply(parts: Map<string, Uint8Array>, body: string): void {
  const comments = partText(parts, 'word/comments.xml');
  assert.equal(comments.includes('[reply:'), false, 'no [reply: marker in comments.xml');
  assert.equal(partText(parts, 'word/document.xml').includes('[reply:'), false, 'no [reply: marker in document.xml');
  const replyPara = commentParaId(comments, body);
  const parentPara = commentParaId(comments, PARENT);
  assert.ok(replyPara && parentPara, 'both comments have a paragraph id');
  const extended = partText(parts, 'word/commentsExtended.xml');
  const entry = new RegExp(`<w15:commentEx\\b[^>]*w15:paraId="${replyPara}"[^>]*>`).exec(extended)?.[0] ?? '';
  assert.match(entry, new RegExp(`w15:paraIdParent="${parentPara}"`), 'the reply points to its parent in commentsExtended');
}

for (const engine of ENGINES) {
  test(`[${engine}] T-14 a Word thread is read as a thread and a reply to it is a native Word reply`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const threads = (await inspect(c)).comments as unknown as Thread[];
    const parent = threads.find((thread) => thread.body.includes(PARENT));
    assert.ok(parent, 'the parent comment is a thread');
    assert.deepEqual(parent.replies.map((reply) => [reply.author, reply.body]), [['Jan Kowalski', JAN_REPLY]], 'the existing reply is under its parent');
    assert.equal(threads.some((thread) => thread.body.includes(JAN_REPLY)), false, 'the reply is not a thread of its own');

    const body = 'Proponuję 5% zgodnie z praktyką rynkową.';
    const answer = await call(c, 'propose_comment', { anchorId: 'p_001', quote: 'x', body, replyToCommentId: parent.id });
    assert.equal(answer.status, 'applied', answer.reason);

    const after = ((await inspect(c)).comments as unknown as Thread[]).find((thread) => thread.id === parent.id)!;
    assert.deepEqual(after.replies.map((reply) => reply.body), [JAN_REPLY, body]);
    assertNativeReply(await loadParts(fs.readFileSync(c.workingPath)), body);

    // R4 (KOM-05): the comments of the assistant are internal by default; the reply goes out only on the lawyer's choice.
    const exported = await c.hub.exportForClient(c.docId, 'redline', 'mec. Anna Nowak', { assistantComments: 'include' });
    assertNativeReply(await loadParts(fs.readFileSync(exported.outputPath)), body);
  });
}
