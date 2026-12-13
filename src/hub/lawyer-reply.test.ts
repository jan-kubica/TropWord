/**
 * A reply typed by the lawyer joins the other author's thread and is exported in .klient.docx
 * under the lawyer's name. The other author's comment is left as it was. Synthetic fixture only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { openCase } from '../../tests/acceptance/helpers';
import type { CommentThread } from '../core/types';

const LAWYER = 'r.pr. Jan Kowalski';
const REPLY = 'Odpowiedź syntetyczna: kara pozostaje bez zmian.';

test('lawyer reply is written into the other author thread in .klient.docx', async (t) => {
  const c = await openCase('folio', 'recenzja-lo', LAWYER);
  t.after(c.cleanup);
  const before = await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as { comments: CommentThread[] };
  const parent = before.comments.find((comment) => comment.author === 'Recenzent Testowy');
  assert.ok(parent, 'the fixture has a comment of another author');
  const foreignBody = parent.body;

  const result = await c.hub.applyLawyerProposal('propose_comment', {
    docId: c.docId,
    body: REPLY,
    replyToCommentId: parent.id,
  }) as { status: string; reason?: string };
  assert.equal(result.status, 'applied', result.reason);

  const after = await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as { comments: CommentThread[] };
  const thread = after.comments.find((comment) => comment.id === parent.id);
  assert.ok(thread);
  assert.equal(thread.author, 'Recenzent Testowy');
  assert.equal(thread.body, foreignBody);
  assert.ok(thread.replies.some((reply) => reply.author === LAWYER && reply.body === REPLY));

  const output = await c.hub.exportForClient(c.docId, 'redline');
  assert.match(output.outputFileName, /\.klient\.docx$/);
  const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
  const comments = await zip.file('word/comments.xml')!.async('string');
  const extended = await zip.file('word/commentsExtended.xml')!.async('string');
  assert.match(comments, /w:author="Recenzent Testowy"/);
  assert.match(comments, /Czy 10% to właściwa wysokość kary\?/);
  assert.match(comments, /w:author="r\.pr\. Jan Kowalski"/);
  assert.match(comments, /Odpowiedź syntetyczna: kara pozostaje bez zmian\./);
  assert.equal(comments.includes('[reply:'), false);

  const parentPara = /w:author="Recenzent Testowy"[\s\S]*?w14:paraId="([0-9A-Fa-f]+)"/.exec(comments)?.[1];
  const replyPara = /w:author="r\.pr\. Jan Kowalski"[\s\S]*?w14:paraId="([0-9A-Fa-f]+)"/.exec(comments)?.[1];
  assert.ok(parentPara && replyPara && parentPara !== replyPara, `parent ${parentPara} reply ${replyPara}`);
  assert.match(
    extended,
    new RegExp(`<w15:commentEx\\b(?=[^>]*w15:paraId="${replyPara}")(?=[^>]*w15:paraIdParent="${parentPara}")[^>]*>`),
  );
});
