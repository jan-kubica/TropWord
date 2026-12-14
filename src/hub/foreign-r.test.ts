import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { collectForeignElements, readForeignPackageParts } from '../core/foreign-invariant';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ' +
  'xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';

async function openPackage(t: TestContext, body: string, extras: Record<string, string> = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-foreign-r-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [part, xml] of Object.entries(extras)) zip.file(part, xml);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), bytes);
  const hub = new LexDocxHubService(dir, lawyer);
  return { dir, hub, opened: await hub.openDocument('Umowa.docx'), bytes };
}

const commentBody = '<w:p><w:r><w:t>Postanowienie</w:t></w:r></w:p>';

test('R1 the snapshot and foreign guard agree on the author of an extension comment', async (t) => {
  const comments = `<w:comments ${ns}><w:comment w:id="1" w15:author="${anna}"><w:p><w:r><w:t>Uwaga Anny</w:t></w:r></w:p></w:comment></w:comments>`;
  const { bytes, opened } = await openPackage(t, commentBody, { 'word/comments.xml': comments });
  const guarded = collectForeignElements(await readForeignPackageParts(bytes), new Set(['Asystent', lawyer]));
  const comment = guarded.find((element) => element.name === 'w:comment' && element.revisionId === '1');
  assert.equal(comment?.author, anna);
  assert.equal(opened.snapshot.comments.find(({ id }) => id === 'c_1')?.author, comment.author);
});

test('R1 an assistant comment with an extension author attribute requires citation verification', async (t) => {
  const comments = `<w:comments ${ns}><w:comment w:id="1" w15:author="Asystent"><w:p><w:r><w:t>Zob. art. 471 k.c.</w:t></w:r></w:p></w:comment></w:comments>`;
  const { opened } = await openPackage(t, commentBody, { 'word/comments.xml': comments });
  const comment = opened.snapshot.comments.find(({ id }) => id === 'c_1');
  assert.ok(comment);
  assert.deepEqual([comment.author, comment.needsVerification], ['Asystent', true]);
});

async function readPart(file: string, part: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return zip.file(part)!.async('string');
}

test('R2 redline export replaces every matching author attribute on a revision', async (t) => {
  const body =
    '<w:p><w:ins w:id="10" w:author="Asystent" w15:author = \'Asystent\' w16cex:author="&#65;systent" w:date="2026-01-02T10:00:33Z">' +
    '<w:r><w:t>Wstawka</w:t></w:r></w:ins></w:p>';
  const { hub, opened } = await openPackage(t, body);
  const out = await hub.exportForClient(opened.docId, 'redline');
  const xml = await readPart(out.outputPath, 'word/document.xml');
  assert.match(xml, /w:author="r\.pr\. Jan Kowalski" w15:author\s*=\s*['"]r\.pr\. Jan Kowalski['"] w16cex:author="r\.pr\. Jan Kowalski"/);
  assert.doesNotMatch(xml, /Asystent|&#65;systent/);
});

const conflictingAuthors = /sprzeczne wartości w atrybutach autora/;
const conflictingChange =
  '<w:ins w:id="11" w:author="Asystent" w15:author="Anna Nowak"><w:r><w:t>Wstawka</w:t></w:r></w:ins>';

test('R2 both client exports report conflicting authorship before writing a file', async (t) => {
  const { dir, hub, opened } = await openPackage(t, `<w:p>${conflictingChange}</w:p>`);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'redline'), conflictingAuthors);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), conflictingAuthors);
  assert.equal(fs.existsSync(path.join(dir, 'Umowa.klient.docx')), false);
  assert.equal(fs.existsSync(path.join(dir, 'Umowa.final.docx')), false);
});

test('R2 clean export checks conflicting attributes before removing comments', async (t) => {
  const comments = `<w:comments ${ns}><w:comment w:id="1" w:author="${anna}" w15:author="Asystent"><w:p><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment></w:comments>`;
  const { dir, hub, opened } = await openPackage(t, commentBody, { 'word/comments.xml': comments });
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), conflictingAuthors);
  assert.equal(fs.existsSync(path.join(dir, 'Umowa.final.docx')), false);
});

const exportAuthor = 'r.pr. Łukasz Król';
const spaces = ['\u2002', '\u2003', '\u2007', '\u200A', '\u205F', '\u3000', '\u0085'];
const invisibleCharacters = ['\u200B', '\u200C', '\u200D', '\u2060', '\uFEFF'];
const authorVariants = [
  ...spaces.map((space) => [space, `r.pr.${space}Łukasz Król`] as const),
  ...invisibleCharacters.map((character) => [character, `r.pr. Łuk${character}asz Król`] as const),
  ['\u200B', 'r.pr. Łukasz Kro\u200B\u0301l'] as const,
];

for (const [character, author] of authorVariants) {
  const codePoint = character.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0');
  test(`R3 client export detects an author collision with U+${codePoint} in ${JSON.stringify(author.replace(character, '|'))}`, async (t) => {
    const foreign = `<w:ins w:id="14" w:author="${author}"><w:r><w:t>Cudza zmiana</w:t></w:r></w:ins>`;
    const assistant = '<w:ins w:id="15" w:author="Asystent"><w:r><w:t>Moja zmiana</w:t></w:r></w:ins>';
    const { bytes, dir, hub, opened } = await openPackage(t, `<w:p>${foreign}${assistant}</w:p>`);

    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', exportAuthor), /nazwiskiem innego autora/);
    assert.equal(fs.existsSync(path.join(dir, 'Umowa.klient.docx')), false);

    const otherAuthor = 'Ewa\u200BLis';
    const out = await hub.exportForClient(opened.docId, 'redline', otherAuthor);
    const xml = await readPart(out.outputPath, 'word/document.xml');
    assert.ok(xml.includes(foreign));
    assert.ok(xml.includes(`w:author="${otherAuthor}"`));
    assert.deepEqual(fs.readFileSync(opened.model.originalPath), bytes);
  });
}
