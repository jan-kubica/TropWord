import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { readZipPackage } from './zip-cache';
import { withParaIds } from './para-ids';
import { withCommentParaIds } from './comment-para-ids';
import { stripFolioMarkupFromZip } from './export-layer';
import { parseDocxBuffer } from './docx-model';
import { storyPartsByDocument } from './ooxml-structure';
import { equalBytes } from './bytes';

const FIXTURES_DIR = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor');

test('zip-cache: caches per-bytes ReadOnlyZip and shares entries without colliding on sliced buffers', async () => {
  const raw = fs.readFileSync(path.join(FIXTURES_DIR, 'umowa-lo.docx'));
  const u8 = new Uint8Array(raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength));
  const pkg1 = await readZipPackage(u8);
  const pkg2 = await readZipPackage(u8);
  assert.equal(pkg1, pkg2, 'same Uint8Array returns cached package');
  const pkg3 = await readZipPackage(u8.buffer);
  assert.equal(pkg3, pkg1, 'full-buffer view shares cache entry with its ArrayBuffer');

  const doc1 = await pkg1.bytes('word/document.xml');
  const doc2 = await pkg1.bytes('word/document.xml');
  assert.ok(doc1 && doc1.byteLength > 0);
  assert.equal(doc1, doc2, 'entry bytes are cached per package');

  // Two distinct archives placed inside the same backing ArrayBuffer (simulating Node Buffer pool) must NOT collide.
  const other = fs.readFileSync(path.join(FIXTURES_DIR, 'recenzja-lo.docx'));
  const combined = new Uint8Array(u8.byteLength + other.byteLength);
  combined.set(u8, 0);
  combined.set(other, u8.byteLength);
  const sliceA = combined.subarray(0, u8.byteLength);
  const sliceB = combined.subarray(u8.byteLength);
  const pkgA = await readZipPackage(sliceA);
  const pkgB = await readZipPackage(sliceB);
  assert.notEqual(pkgA, pkgB, 'subarrays sharing one backing ArrayBuffer must never collide');
  const xmlA = await pkgA.xmlText('word/document.xml');
  const xmlB = await pkgB.xmlText('word/document.xml');
  assert.notEqual(xmlA, xmlB);
});

test('zip-cache: rejects corrupt ZIP without poisoning cache', async () => {
  const corrupt = new Uint8Array([0x00, 0x01, 0x02, 0x03]);
  await assert.rejects(() => readZipPackage(corrupt));
  await assert.rejects(() => readZipPackage(corrupt));
});

test('zip-cache: saved bytes on fixtures stay byte-identical and parseDocxBuffer matches JSZip', async () => {
  for (const name of ['umowa-lo.docx', 'recenzja-lo.docx']) {
    const fixture = new Uint8Array(fs.readFileSync(path.join(FIXTURES_DIR, name)));

    // parseDocxBuffer via zip-cache matches raw JSZip XML parts.
    const model = await parseDocxBuffer(fixture, { fileName: name });
    const jszip = await JSZip.loadAsync(fixture);
    const jszipDoc = await jszip.file('word/document.xml')!.async('string');
    assert.equal(storyPartsByDocument.get(model)?.get('word/document.xml')?.xml, jszipDoc, `${name}: documentXml matches JSZip`);
    assert.ok(model.blocks.length > 0, `${name}: parsed blocks`);

    // withParaIds: deterministic byte-identical output across repeated calls, and idempotent on second pass.
    const withIds1 = await withParaIds(fixture);
    const withIds2 = await withParaIds(new Uint8Array(fixture));
    assert.equal(equalBytes(withIds1, withIds2), true, `${name}: withParaIds output bytes are deterministic`);
    const withIdsAgain = await withParaIds(withIds1);
    assert.equal(withIdsAgain, withIds1, `${name}: withParaIds returns identical reference when already present`);

    // withCommentParaIds: deterministic and idempotent.
    const withC1 = await withCommentParaIds(withIds1);
    const withC2 = await withCommentParaIds(new Uint8Array(withIds1));
    assert.equal(equalBytes(withC1, withC2), true, `${name}: withCommentParaIds output bytes are deterministic`);
    const withCAgain = await withCommentParaIds(withC1);
    assert.equal(withCAgain, withC1, `${name}: withCommentParaIds returns identical reference when already present`);

    // stripFolioMarkupFromZip: returns original bytes untouched when no folio markup exists.
    const stripped = await stripFolioMarkupFromZip(withC1);
    assert.equal(stripped.removed, 0);
    assert.equal(stripped.buffer, withC1, `${name}: stripFolioMarkupFromZip no-op keeps exact bytes`);
  }
});
