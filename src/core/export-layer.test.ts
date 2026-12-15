import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import {
  clientExportBlockerListsFromBytes,
  exportBytesForClient,
  scanDocxZipForLeaks,
} from './export-layer';
import { countAssistantComments } from './assistant-comments';
import { assertCanonicalNamespaces } from './namespace-check';
import { exportDocxForClient, getClientExportBlockerLists, parseDocxBuffer, serializeModelToDocxBuffer } from './docx-model';
import { generateSampleDocxBytes } from './sample-contracts';

const fixturesDir = path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor');

async function inputs(): Promise<Array<{ name: string; bytes: Uint8Array }>> {
  const samples = await generateSampleDocxBytes();
  const files = ['umowa-lo', 'recenzja-lo', 'fx5-lo', 'a1-lo'].map((name) => ({
    name,
    bytes: new Uint8Array(fs.readFileSync(path.join(fixturesDir, `${name}.docx`))),
  }));
  return [...samples.map((sample) => ({ name: sample.fileName, bytes: new Uint8Array(sample.bytes) })), ...files];
}

async function entries(bytes: Uint8Array): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(bytes);
  const out = new Map<string, string>();
  for (const entry of Object.values(zip.files)) if (!entry.dir) out.set(entry.name, await entry.async('string'));
  return out;
}

test('R1-2 the lists of what blocks an export are the same when read from the bytes of the package', async () => {
  for (const { name, bytes } of await inputs()) {
    const model = await parseDocxBuffer(bytes, { docId: 'doc_r1', fileName: name });
    for (const lawyer of [undefined, 'r.pr. Jan Kowalski']) {
      assert.deepEqual(
        await clientExportBlockerListsFromBytes(bytes, lawyer),
        getClientExportBlockerLists(model, lawyer),
        `${name} (${lawyer ?? 'bez prawnika'})`,
      );
    }
  }
});

test('R1-2 exporting the serialised bytes gives the same file as exporting the model', async () => {
  for (const { name, bytes } of await inputs()) {
    const model = await parseDocxBuffer(bytes, { docId: 'doc_r1', fileName: name });
    const options = {
      lawyerAuthor: 'r.pr. Jan Kowalski',
      forbiddenLeakTokens: ['Asystent', 'claude-', 'gpt-4'],
      originalZipBytes: bytes,
      cleanRevisionAuthors: new Set(['Asystent', 'r.pr. Jan Kowalski']),
    };
    const serialized = await serializeModelToDocxBuffer(model, bytes);
    for (const mode of ['redline', 'clean'] as const) {
      const settle = async (run: () => Promise<{ buffer: Uint8Array }>) => {
        try {
          return { parts: await entries((await run()).buffer) };
        } catch (error) {
          return { error: (error as Error).message };
        }
      };
      const fromModel = await settle(() => exportDocxForClient(model, { ...options, mode, baseZipBytes: bytes }));
      const fromBytes = await settle(() => exportBytesForClient(serialized, { ...options, mode }));
      if ('error' in fromModel || 'error' in fromBytes) {
        assert.deepEqual(fromBytes, fromModel, `${name} ${mode}`);
        continue;
      }
      assert.deepEqual([...fromBytes.parts.keys()], [...fromModel.parts.keys()], `${name} ${mode}`);
      for (const [part, xml] of fromModel.parts) {
        // The export date is rounded to the minute and may differ if the minute turns between the runs.
        const strip = (text: string) => text.replace(/\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:00Z/g, 'DATE');
        assert.equal(strip(fromBytes.parts.get(part)!), strip(xml), `${name} ${mode} ${part}`);
      }
    }
  }
});

test('R1-2 the leak scan runs on bytes alone', async () => {
  const [{ bytes }] = await inputs();
  const audit = await scanDocxZipForLeaks(bytes, ['claude-'], bytes);
  assert.equal(audit.passed, true);
});

test('perf-1 leak scan: skips unchanged binary entries, still detects added tokens in modified binary entries, dedupes namespace check, and counts orphan comments accurately', async () => {
  const baseZip = new JSZip();
  baseZip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Treść</w:t></w:r><w:commentRangeEnd w:id="1"/></w:p></w:body></w:document>');
  baseZip.file('word/media/image1.bin', Buffer.from([0x89, 0x50, 0x4e, 0x47, ...Buffer.from('claude-preexisting', 'latin1')]));
  const baseBytes = await baseZip.generateAsync({ type: 'uint8array' });

  // Unchanged binary part passes and is counted in scannedFiles.
  const sameAudit = await scanDocxZipForLeaks(baseBytes, ['claude-'], baseBytes);
  assert.equal(sameAudit.passed, true);
  assert.equal(sameAudit.scannedFiles, 2);

  // Modified binary part with a new forbidden token (latin1 with high bytes) MUST still be caught.
  const modZip = await JSZip.loadAsync(baseBytes);
  modZip.file('word/media/image1.bin', Buffer.from([0xff, 0xfe, ...Buffer.from('claude-preexisting claude-added', 'latin1')]));
  const modBytes = await modZip.generateAsync({ type: 'uint8array' });
  const modAudit = await scanDocxZipForLeaks(modBytes, ['claude-'], baseBytes);
  assert.equal(modAudit.passed, false);
  assert.equal(modAudit.leaks[0]?.file, 'word/media/image1.bin');
  assert.equal(modAudit.leaks[0]?.addedOccurrences, 1);

  // assertCanonicalNamespaces memoises per bytes and still throws on repeated calls for non-canonical prefixes.
  const badNsZip = new JSZip();
  badNsZip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8"?><x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body><x:p/></x:body></x:document>');
  const badNsBytes = await badNsZip.generateAsync({ type: 'uint8array' });
  await assert.rejects(() => assertCanonicalNamespaces(badNsBytes), /Eksport zablokowany/);
  await assert.rejects(() => assertCanonicalNamespaces(badNsBytes), /Eksport zablokowany/);

  // countAssistantComments ignores <w:commentRangeStart> in document.xml (0) and catches orphan <w:comment> in comments.data (1).
  assert.deepEqual(await countAssistantComments(baseBytes), { total: 0, withForeignReplies: 0 });
  const orphanZip = await JSZip.loadAsync(baseBytes);
  orphanZip.file('word/comments.data', '<?xml version="1.0" encoding="UTF-8"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="77" w:author="Asystent"><w:p><w:r><w:t>Ukryta</w:t></w:r></w:p></w:comment></w:comments>');
  const orphanBytes = await orphanZip.generateAsync({ type: 'uint8array' });
  assert.deepEqual(await countAssistantComments(orphanBytes), { total: 1, withForeignReplies: 0 });
});
