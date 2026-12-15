/**
 * perf-1 review: ZipArchive checks CRC-32, JSZip did not. A package whose word/document.xml carries a wrong CRC opened
 * and could be edited before the read cache; it must still do so. Synthetic data only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { readZipPackage } from './zip-cache';
import { LexDocxHubService } from '../hub/hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** Flips one bit of the CRC-32 of `name` in its local header and in the central directory (both agree, both wrong). */
function withWrongCrc(bytes: Uint8Array, name: string): Uint8Array {
  const out = new Uint8Array(bytes);
  const view = new DataView(out.buffer);
  const encoded = new TextEncoder().encode(name);
  const nameAt = (at: number) => encoded.every((byte, i) => out[at + i] === byte);
  let flipped = 0;
  for (let i = 0; i + 46 < out.length; i++) {
    const signature = view.getUint32(i, true);
    if (signature === 0x04034b50 && view.getUint16(i + 26, true) === encoded.length && nameAt(i + 30)) {
      out[i + 14] ^= 0x01;
      flipped++;
    } else if (signature === 0x02014b50 && view.getUint16(i + 28, true) === encoded.length && nameAt(i + 46)) {
      out[i + 16] ^= 0x01;
      flipped++;
    }
  }
  assert.equal(flipped, 2, 'both CRC copies were flipped');
  return out;
}

async function sample(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${NS}><w:body><w:p><w:r><w:t>Wynagrodzenie wynosi sto złotych.</w:t></w:r></w:p></w:body></w:document>`);
  return (await withPackageSkeleton(zip)).generateAsync({ type: 'uint8array' });
}

test('a part with a wrong CRC still reads through the package cache (as with JSZip before)', async () => {
  const bytes = withWrongCrc(await sample(), 'word/document.xml');
  const pkg = await readZipPackage(bytes);
  assert.match((await pkg.xmlText('word/document.xml')) ?? '', /Wynagrodzenie wynosi sto złotych\./);
});

test('a document whose word/document.xml has a wrong CRC opens and takes a proposal', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-crc-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  fs.writeFileSync(path.join(dir, 'C.docx'), withWrongCrc(await sample(), 'word/document.xml'));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const { docId } = await hub.openDocument('C.docx');
  const res = await hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_001', oldText: 'sto', newText: 'dwieście', reason: 'Próba CRC.',
  }) as { status: string; reason?: string };
  assert.equal(res.status, 'applied', res.reason);
});
