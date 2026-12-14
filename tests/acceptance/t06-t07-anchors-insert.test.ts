/**
 * T-06 (DOC-08, DOC-16): inspect_document gives an anchor to every paragraph of the main text and every paragraph
 * of a table cell, also in a nested table; text boxes give none. Fixtures umowa-lo (FX-3) and fx5-lo (FX-5, with a
 * nested table and a content control).
 * T-07 (DOC-15): a paragraph inserted after an item of a numbered list joins that list at the same level; with
 * `style: "Heading1"` it gets the heading style of the template. Checked after acceptance in the working copy.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ENGINES, call, inspect, loadParts, openCase, partText } from './helpers';
import { indexXmlElements, type XmlElementSpan } from '../../src/core/xml-spans';

/** Paragraphs of the body outside text boxes, with their visible text, in document order. */
function bodyParagraphs(xml: string): string[] {
  const found: string[] = [];
  const visit = (element: XmlElementSpan, inTextBox: boolean): void => {
    const box = inTextBox || element.name === 'w:txbxContent';
    if (element.name === 'w:p' && !box) {
      const outer = xml.slice(element.start, element.end);
      found.push((outer.match(/<w:t(?:\s[^>]*)?>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, '')).join(''));
    }
    element.children.forEach((child) => visit(child, box));
  };
  indexXmlElements(xml).forEach((element) => visit(element, false));
  return found;
}

for (const engine of ENGINES) {
  for (const fixture of ['umowa-lo', 'fx5-lo'] as const) {
    const knownGap = fixture === 'fx5-lo'
      ? 'both engines read the projection with the old parser: paragraphs of a nested table get no anchor of their own (A15)'
      : false;
    test(`[${engine}] T-06 every body and table-cell paragraph of ${fixture} has an anchor`, { todo: knownGap }, async (t) => {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      const anchors = (await inspect(c)).anchors;
      const paragraphs = bodyParagraphs(partText(await loadParts(c.original), 'word/document.xml'));
      assert.equal(anchors.length, paragraphs.length, `${anchors.length} anchors for ${paragraphs.length} paragraphs`);
      assert.equal(new Set(anchors.map((anchor) => anchor.anchorId)).size, anchors.length, 'anchors are unique');
      for (const text of paragraphs.filter((p) => p.trim())) {
        assert.ok(anchors.some((anchor) => anchor.visibleText.replace(/\s+/g, '') === text.replace(/\s+/g, '')), `an anchor shows „${text}”`);
      }
    });
  }

  test(`[${engine}] T-07 a paragraph after a list item joins the list; Heading1 gets the template heading style`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const item = anchors.find((anchor) => anchor.hasAutoNumbering)!;
    assert.ok(item, 'the fixture has a numbered list item');
    const listed = await call(c, 'propose_insert_paragraph', { afterAnchorId: item.anchorId, text: 'nowego obowiązku testowego;', reason: 'Test listy.' });
    assert.equal(listed.status, 'applied', listed.reason);
    const heading = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_001', text: 'Postanowienia ogólne', style: 'Heading1', reason: 'Test nagłówka.' });
    assert.equal(heading.status, 'applied', heading.reason);
    await c.hub.acceptAllChanges(c.docId, 'Asystent');

    const parts = await loadParts(fs.readFileSync(c.workingPath));
    const xml = partText(parts, 'word/document.xml');
    const paragraphOf = (text: string) => (xml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? []).find((p) => p.includes(text)) ?? '';
    const numPr = (p: string) => /<w:numPr>[\s\S]*?<\/w:numPr>/.exec(p)?.[0].replace(/\s/g, '');
    const original = paragraphOf(item.visibleText.slice(0, 20));
    assert.ok(numPr(original), 'the list item has numbering');
    assert.equal(numPr(paragraphOf('nowego obowiązku testowego;')), numPr(original), 'same list and level');

    const styles = partText(parts, 'word/styles.xml');
    const headingId = [...styles.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g)]
      .find((m) => /<w:name\s+w:val="heading 1"/i.test(m[2]))?.[1];
    assert.ok(headingId, 'the template defines a heading 1 style');
    assert.match(paragraphOf('Postanowienia ogólne'), new RegExp(`<w:pStyle w:val="${headingId}"/>`));
  });
}
