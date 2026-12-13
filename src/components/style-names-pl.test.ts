import test from 'node:test';
import assert from 'node:assert/strict';
import { POLISH_STYLE_ITEMS, polishStyleName } from './style-names-pl';

test('built-in style ids and English names map to Polish labels', () => {
  assert.equal(polishStyleName('Normal'), 'Normalny');
  assert.equal(polishStyleName('Heading1'), 'Nagłówek 1');
  assert.equal(polishStyleName('Heading 1'), 'Nagłówek 1');
  assert.equal(polishStyleName('heading 9'), 'Nagłówek 9');
  assert.equal(polishStyleName('List Paragraph'), 'Akapit z listą');
  assert.equal(polishStyleName('ListParagraph'), 'Akapit z listą');
  assert.equal(polishStyleName('No Spacing'), 'Bez odstępów');
  assert.equal(polishStyleName('Intense Quote'), 'Cytat intensywny');
  assert.equal(polishStyleName('toc 3'), 'Spis treści 3');
  assert.equal(polishStyleName('TOC1'), 'Spis treści 1');
  assert.equal(polishStyleName('footnote text'), 'Tekst przypisu');
  for (const [id, pl] of [['Title', 'Tytuł'], ['Subtitle', 'Podtytuł'], ['Quote', 'Cytat'], ['Caption', 'Legenda']]) {
    assert.equal(polishStyleName(id), pl);
  }
});

test('unknown, custom, Polish names and font/size/zoom values are left alone', () => {
  for (const v of ['Umowa Tytul', 'Nagłówek 1', 'Arial', 'Times New Roman', '11', '1.25', '']) {
    assert.equal(polishStyleName(v), undefined, v);
  }
  for (const v of ['Arial', '11', '1.25']) assert.equal(v in POLISH_STYLE_ITEMS, false);
});

test('the items map is keyed by style id only, so the stored id is untouched', () => {
  assert.equal(POLISH_STYLE_ITEMS.Heading2, 'Nagłówek 2');
  assert.ok(!('Heading 2' in POLISH_STYLE_ITEMS));
});
