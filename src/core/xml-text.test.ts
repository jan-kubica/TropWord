/**
 * R7a-D1: declaredAsUtf8 and every other rewrite of an XML declaration touch the declaration and nothing else. When the
 * declaration has no encoding attribute (UTF-8 is the default) an unanchored pattern found "encoding=" in the CONTENT of
 * the part (a literal XML example in a w:t, in CDATA) and rewrote it.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { declaredAsUtf8, xmlAttribute } from './xml-text';

const example = '<![CDATA[<?xml version="1.0" encoding="ISO-8859-2"?>]]>';

test('R7a-D1 declaredAsUtf8 rewrites the encoding of the declaration, wherever it says it', () => {
  assert.equal(declaredAsUtf8('<?xml version="1.0" encoding="UTF-16" standalone="yes"?><a/>'), '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a/>');
  assert.equal(declaredAsUtf8("<?xml version='1.0' encoding='utf-16'?><a/>"), "<?xml version='1.0' encoding='UTF-8'?><a/>");
  assert.equal(declaredAsUtf8('﻿<?xml version="1.0" encoding="UTF-16"?><a/>'), '﻿<?xml version="1.0" encoding="UTF-8"?><a/>');
  assert.equal(declaredAsUtf8('<a/>'), '<a/>', 'no declaration: nothing to rewrite');
});

test('R7a-D1 a declaration without encoding stays as it is, and the content of the part is never touched', () => {
  const part = `<?xml version="1.0"?><w:document><w:body><w:p><w:r><w:t>${example}</w:t></w:r></w:p></w:body></w:document>`;
  assert.equal(declaredAsUtf8(part), part);
  const standalone = `<?xml version="1.0" standalone="yes"?><a>${example}</a>`;
  assert.equal(declaredAsUtf8(standalone), standalone);
  // an example after a declaration that does say UTF-16: only the declaration changes
  const both = `<?xml version="1.0" encoding="UTF-16"?><a>${example}</a>`;
  assert.equal(declaredAsUtf8(both), `<?xml version="1.0" encoding="UTF-8"?><a>${example}</a>`);
  // text that merely looks like a declaration, with no declaration at the start
  assert.equal(declaredAsUtf8(`<a><?xml version="1.0" encoding="ISO-8859-2"?></a>`), `<a><?xml version="1.0" encoding="ISO-8859-2"?></a>`);
});

test('xmlAttribute reads an attribute of one open tag with either quote, decodes entities, matches the name literally', () => {
  assert.equal(xmlAttribute('<w:ins w:id="7" w:author="Jan &amp; Anna">', 'w:author'), 'Jan & Anna');
  assert.equal(xmlAttribute("<w:ins w:id='7' w:author='x'>", 'w:id'), '7');
  assert.equal(xmlAttribute('<w:ins\n  w:id = "7">', 'w:id'), '7');
  assert.equal(xmlAttribute('<w:ins w:id="7">', 'w:author'), undefined);
  assert.equal(xmlAttribute('<w:ins xw:id="7">', 'w:id'), undefined, 'a longer name does not match');
  assert.equal(xmlAttribute('<w:ins wXid="7">', 'w.id'), undefined, 'the dot is not a wildcard');
  assert.equal(xmlAttribute('<a b.c="1" bxc="2">', 'b.c'), '1');
});
