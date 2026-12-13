import assert from 'node:assert/strict';
import test from 'node:test';
import { inheritNewRunFormattingXml } from './inherit-run-format';

const RPR = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>';
const LAWYER = 'r.pr. Jan Kowalski';
const run = (text: string, rPr = '') => `<w:r>${rPr}<w:t>${text}</w:t></w:r>`;
const para = (id: string, inner: string, pPr = '') => `<w:p w14:paraId="${id}">${pPr}${inner}</w:p>`;
const ins = (inner: string, author = LAWYER) => `<w:ins w:id="9" w:author="${author}" w:date="2026-12-13T10:00:00Z">${inner}</w:ins>`;
const cell = (inner: string) => `<w:tc><w:tcPr/>${inner}</w:tc>`;
const fix = (before: string, after: string) => inheritNewRunFormattingXml(`<w:body>${before}</w:body>`, `<w:body>${after}</w:body>`, LAWYER);

test('review mode: text typed into the paragraph Enter created (old id, own insertion) gets the neighbour run properties', () => {
  const before = cell(para('A1', run('Komorka', RPR)));
  const after = cell(para('B1', run('Komorka', RPR)) + para('A1', ins(run('nowy'))));
  assert.equal(fix(before, after), `<w:body>${cell(para('B1', run('Komorka', RPR)) + para('A1', ins(run('nowy', RPR))))}</w:body>`);
});

test('draft mode: the upper half has a new id, the lower half (old id) holds only the typed text', () => {
  const before = cell(para('A1', run('Komorka', RPR)));
  const after = cell(para('B1', run('Komorka', RPR)) + para('A1', run('nowy')));
  const out = fix(before, after);
  assert.ok(out.includes(`<w:r>${RPR}<w:t>nowy</w:t></w:r>`));
  assert.ok(out.includes(`<w:r>${RPR}<w:t>Komorka</w:t></w:r>`));
});

test('Enter at the start of a cell paragraph: the new empty-then-typed paragraph takes the properties of the NEXT paragraph', () => {
  const before = cell(para('A1', run('Komorka', RPR)));
  const after = cell(para('B1', ins(run('nowy'))) + para('A1', run('Komorka', RPR)));
  assert.ok(fix(before, after).includes(`<w:r>${RPR}<w:t>nowy</w:t></w:r>`));
});

test('the lower half of a mid-paragraph split (its text was already there) is not touched', () => {
  const before = para('A1', run('Pierwsza ') + run('druga', RPR));
  const after = para('B1', run('Pierwsza ')) + para('A1', run('druga'));
  assert.equal(fix(before, after), `<w:body>${after}</w:body>`);
  assert.ok(!fix(before, after).includes(`<w:r>${RPR}<w:t>druga`));
});

test('text typed by another author, or into an existing paragraph with its own text, is not touched', () => {
  const before = para('A1', run('Istniejący', RPR)) + para('A2', run('Zwykły'));
  const foreign = para('A1', run('Istniejący', RPR)) + para('A2', run('Zwykły') + ins(run('dopisek'), 'Anna Nowak'));
  assert.equal(fix(before, foreign), `<w:body>${foreign}</w:body>`);
  const own = para('A1', run('Istniejący', RPR)) + para('A2', run('Zwykły') + ins(run('dopisek')));
  assert.ok(!fix(before, own).includes(`<w:r>${RPR}<w:t>dopisek`), 'a paragraph that also holds old plain text keeps its plain run');
});

test('a neighbour of another style, or in another table cell, is never the source', () => {
  const before = para('A1', run('Nagłówek', RPR), '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>');
  const afterStyle = para('B1', run('Nagłówek', RPR), '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>') + para('A1', ins(run('treść')));
  assert.ok(!fix(before, afterStyle).includes(`<w:r>${RPR}<w:t>treść`));
  const beforeCells = cell(para('A1', run('Lewa', RPR))) + cell(para('A2', run('Prawa')));
  const afterCells = cell(para('A1', run('Lewa', RPR))) + cell(para('B2', ins(run('x'))) + para('A2', run('Prawa')));
  assert.ok(!fix(beforeCells, afterCells).includes(`<w:r>${RPR}<w:t>x`), 'the left cell is another container');
});

test('runs that already have properties, and a run with a tab only, are left alone; nothing to do returns the same string', () => {
  const before = para('A1', run('a', RPR));
  const after = para('B1', run('a', RPR)) + para('A1', ins('<w:r><w:tab/></w:r>' + run('b', '<w:rPr><w:b/></w:rPr>')));
  const out = fix(before, after);
  assert.ok(out.includes('<w:r><w:tab/></w:r>'));
  assert.ok(out.includes('<w:r><w:rPr><w:b/></w:rPr><w:t>b</w:t></w:r>'));
  const same = `<w:body>${before}</w:body>`;
  assert.equal(inheritNewRunFormattingXml(same, same, LAWYER), same);
});
