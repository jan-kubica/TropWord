import assert from 'node:assert/strict';
import test from 'node:test';
import { humanizeLawyerMessage } from './lawyer-place';

// p_057 is the third body paragraph; the digits of the id are not its place. Table cells are not body paragraphs.
const order = ['p_001', 'p_014', 'p_057', 'tbl_0', 'tbl_0.r_0.c_0.p_0', 'p_003'];

test('lawyer notices name the paragraph by its place in the body', () => {
  assert.equal(
    humanizeLawyerMessage('TropWord nie może rozstrzygnąć tej zmiany. Miejsce zmiany p_057.', order),
    'TropWord nie może rozstrzygnąć tej zmiany. Miejsce zmiany akapit 3.',
  );
  assert.equal(
    humanizeLawyerMessage('Liczba przyjętych zmian: 12 z 13. Liczba nierozstrzygniętych zmian: 1. Miejsce: p_014.', order),
    'Liczba przyjętych zmian: 12 z 13. Liczba nierozstrzygniętych zmian: 1. Miejsce: akapit 2.',
  );
  assert.equal(
    humanizeLawyerMessage('nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Recenzent Testowy) w miejscu p_014.', order),
    'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Recenzent Testowy) w miejscu akapit 2.',
  );
  assert.equal(
    humanizeLawyerMessage('Liczba odrzuconych zmian: 1 z 2. Miejsce: Stopka 1.', order),
    'Liczba odrzuconych zmian: 1 z 2. Miejsce: Stopka 1.',
  );
  assert.equal(
    humanizeLawyerMessage('Miejsce zmiany tbl_0.r_0.c_0.p_0.', order),
    'Miejsce zmiany tabela 1, wiersz 1, kolumna 1.',
  );
  assert.equal(humanizeLawyerMessage('Miejsce zmiany header1_p_001.', order), 'Miejsce zmiany Nagłówek 1.');
  assert.equal(humanizeLawyerMessage('Miejsce zmiany footnotes_n2_p_001.', order), 'Miejsce zmiany Przypis 2.');
  assert.equal(humanizeLawyerMessage('Miejsce zmiany p_041.', ['p_001', 'p_041']), 'Miejsce zmiany akapit 2.');
  assert.equal(humanizeLawyerMessage('Miejsce zmiany p_001 / p_002.', ['p_001', 'p_002']), 'Miejsce zmiany akapit 1 / akapit 2.');
  assert.equal(
    humanizeLawyerMessage('Odrzucono zmianę i zapisano decyzję w .session.json. Komentarz Anna Kawka zostawiono w akapicie p_057.', order),
    'Odrzucono zmianę i zapisano decyzję w .session.json. Komentarz Anna Kawka zostawiono w akapicie 3.',
  );
  assert.equal(
    humanizeLawyerMessage('Liczba odrzuconych zmian: 22 z 22. Komentarze zostawione w miejscu usuniętego tekstu: 2 (p_014, p_057).', order),
    'Liczba odrzuconych zmian: 22 z 22. Komentarze zostawione w miejscu usuniętego tekstu: 2 (akapit 2, akapit 3).',
  );
  assert.equal(humanizeLawyerMessage('', order), '');
});
