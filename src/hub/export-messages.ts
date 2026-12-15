import type { CitationVerification, ExportOptions, ZipLeakAudit } from '../core/types';
import { buildInitialVerifications, isVerificationOpen } from '../core/legal-audit';
import type { PreparedExport } from './hub-types';

export const modelTokens = ['claude-', 'gpt-4', 'gpt-5', 'gemini-'];

/** R4h B4: what happened to the hidden text, as the file that went out shows it (it was checked again after the export was built). */
export function hiddenTextLogSentence(hidden: NonNullable<PreparedExport['hiddenText']>, outputFileName: string): string {
  if (hidden.action === 'remove') return `Tekst ukryty (liczba miejsc przed eksportem: ${hidden.places}): usunięto z pliku; w pliku wynikowym sprawdzono ponownie, zostało miejsc: ${hidden.remaining} (${outputFileName}).`;
  if (hidden.remaining === 0) return `Tekst ukryty (liczba miejsc przed eksportem: ${hidden.places}) był tylko w komentarzach, które eksport usunął z pliku; w pliku wynikowym sprawdzono ponownie, nie ma tekstu ukrytego, więc nic nie zachowano (${outputFileName}).`;
  return `Tekst ukryty: zachowano w pliku na decyzję prawnika ${hidden.remaining} z ${hidden.places} miejsc${hidden.remaining < hidden.places ? ' (reszta była w komentarzach, które eksport usunął)' : ''} (${outputFileName}).`;
}

export function validateExportOptions(options: unknown): ExportOptions {
  if (options === undefined || options === null) return {};
  if (typeof options !== 'object' || Array.isArray(options)) throw new Error('Opcje eksportu muszą być obiektem.');
  const { assistantComments, includeAssistantCommentIds, includeAssistantCommentFingerprints, hiddenText, confirmFlaggedAcceptance, confirmedChangeIds, confirmedDocRevision, confirmedFingerprints, overwrite } = options as Record<string, unknown>;
  if (includeAssistantCommentIds !== undefined && (!Array.isArray(includeAssistantCommentIds) || includeAssistantCommentIds.some((id) => typeof id !== 'string'))) {
    throw new Error('Pole includeAssistantCommentIds eksportu musi być listą identyfikatorów komentarzy (tekst).');
  }
  if (includeAssistantCommentFingerprints !== undefined && (includeAssistantCommentFingerprints === null || typeof includeAssistantCommentFingerprints !== 'object' || Array.isArray(includeAssistantCommentFingerprints) ||
      Object.values(includeAssistantCommentFingerprints).some((fingerprint) => typeof fingerprint !== 'string'))) {
    throw new Error('Pole includeAssistantCommentFingerprints eksportu musi być obiektem: identyfikator wątku i odcisk jego treści (tekst).');
  }
  if (hiddenText !== undefined && (hiddenText === null || typeof hiddenText !== 'object' || Array.isArray(hiddenText) ||
      !['remove', 'keep'].includes((hiddenText as Record<string, unknown>).action as string) || typeof (hiddenText as Record<string, unknown>).fingerprint !== 'string')) {
    throw new Error('Pole hiddenText eksportu musi być obiektem z polami action (remove lub keep) i fingerprint (tekst).');
  }
  if (includeAssistantCommentIds !== undefined && assistantComments !== undefined) {
    throw new Error('Wybierz albo pole assistantComments, albo pole includeAssistantCommentIds eksportu; oba naraz są sprzeczne.');
  }
  if (assistantComments !== undefined && assistantComments !== 'include' && assistantComments !== 'exclude') {
    throw new Error('Pole assistantComments eksportu musi mieć wartość include lub exclude.');
  }
  if (confirmFlaggedAcceptance !== undefined && typeof confirmFlaggedAcceptance !== 'boolean') {
    throw new Error('Pole confirmFlaggedAcceptance eksportu musi być wartością logiczną (true lub false).');
  }
  if (confirmedChangeIds !== undefined && (!Array.isArray(confirmedChangeIds) || confirmedChangeIds.some((id) => typeof id !== 'string'))) {
    throw new Error('Pole confirmedChangeIds eksportu musi być listą identyfikatorów zmian (tekst).');
  }
  if (confirmedDocRevision !== undefined && !Number.isInteger(confirmedDocRevision)) {
    throw new Error('Pole confirmedDocRevision eksportu musi być liczbą całkowitą (numer wersji dokumentu).');
  }
  if (confirmedFingerprints !== undefined && (confirmedFingerprints === null || typeof confirmedFingerprints !== 'object' || Array.isArray(confirmedFingerprints) ||
      Object.values(confirmedFingerprints).some((fingerprint) => typeof fingerprint !== 'string'))) {
    throw new Error('Pole confirmedFingerprints eksportu musi być obiektem: identyfikator zmiany i odcisk jej treści (tekst).');
  }
  if (overwrite !== undefined && typeof overwrite !== 'boolean') {
    throw new Error('Pole overwrite eksportu musi być wartością logiczną (true lub false).');
  }
  return {
    assistantComments,
    includeAssistantCommentIds: includeAssistantCommentIds as string[] | undefined,
    includeAssistantCommentFingerprints: includeAssistantCommentFingerprints as Record<string, string> | undefined,
    hiddenText: hiddenText as ExportOptions['hiddenText'],
    confirmFlaggedAcceptance,
    confirmedChangeIds: confirmedChangeIds as string[] | undefined,
    confirmedDocRevision: confirmedDocRevision as number | undefined,
    confirmedFingerprints: confirmedFingerprints as Record<string, string> | undefined,
    overwrite,
  };
}

/** DEC-04: the sentence of the refusal; its numbers are what the hub counted in the document. */
export function flaggedAcceptanceMessage(changes: ReadonlyArray<{ verifications?: CitationVerification[]; detectedCitations?: string[] }>, mode: 'clean' | 'redline' = 'clean'): string {
  const places = changes.reduce((sum, change) => {
    const count = change.verifications?.length
      ? change.verifications.filter(isVerificationOpen).length
      : buildInitialVerifications(change.detectedCitations ?? []).length;
    return sum + (count > 0 ? count : 1);
  }, 0);
  const effect = mode === 'redline'
    ? 'Eksport ze zmianami (.klient.docx) wysłałby drugiej stronie zmiany oznaczone jako „do sprawdzenia”'
    : 'Eksport czysty (.final.docx) przyjąłby zmiany oznaczone jako „do sprawdzenia”';
  return `${effect} (liczba zmian: ${changes.length}, liczba miejsc do sprawdzenia: ${places}). Potwierdź ich sprawdzenie w oknie eksportu albo rozstrzygnij je pojedynczo przed eksportem.`;
}

export const threadFingerprintsMissingMessage = 'Wybór wątków komentarzy nie zawiera odcisków ich treści (pole includeAssistantCommentFingerprints). Otwórz okno eksportu i wybierz wątki jeszcze raz.';
export const threadChangedMessage = (id: string): string => `Wątek komentarzy zmienił się po wyborze (identyfikator ${id}): treść lub autorzy komentarzy są inni niż wtedy, gdy go wybrano (sprawdzono odcisk treści wątku). Otwórz okno eksportu i wybierz jeszcze raz.`;
export const internalMarkLostMessage = (previews: readonly string[]): string => `Komentarz oznaczony jako wewnętrzny nie został odnaleziony w pliku (liczba takich komentarzy: ${previews.length}; początek: ${previews.map((preview) => `„${preview || '(bez tekstu)'}”`).join(', ')}). Po przenumerowaniu lub zmianie tekstu nie da się go jednoznacznie odróżnić od innych komentarzy, więc nie przeniosłem oznaczenia na żaden inny komentarz. Zdejmij stare oznaczenie (pole lostInternalMarks w snapshocie, ten sam identyfikator w setCommentInternal z internal: false) i oznacz ten komentarz ponownie; do tego czasu eksport ze zmianami jest zablokowany, żeby komentarz nie trafił do drugiej strony.`;

export const confirmationWithoutIdsMessage = 'Potwierdzenie nie wskazuje zmian do sprawdzenia ani wersji dokumentu. Otwórz okno eksportu i potwierdź jeszcze raz.';

/** R4b: every number is what the hub counted when it compared the confirmation with the document. */
export function flaggedConfirmationStaleMessage(confirmed: number, now: number, unconfirmed: number, confirmedRevision: number, currentRevision: number): string {
  return `Dokument zmienił się po potwierdzeniu: potwierdzone zmiany do sprawdzenia: ${confirmed}, zmiany do sprawdzenia teraz: ${now}, w tym niepotwierdzone: ${unconfirmed}; wersja potwierdzona: ${confirmedRevision}, bieżąca: ${currentRevision}. Otwórz okno eksportu ponownie i potwierdź jeszcze raz.`;
}

export const confirmationWithoutFingerprintsMessage = 'Potwierdzenie nie wskazuje treści zmian do sprawdzenia. Otwórz okno eksportu i potwierdź jeszcze raz.';

/** R4c: the number is how many flagged changes have another content than the one the lawyer confirmed. */
export function flaggedContentChangedMessage(changed: number): string {
  return `Treść zmian do sprawdzenia zmieniła się po potwierdzeniu (liczba zmian ze zmienioną treścią: ${changed}). Otwórz okno eksportu ponownie i potwierdź jeszcze raz.`;
}

const leakPositionLabel = {
  author: 'w danych autora zmiany, twórcy pliku albo autora ostatniej zmiany pliku',
  style: 'w nazwie stylu',
  text: 'w tekście',
  metadata: 'w pozostałych danych pliku, poza autorem zmiany, twórcą pliku, autorem ostatniej zmiany pliku, nazwą stylu i tekstem',
  tool: 'w znacznikach narzędzia edycji',
};

/**
 * One refusal sentence per leak. A leak with forbiddenOccurrences is an identity attribute that
 * folds to the assistant name (any case, invisible characters, character codes); it is named as
 * such, with its own count, because the count of the visible string may well be zero.
 */
export function describeLeak(
  { file, pattern, positionClass, exportCount, originalCount, forbiddenOccurrences }: ZipLeakAudit['leaks'][number],
  docId: string,
  modelTokens: readonly string[],
): string {
  if (positionClass === 'tool') {
    return `${file} — ślad narzędzia edycji (przestrzeń nazw „${pattern}…”), liczba wystąpień w eksporcie: ${exportCount}.`;
  }
  const category = pattern === 'Asystent' ? 'ciąg „Asystent”'
    : modelTokens.includes(pattern) ? `identyfikator modelu „${pattern}”`
    : pattern === docId ? 'identyfikator dokumentu'
    : 'ścieżka katalogu roboczego';
  const identity = forbiddenOccurrences > 0
    ? `${file} — atrybut author, initials lub userId o wartości „${pattern}” (także w zapisie z innymi wielkimi literami, znakami niewidocznymi lub kodami znaków), liczba takich atrybutów w eksporcie: ${forbiddenOccurrences}.`
    : '';
  const counted = exportCount > originalCount || !identity
    ? `${file} — ${category} ${leakPositionLabel[positionClass]}, liczba wystąpień w eksporcie: ${exportCount}, liczba wystąpień w otwartym oryginale: ${originalCount}.`
    : '';
  return [identity, counted].filter(Boolean).join(' ');
}

/** PROP-09 for author names: the name goes into w:author and docProps, so an XML-illegal character is refused up front. */
export function authorIllegalCharacterMessage(code: string): string {
  return `Nazwisko autora zawiera znak niedozwolony w XML (${code}), którego Word nie zapisze. Usuń ten znak z nazwiska.`;
}

export const PDF_HUB_SENTENCES = {
  missingDocId: 'Wskaż otwarty dokument (docId), dla którego ma zostać zapisany plik PDF.',
  invalidWarningConfirmation:
    'Pole warningConfirmation eksportu PDF musi być obiektem z polami fingerprint, docId, cleanContentSha256 (tekst) i docRevision (liczba całkowita).',
  staleDocId:
    'Potwierdzenie ostrzeżeń PDF dotyczy innego dokumentu. Sprawdź ostrzeżenia tego dokumentu i potwierdź ponownie.',
  staleRevision: (confirmed: number, current: number) =>
    `Dokument zmienił się po potwierdzeniu ostrzeżeń PDF (wersja potwierdzona: ${confirmed}, bieżąca: ${current}). Sprawdź ostrzeżenia i potwierdź ponownie.`,
  staleCleanContent:
    'Treść czystej wersji dokumentu zmieniła się po potwierdzeniu ostrzeżeń PDF. Sprawdź aktualne ostrzeżenia i potwierdź ponownie.',
  invalidExportMode: 'Pole mode eksportu musi mieć wartość clean, redline lub pdf.',
} as const;
