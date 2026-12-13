/**
 * QA R4 F5/F3: folio reports some editor events in English. The lawyer gets them in Polish, and a fallback that still
 * saved the content is a calm note, not a red error.
 */
export function polishFolioError(message: string): { message: string; kind: 'info' | 'error' } {
  if (/fidelity fallback/i.test(message)) {
    return { message: 'Wklejoną treść (np. tabelę lub obraz) zapisano w trybie zgodności. Sprawdź jej wygląd w dokumencie.', kind: 'info' };
  }
  if (/unsupported canonical story content/i.test(message)) {
    return { message: 'Edytor nie potrafi zapisać tej zmiany (nieobsługiwana treść). Wklej ją jako zwykły tekst albo wpisz ręcznie.', kind: 'error' };
  }
  return { message, kind: 'error' };
}
