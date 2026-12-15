import { SaxesParser } from 'saxes';
import { xmlPartNames } from './xml-parts';
import { readZipPackage } from './zip-cache';

/**
 * R4c: LexDocx reads identities (authors, creators, user IDs) and comment markup by the prefixes that Word, LibreOffice
 * and Google Docs write (`w:`, `w15:`, `dc:` ...). A package that binds a known namespace to another prefix can hide an
 * identity from that reading. Instead of reading every name by URI, the export refuses such a package, in one central
 * check, and says which part and which prefix. Prefixes are not rewritten: `mc:Ignorable` refers to them.
 */
/**
 * R4f: the question is not which prefixes a part declares but whether an element or attribute that the export reads BY
 * PREFIX is written under another prefix. The export layer reads by prefix: `w:` (Transitional and Strict), `w15:`,
 * `w16cid:`, `w16cex:`, `w16du:`, `dc:creator` and `cp:lastModifiedBy` (core properties; there `lastModifiedBy` is read by
 * its local name too, so the default namespace is allowed for `cp`). Everything else (extended properties `ap:`, `wp14`,
 * drawing, `r:`, `mc:`, `w14:` ...) is never read by prefix and may use any prefix. A declaration nobody uses is harmless.
 */
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const knownNamespaces: ReadonlyArray<{ uri: string; prefixes: readonly string[] }> = [
  { uri: W, prefixes: ['w'] },
  { uri: 'http://purl.oclc.org/ooxml/wordprocessingml/main', prefixes: ['w'] },
  { uri: 'http://schemas.microsoft.com/office/word/2012/wordml', prefixes: ['w15'] },
  { uri: 'http://schemas.microsoft.com/office/word/2016/wordml/cid', prefixes: ['w16cid'] },
  { uri: 'http://schemas.microsoft.com/office/word/2018/wordml/cex', prefixes: ['w16cex'] },
  { uri: 'http://schemas.microsoft.com/office/word/2023/wordml/word16du', prefixes: ['w16du'] },
  { uri: 'http://purl.org/dc/elements/1.1/', prefixes: ['dc'] },
  { uri: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties', prefixes: ['cp', ''] },
];
const byUri = new Map(knownNamespaces.map((entry) => [entry.uri, entry.prefixes]));
// A prefix that two URIs share (transitional and strict WordprocessingML both use `w`) is explained by the first one.
const byPrefix = new Map<string, string>();
for (const entry of knownNamespaces) for (const prefix of entry.prefixes) if (prefix && !byPrefix.has(prefix)) byPrefix.set(prefix, entry.uri);

export interface NamespaceBindingProblem {
  part: string;
  prefix: string;
  uri: string;
  /** `other-prefix`: the prefixes the namespace has in every Word file. `prefix-for-other-namespace`: the namespace (as a list of one URI) the prefix stands for in every Word file. */
  expected: string[];
  kind: 'other-prefix' | 'prefix-for-other-namespace' | 'unreadable';
  /** `unreadable` only: where the parser stopped. */
  line?: number;
  column?: number;
}

/**
 * R4d/R4f: the names are resolved by an XML parser (saxes) and a scope stack of the declarations (every `xmlns` and
 * `xmlns:p` on every element, any Unicode letter in the prefix, the default namespace, values decoded by the parser). What
 * is returned is every (prefix, namespace) that an element or a prefixed attribute actually USES. A part that does not
 * parse is a problem of its own (`unreadable`): what cannot be read cannot be checked, so it never passes. Namespaces are
 * resolved by hand, with the parser's namespace mode off, so that an undeclared prefix is not an error of this check.
 */
function readUsages(xml: string): { usages: Array<{ prefix: string; uri: string }> } | { line: number; column: number } {
  const parser = new SaxesParser({ xmlns: false });
  const usages: Array<{ prefix: string; uri: string }> = [];
  const scopes: Array<Map<string, string>> = [new Map([['xml', 'http://www.w3.org/XML/1998/namespace']])];
  let failure: { line: number; column: number } | undefined;
  parser.on('error', () => { failure ??= { line: parser.line, column: parser.column }; });
  parser.on('opentag', (node) => {
    const attributes = Object.entries(node.attributes as Record<string, string>);
    const scope = new Map(scopes[scopes.length - 1]);
    for (const [name, value] of attributes) {
      if (name === 'xmlns') scope.set('', value);
      else if (name.startsWith('xmlns:')) scope.set(name.slice('xmlns:'.length), value);
    }
    scopes.push(scope);
    const use = (qualified: string, defaultCounts: boolean) => {
      const colon = qualified.indexOf(':');
      const prefix = colon < 0 ? '' : qualified.slice(0, colon);
      if (colon < 0 && !defaultCounts) return;
      const uri = scope.get(prefix);
      if (uri !== undefined && prefix !== 'xml' && prefix !== 'xmlns') usages.push({ prefix, uri });
    };
    use(node.name, true);
    for (const [name] of attributes) if (name !== 'xmlns' && !name.startsWith('xmlns:')) use(name, false);
  });
  parser.on('closetag', () => { scopes.pop(); });
  try {
    parser.write(xml).close();
  } catch {
    failure ??= { line: parser.line, column: parser.column };
  }
  return failure ?? { usages };
}

/** The known namespaces that a part USES under an unusual prefix, and the usual prefixes it uses for another namespace. */
export function namespaceBindingProblems(part: string, xml: string): NamespaceBindingProblem[] {
  const read = readUsages(xml);
  if (!('usages' in read)) return [{ part, prefix: '', uri: '', expected: [], kind: 'unreadable', line: read.line, column: read.column }];
  const problems: NamespaceBindingProblem[] = [];
  const seen = new Set<string>();
  const add = (problem: NamespaceBindingProblem) => {
    const key = `${problem.prefix}\u0000${problem.uri}`;
    if (seen.has(key)) return;
    seen.add(key);
    problems.push(problem);
  };
  for (const { prefix, uri } of read.usages) {
    const usual = byUri.get(uri);
    if (usual) {
      if (!usual.includes(prefix)) add({ part, prefix, uri, expected: [...usual], kind: 'other-prefix' });
    } else if (prefix && byPrefix.has(prefix)) {
      add({ part, prefix, uri, expected: [byPrefix.get(prefix)!], kind: 'prefix-for-other-namespace' });
    }
  }
  return problems;
}

const prefixName = (prefix: string): string => (prefix === '' ? 'bez prefiksu' : `„${prefix}”`);

function describeProblem(problem: NamespaceBindingProblem): string {
  if (problem.kind === 'unreadable') {
    return `Część ${problem.part} zawiera niepoprawny składniowo XML.`;
  }
  if (problem.kind === 'other-prefix') {
    const usual = problem.expected.map(prefixName).join(' lub ');
    if (problem.prefix === '') {
      return `W części pakietu ${problem.part} przestrzeń nazw „${problem.uri}” jest zadeklarowana jako przestrzeń domyślna (bez prefiksu) zamiast prefiksu ${usual}.`;
    }
    return `W części pakietu ${problem.part} przestrzeń nazw „${problem.uri}” jest przypisana do prefiksu ${prefixName(problem.prefix)} zamiast ${usual}.`;
  }
  return `W części pakietu ${problem.part} prefiks „${problem.prefix}” jest przypisany do innej przestrzeni nazw („${problem.uri}”) niż zwykle („${problem.expected[0]}”).`;
}

export function namespaceBindingMessage(problems: readonly NamespaceBindingProblem[]): string {
  // A part that does not parse is named first, in the sentence the rest of the export uses for it; what cannot be read cannot be checked.
  const unreadable = problems.find((problem) => problem.kind === 'unreadable');
  if (unreadable) return describeProblem(unreadable);
  const named = problems.slice(0, 3).map(describeProblem).join(' ');
  const more = problems.length > 3 ? ` Liczba dalszych miejsc: ${problems.length - 3}.` : '';
  return `Eksport zablokowany. ${named}${more} TropWord sprawdza tożsamość autora tylko w plikach z typowymi prefiksami Worda, LibreOffice i Google Docs, więc nie wyeksportuje tego pliku. Zapisz dokument w Wordzie lub LibreOffice i spróbuj ponownie.`;
}

/**
 * R4g D10: the sentence the export refuses with, or undefined when the package has unusual namespace prefixes nowhere. The window and
 * `open_document` show it when the document is opened, so the lawyer learns it before the export (the refusal itself stays).
 */
export async function namespaceBindingWarning(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<string | undefined> {
  const pkg = await readZipPackage(bytes);
  return pkg.memo('namespace-check:warning', async () => {
    const problems: NamespaceBindingProblem[] = [];
    for (const name of await xmlPartNames(pkg)) {
      const xml = await pkg.xmlText(name);
      if (xml !== undefined) problems.push(...namespaceBindingProblems(name, xml));
    }
    return problems.length > 0 ? namespaceBindingMessage(problems) : undefined;
  });
}

/** Refuses a package in which a known namespace is bound to an unusual prefix (any XML or rels part). */
export async function assertCanonicalNamespaces(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<void> {
  const warning = await namespaceBindingWarning(bytes);
  if (warning !== undefined) throw new Error(warning);
}
