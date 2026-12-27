// Office XML is data, never a document type declaration or an error document.
export function parseOfficeXml(xml: string): Document {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.doctype || !doc.documentElement || doc.getElementsByTagNameNS('*', 'parsererror').length)
    throw new Error('Uszkodzony lub nieobsługiwany XML dokumentu Office.');
  return doc;
}

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
/** OPC namespace by default. DOCX may opt into the legacy unqualified relationship
 * format previously accepted by its importer. Never accept a foreign namespace or
 * mix namespaces between the root and its immediate relationship children. */
export function officeRelationships(doc: Document, allowLegacyUnqualified = false): Element[] {
  const root = doc.documentElement;
  const ns = root?.namespaceURI;
  if (!root || root.localName !== 'Relationships' ||
      (ns !== REL_NS && !(allowLegacyUnqualified && ns === null)))
    throw new Error('Niepoprawny dokument relacji Office.');
  return Array.from(root.children).filter(el => el.namespaceURI === ns && el.localName === 'Relationship');
}

/** Internal OPC relationship path; never resolve a URI outside this package. */
export function internalPartPath(part: string, target: string): string | null {
  if (!target || /^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(target) || /[\\?#\x00-\x1f]/.test(target)) return null;
  const dir = part.slice(0, part.lastIndexOf('/') + 1);
  const stack: string[] = [];
  for (const piece of (target.startsWith('/') ? target.slice(1) : dir + target).split('/')) {
    if (!piece || piece === '.') continue;
    if (piece === '..') { if (!stack.length) return null; stack.pop(); continue; }
    // Encoded separators or dot segments must not become a different part.
    try {
      const decoded = decodeURIComponent(piece);
      if (decoded === '.' || decoded === '..' || /[\\/\x00-\x1f]/.test(decoded)) return null;
    } catch { /* literal percent sign in a package entry */ }
    stack.push(piece);
  }
  return stack.length ? stack.join('/') : null;
}
