import type { PakerZip, ZipPart } from './paker-zip.mjs';
import { bytesToDataUri, mimeFromName } from './util';

const images = new WeakMap<ZipPart, Promise<string | null>>();

/** Resolve an image within the document archive without following external links. */
export async function packageImage(zip: PakerZip, target: string, base = ''): Promise<string | null> {
  if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(target) || /[\\\x00-\x1f]/.test(target)) return null;
  const path = target.split(/[?#]/, 1)[0];
  const parts: string[] = [];
  for (const part of (path.startsWith('/') ? path : base + path).split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') {
      if (!parts.length) return null;
      parts.pop();
    } else parts.push(part);
  }
  const raw = parts.join('/');
  let decoded = raw;
  const names = parts.map(part => {
    try { return decodeURIComponent(part); } catch { return part; }
  });
  // A malformed percent sign in another segment must not prevent validation
  // of encoded separators, traversal or control characters in this segment.
  if (!names.every(n => !/[\\/\x00-\x1f]/.test(n) && n !== '.' && n !== '..')) return null;
  decoded = names.join('/');
  for (const name of new Set([raw, decoded])) {
    const file = zip.file(name);
    const mime = mimeFromName(name);
    if (file && typeof mime === 'string') {
      let pending = images.get(file);
      if (!pending) {
        pending = file.async('uint8array').then(bytes => bytes.length ? bytesToDataUri(bytes, mime) : null)
          .catch(error => { images.delete(file); throw error; });
        images.set(file, pending);
      }
      const uri = await pending;
      if (uri) return uri;
    }
  }
  return null;
}
