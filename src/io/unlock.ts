import { dialog, toast } from '../ui';
import { WrongPassword, decryptOoxml, isCfb } from './crypto';

/** Zwraca zawartość pliku; jeśli jest zaszyfrowany hasłem (Office 2010+), pyta o hasło. null = anulowano. */
export async function readMaybeEncrypted(root: HTMLElement, file: File): Promise<ArrayBuffer | null> {
  const buf = await file.arrayBuffer();
  if (!isCfb(buf)) return buf;
  for (let tries = 0; ; tries++) {
    const r = await dialog(root, tries ? 'Błędne hasło – spróbuj ponownie' : `Plik jest chroniony hasłem: ${file.name}`, [{ label: 'Hasło', value: '', type: 'password' }]);
    if (!r) return null;
    try {
      const out = await decryptOoxml(buf, r[0]);
      return out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer;
    } catch (e) {
      if (e instanceof WrongPassword) continue;
      toast(root, (e as Error).message || 'Nie udało się odszyfrować pliku.');
      return null;
    }
  }
}
