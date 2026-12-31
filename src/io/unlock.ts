import { dialog, toast } from '../ui';
import { WrongPassword, decryptOoxml, isCfb } from './crypto';

/** Zwraca zawartość pliku; jeśli jest zaszyfrowany hasłem (Office 2010+), pyta o hasło. null = anulowano. */
export async function readMaybeEncrypted(root: HTMLElement, file: File, current = () => true): Promise<ArrayBuffer | null> {
  if (!current()) return null;
  const buf = await file.arrayBuffer();
  if (!current()) return null;
  // Refuse a partial binary read before format detection or decryption.
  if(buf.byteLength!==file.size)throw new Error('Niekompletny odczyt pliku.');
  if (!isCfb(buf)) return buf;
  for (let tries = 0; ; tries++) {
    if (!current()) return null;
    const r = await dialog(root, tries ? 'Błędne hasło – spróbuj ponownie' : `Plik jest chroniony hasłem: ${file.name}`, [{ label: 'Hasło', value: '', type: 'password' }]);
    if (!r || !current()) return null;
    try {
      const out = await decryptOoxml(buf, r[0]);
      if (!current()) return null;
      return out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer;
    } catch (e) {
      if (!current()) return null;
      if (e instanceof WrongPassword) continue;
      toast(root, (e as Error).message || 'Nie udało się odszyfrować pliku.');
      return null;
    }
  }
}
