// Tiptap uses these built-ins even when Vite targets older browsers.
import 'core-js/modules/es.array.find-last.js';
import 'core-js/modules/es.array.at.js';
import 'core-js/modules/es.object.has-own.js';
import './style.css';
import { mountLauncher } from './launcher';
import { initNativeOpen } from './native';

const app = document.getElementById('app')!;

export interface PendingFile { file: File }
let pending: File | null = null;
export const takePending = (): File | null => { const f = pending; pending = null; return f; };

async function route() {
  // uchwyty obrazu wiszą na <body>, więc nie znikają razem z widokiem dokumentu
  document.querySelectorAll('.imgbox').forEach((e) => e.remove());
  const hash = location.hash.replace(/^#\/?/, '');
  if (hash.startsWith('dokumenty')) {
    app.innerHTML = '';
    const { mountWriter } = await import('./writer/writer');
    await mountWriter(app, takePending());
  } else if (hash.startsWith('tabele')) {
    app.innerHTML = '';
    const { mountSheets } = await import('./sheets/sheetapp');
    await mountSheets(app, takePending());
  } else if (hash.startsWith('prezentacje')) {
    app.innerHTML = '';
    const { mountSlides } = await import('./slides/slideapp');
    await mountSlides(app, takePending());
  } else {
    app.innerHTML = '';
    mountLauncher(app, (file, target) => {
      pending = file;
      location.hash = `#/${target}`;
    });
  }
}

window.addEventListener('hashchange', route);
route();
// pliki przekazane przez system (Otwórz za pomocą / skojarzenie plików)
void initNativeOpen((file, target) => {
  pending = file;
  if (location.hash === `#/${target}`) void route(); else location.hash = `#/${target}`;
});
