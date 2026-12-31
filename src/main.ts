// Tiptap uses these built-ins even when Vite targets older browsers.
import 'core-js/modules/es.array.find-last.js';
import 'core-js/modules/es.array.at.js';
import 'core-js/modules/es.object.has-own.js';
import './style.css';
import { mountLauncher } from './launcher';
import { toast } from './ui';
import { initNativeOpen, tellVersion } from './native';
import { App } from '@capacitor/app';
import { Capacitor } from '@capacitor/core';
import { closeSdkSettings, closeEditorPopup, exclusive, returnKeptDraft, type LeaveGuard } from './navigation';
tellVersion();

let app = document.getElementById('app')!;
let currentHash = location.hash || '#/';
if (!location.hash) history.replaceState(null, '', currentHash);
let guard: LeaveGuard | undefined;
let mounting = false;

async function route(file: File | null = null) {
  mounting = true;
  try {
    guard = undefined;
    window.dispatchEvent(new Event('paker:leave'));
    document.querySelectorAll('.imgbox').forEach((e) => e.remove());
    const next = app.cloneNode(false) as HTMLElement;
    app.replaceWith(next); app = next;
    const hash = currentHash.replace(/^#\/?/, '');
    if (hash.startsWith('dokumenty')) {
      const { mountWriter } = await import('./writer/writer');
      guard = await mountWriter(app, file);
    } else if (hash.startsWith('tabele')) {
      const { mountSheets } = await import('./sheets/sheetapp');
      guard = await mountSheets(app, file);
    } else if (hash.startsWith('prezentacje')) {
      const { mountSlides } = await import('./slides/slideapp');
      guard = await mountSlides(app, file);
    } else {
      (window as Window & {pakerZapiszPrace?: () => string}).pakerZapiszPrace = () => '#/';
      mountLauncher(app, (f, target) => { void navigate('#/' + target, f); });
    }
  } finally { mounting = false; }
}

const navigate = exclusive(async (hash: string, file: File | null = null, replace = false) => {
  if (mounting || (hash === currentHash && !file)) return;
  if (guard && !(await guard())) return;
  currentHash = hash;
  if (replace) history.replaceState(null, '', hash || '#/');
  else history.pushState(null, '', hash || '#/');
  await route(file);
});

window.addEventListener('hashchange', () => {
  const target = location.hash;
  if (target === currentHash) return;
  history.replaceState(null, '', currentHash || '#/');
  void navigate(target, null, true);
});
document.addEventListener('click', (e) => {
  if (!(e.target instanceof Element) || !e.target.closest('a.home')) return;
  e.preventDefault();
  void navigate('#/');
});

async function start() {
  if (Capacitor.getPlatform() === 'android') {
    await App.addListener('backButton', () => {
      if (mounting) return;
      if (closeSdkSettings(document)) return;
      const overlay = Array.from(document.querySelectorAll<HTMLElement>('.modal-bg, .m-sheet-bg')).pop();
      if (overlay) {
        const cancel = overlay.querySelector<HTMLElement>('[data-action=cancel], [data-x=cancel], [data-t=close]');
        if (cancel) cancel.click(); else { overlay.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); overlay.click(); }
        return;
      }
      if (closeEditorPopup(document)) return;
      if (document.querySelector('.show')) { document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })); return; }
      if (document.fullscreenElement) { void document.exitFullscreen(); return; }
      if (guard) void navigate('#/', null, true);
      else void App.exitApp();
    });
  }
  await route();
  returnKeptDraft();
  await initNativeOpen((file, target) => navigate('#/' + target, file),message=>toast(app,message));
}
void start();
