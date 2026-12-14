// Kopiuje zbudowaną aplikację webową (../dist) do app/, żeby trafiła do paczki.
const fs = require('fs'), path = require('path');
const src = path.join(__dirname, '..', 'dist'), dst = path.join(__dirname, 'app');
if (!fs.existsSync(src)) { console.error('Brak ../dist – uruchom najpierw: npm run build w katalogu głównym'); process.exit(1); }
fs.rmSync(dst, { recursive: true, force: true });
fs.cpSync(src, dst, { recursive: true });
console.log('Zsynchronizowano aplikację webową.');
