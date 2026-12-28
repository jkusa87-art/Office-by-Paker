/* Osobne wydanie 32-bitowe dla starszych Windows: Electron 22 to ostatni, który działa na Windows 7 i 8.1.
   Użycie: electron-builder --win dir --ia32 -c win7.cjs */
module.exports = Object.assign({}, require('./package.json').build, { electronVersion: '22.3.27', directories: { output: 'dist-win7' } });
