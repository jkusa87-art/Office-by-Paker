import { defineConfig } from 'vite';
export default defineConfig({
  build: { ssr: 'tools/cli.ts', outDir: 'tools/dist', emptyOutDir: true, target: 'node20', rollupOptions: { output: { entryFileNames: 'cli.mjs', format: 'es' } }, chunkSizeWarningLimit: 5000 },
  ssr: { noExternal: true, external: ['jsdom'] },
} as any);
