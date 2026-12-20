import { defineConfig } from 'vite';
export default defineConfig({
  base: './',
  build: { target: ['chrome90', 'firefox90', 'safari15'], chunkSizeWarningLimit: 1500 },
  test: { environment: 'jsdom', include: ['tests/**/*.test.ts'], setupFiles: ['tests/setup.ts'] },
} as any);
