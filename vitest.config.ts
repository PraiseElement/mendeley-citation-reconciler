import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vitest/config';

const rootDir = path.dirname(fileURLToPath(import.meta.url));

export default defineConfig({
  resolve: {
    alias: {
      '@mcr/core': path.resolve(rootDir, 'packages/core/src/index.ts'),
      '@mcr/ui': path.resolve(rootDir, 'packages/ui/src/index.ts'),
    },
  },
  test: {
    globals: false,
    testTimeout: 15_000,
  },
});
