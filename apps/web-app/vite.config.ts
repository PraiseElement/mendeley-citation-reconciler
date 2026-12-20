import path from 'node:path';
import { fileURLToPath } from 'node:url';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const appDir = path.dirname(fileURLToPath(import.meta.url));

const mendeleyTokenProxy = {
  '/api/mendeley-oauth-token': {
    target: 'https://api.mendeley.com',
    changeOrigin: true,
    rewrite: () => '/oauth/token',
  },
};

export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: {
      '@mcr/core': path.resolve(appDir, '../../packages/core/src/index.ts'),
      '@mcr/ui': path.resolve(appDir, '../../packages/ui/src/index.ts'),
    },
  },
  server: {
    port: 5173,
    strictPort: false,
    proxy: mendeleyTokenProxy,
  },
  build: {
    target: 'es2022',
    outDir: 'dist',
    rollupOptions: {
      input: {
        index: path.resolve(appDir, 'index.html'),
        oauthCallback: path.resolve(appDir, 'oauth-callback.html'),
      },
    },
  },
});
