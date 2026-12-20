import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const appDir = path.dirname(fileURLToPath(import.meta.url));
const certDir = path.join(os.homedir(), '.office-addin-dev-certs');
const keyPath = path.join(certDir, 'localhost.key');
const certPath = path.join(certDir, 'localhost.crt');
const httpsConfig =
  fs.existsSync(keyPath) && fs.existsSync(certPath)
    ? {
        key: fs.readFileSync(keyPath),
        cert: fs.readFileSync(certPath),
      }
    : undefined;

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
    port: 3001,
    strictPort: true,
    https: httpsConfig,
    proxy: mendeleyTokenProxy,
  },
  preview: {
    port: 3001,
    strictPort: true,
    https: httpsConfig,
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
