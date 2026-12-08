import vue from '@vitejs/plugin-vue';
import { defineConfig } from 'vite';
import { assetLicenses } from '../web-shared/vite/assetLicenses';
import { precache } from '../web-shared/vite/precache';
import { testFixtures } from '../web-shared/vite/testFixtures';

export default defineConfig({
  plugins: [vue(), testFixtures(), assetLicenses(), precache()],
  base: './',
  // The icons, manifest and service worker, shared with the React app.
  publicDir: '../web-shared/public',
  build: {
    target: 'es2020',
    sourcemap: true,
    chunkSizeWarningLimit: 2000,
    license: { fileName: 'THIRD-PARTY-LICENSES.md' },
  },
  // Listen on every interface so phones on the LAN can open the dev server.
  server: { host: true, port: 5182 },
  preview: { host: true, port: 4182 },
});
