import { defineConfig } from '@playwright/test';

const target = process.env.LIGHTOFFICE_BROWSER || 'chrome';
const browser = ['firefox', 'webkit'].includes(target) ? { browserName: target } : { channel: target };

export default defineConfig({
  testDir: './tests',
  use: {
    baseURL: 'http://127.0.0.1:4173',
    ...browser,
  },
  webServer: {
    command: 'node node_modules/vite/bin/vite.js preview --host 127.0.0.1 --port 4173 --strictPort',
    url: 'http://127.0.0.1:4173',
    reuseExistingServer: true,
  },
});
