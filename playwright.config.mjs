import {defineConfig} from '@playwright/test';
export default defineConfig({
  testDir: 'tests',
  testMatch: '*.test.mjs',
  timeout: 60000,
  workers: 2,
  reporter: 'line',
  use: {channel: 'chrome', acceptDownloads: true, viewport: {width: 1280, height: 900}},
});
