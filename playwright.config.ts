import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: './e2e',
  timeout: 30_000,
  fullyParallel: false,
  workers: 1,
  retries: 0,
  reporter: [['list']],
  use: {
    baseURL: 'http://127.0.0.1:8123',
    channel: 'msedge',
    headless: true,
    viewport: { width: 1440, height: 900 },
  },
  webServer: {
    command: 'python web_api_server.py 8123 127.0.0.1',
    url: 'http://127.0.0.1:8123/api/health',
    reuseExistingServer: false,
    timeout: 30_000,
  },
});
