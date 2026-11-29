import { defineConfig, devices } from '@playwright/test';

export default defineConfig({
  testDir: './tests',
  outputDir: './test-results/browser',
  testMatch: '**/*.spec.ts',
  reporter: process.env.CI ? 'github' : 'list',
  timeout: 35_000,
  expect: { timeout: 8_000 },
  workers: 3,
  use: {
    baseURL: 'http://127.0.0.1:4180',
    viewport: { width: 1350, height: 920 },
    trace: 'retain-on-failure',
    screenshot: 'only-on-failure',
  },
  projects: [
    { name: 'chromium', use: { browserName: 'chromium' } },
    { name: 'firefox', use: { browserName: 'firefox' } },
    { name: 'webkit', use: { browserName: 'webkit' } },
    ...(process.env.QUIRE_EDGE ? [{ name: 'edge', use: { ...devices['Desktop Edge'], channel: 'msedge' } }] : []),
    ...(process.env.QUIRE_CHROME ? [{ name: 'chrome', use: { ...devices['Desktop Chrome'], channel: 'chrome' } }] : []),
  ],
  webServer: {
    command: 'npm run preview -- --port 4180 --strictPort --bypass-lock',
    url: 'http://127.0.0.1:4180',
    reuseExistingServer: !process.env.CI,
  },
});
