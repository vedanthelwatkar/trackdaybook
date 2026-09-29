import { defineConfig, devices } from '@playwright/test'

// Browser tests run against `vite --mode mock`: fake Microsoft sign-in + in-browser fake Graph.
export default defineConfig({
  testDir: 'e2e',
  fullyParallel: true,
  reporter: [['list']],
  use: { baseURL: 'http://localhost:5175', trace: 'retain-on-failure' },
  webServer: {
    command: 'npx vite --mode mock --port 5175 --strictPort',
    url: 'http://localhost:5175',
    reuseExistingServer: false,
  },
  projects: [
    {
      name: 'mobile-320',
      use: { ...devices['iPhone SE'], browserName: 'chromium', viewport: { width: 320, height: 568 } },
    },
    // iPhone 15 viewport as a Home Screen app (no Safari chrome), rendered with Chromium's mobile emulation.
    {
      name: 'iphone',
      use: { ...devices['iPhone 15'], browserName: 'chromium', viewport: { width: 393, height: 852 } },
    },
    { name: 'desktop', use: { ...devices['Desktop Chrome'], viewport: { width: 1280, height: 800 } } },
  ],
})
