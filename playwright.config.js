// Browser tests. Run with `npm test` (after `npm install` and
// `npx playwright install chromium`). To use an installed Chrome instead of
// downloading a browser, run `PW_CHANNEL=chrome npm test`.
const { defineConfig } = require('@playwright/test');

module.exports = defineConfig({
    testDir: 'tests',
    timeout: 30000,
    fullyParallel: true,
    reporter: process.env.CI ? 'github' : 'list',
    use: {
        baseURL: 'http://127.0.0.1:8765',
        channel: process.env.PW_CHANNEL || undefined
    },
    webServer: {
        command: 'node tests/serve.mjs',
        url: 'http://127.0.0.1:8765',
        reuseExistingServer: !process.env.CI
    }
});
