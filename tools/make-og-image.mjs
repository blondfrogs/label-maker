// Regenerates og-image.png from tools/og-image.html.
// Run from the repository root:  node tools/make-og-image.mjs
// Uses the Playwright already installed for the tests (PW_CHANNEL=chrome to use installed Chrome).
import { chromium } from '@playwright/test';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const browser = await chromium.launch({ channel: process.env.PW_CHANNEL || undefined });
const page = await browser.newPage({ viewport: { width: 1200, height: 630 }, deviceScaleFactor: 1 });
await page.goto(pathToFileURL(path.join(here, 'og-image.html')).href);
await page.screenshot({ path: path.join(here, '..', 'og-image.png') });
await browser.close();
console.log('wrote og-image.png');
