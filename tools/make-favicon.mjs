// Regenerates favicon.png and apple-touch-icon.png from favicon.svg.
// Run from the repository root:  node tools/make-favicon.mjs
// Uses the Playwright already installed for the tests (PW_CHANNEL=chrome to use installed Chrome).
import { chromium } from '@playwright/test';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const svg = fs.readFileSync(path.join(root, 'favicon.svg'), 'utf8');
const browser = await chromium.launch({ channel: process.env.PW_CHANNEL || undefined });
for (const [file, size] of [['favicon.png', 192], ['apple-touch-icon.png', 180]]) {
    const page = await browser.newPage({ viewport: { width: size, height: size }, deviceScaleFactor: 1 });
    await page.setContent(`<style>html,body{margin:0}svg{display:block;width:${size}px;height:${size}px}</style>${svg}`);
    await page.screenshot({ path: path.join(root, file), omitBackground: true });
    await page.close();
    console.log('wrote', file);
}
await browser.close();
