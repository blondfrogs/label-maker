const base = require('@playwright/test');
const fs = require('node:fs');

// Every test gets a page that has loaded the app, fails on any uncaught page
// error, and fails if the page asks any other server for anything (apart from
// address prefixes a test explicitly allows with test.use({ allowedExternal })).
exports.test = base.test.extend({
    allowedExternal: [[], { option: true }],
    page: async ({ page, allowedExternal }, use) => {
        const problems = [];
        page.on('pageerror', error => problems.push('page error: ' + error.message));
        page.on('request', request => {
            const url = request.url();
            const allowed = ['http://127.0.0.1:8765/', ...allowedExternal];
            if (/^https?:/.test(url) && !allowed.some(prefix => url.startsWith(prefix))) {
                problems.push('external request: ' + url);
            }
        });
        await page.goto('/');
        await use(page);
        base.expect(problems).toEqual([]);
    }
});
exports.expect = base.expect;

// Click something that starts a download and return the downloaded bytes
exports.download = async (page, selector) => {
    const [download] = await Promise.all([page.waitForEvent('download'), page.click(selector)]);
    return { name: download.suggestedFilename(), data: fs.readFileSync(await download.path()) };
};

exports.csvFile = (text, name = 'addresses.csv') => ({ name, mimeType: 'text/csv', buffer: Buffer.from(text) });

exports.fillReturnAddress = async (page, values = {}) => {
    await page.click('#tab-return');
    const fields = { Last: 'Smith Family', Address1: '9 Oak Rd', City: 'Ogden', State: 'UT', PostalCode: '84401', ...values };
    for (const [key, value] of Object.entries(fields)) await page.fill('#return' + key, value);
};
