const { test, expect } = require('./helpers');

const SHEET_ID = '1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789abcdEFG';
const CSV = 'First Name,Last Name,Address 1,City,State,Zip\nJane,Doe,456 Oak Ave,Boston,MA,2101\nAnn,Lee,1 Elm St,Provo,UT,84601\n';

test('Google Sheets links are turned into the right download address', async ({ page }) => {
    const urls = await page.evaluate(id => [
        `https://docs.google.com/spreadsheets/d/${id}/edit?usp=sharing`,
        `https://docs.google.com/spreadsheets/d/${id}/edit#gid=987`,
        `https://docs.google.com/spreadsheets/d/${id}/edit?gid=42#gid=42`,
        `  https://docs.google.com/spreadsheets/u/0/d/${id}/edit  `,
        'https://docs.google.com/spreadsheets/d/e/2PACX-1vABCdef_123/pubhtml',
        'https://docs.google.com/spreadsheets/d/e/2PACX-1vABCdef_123/pubhtml?gid=5&single=true',
        `http://docs.google.com/spreadsheets/d/${id}/edit`,
        `https://docs.google.com.evil.example/spreadsheets/d/${id}/edit`,
        `https://evil.example/?u=https://docs.google.com/spreadsheets/d/${id}/edit`,
        'https://docs.google.com/document/d/abc/edit',
        'https://drive.google.com/file/d/abc/view',
        'not a link',
        ''
    ].map(googleSheetCsvUrl), SHEET_ID);

    expect(urls).toEqual([
        `https://docs.google.com/spreadsheets/d/${SHEET_ID}/export?format=csv`,
        `https://docs.google.com/spreadsheets/d/${SHEET_ID}/export?format=csv&gid=987`,
        `https://docs.google.com/spreadsheets/d/${SHEET_ID}/export?format=csv&gid=42`,
        `https://docs.google.com/spreadsheets/d/${SHEET_ID}/export?format=csv`,
        'https://docs.google.com/spreadsheets/d/e/2PACX-1vABCdef_123/pub?output=csv',
        'https://docs.google.com/spreadsheets/d/e/2PACX-1vABCdef_123/pub?output=csv&gid=5&single=true',
        null, null, null, null, null, null, null
    ]);
});

test('anything that is not a Google Sheets link is refused without a request', async ({ page }) => {
    await page.fill('#sheetLinkInput', 'https://example.com/addresses.csv');
    await page.click('#sheetLinkButton');
    await expect(page.locator('#status')).toHaveClass(/error/);
    await expect(page.locator('#status')).toContainText('does not look like a Google Sheets link');
    // The shared fixture fails this test if a request to example.com was attempted.
});

test.describe('with Google answering', () => {
    test.use({ allowedExternal: ['https://docs.google.com/'] });

    test('a shared sheet loads into the review list', async ({ page }) => {
        const requested = [];
        await page.route('https://docs.google.com/**', route => {
            requested.push(route.request().url());
            route.fulfill({ status: 200, contentType: 'text/csv; charset=utf-8', headers: { 'access-control-allow-origin': '*' }, body: CSV });
        });

        await page.fill('#sheetLinkInput', `https://docs.google.com/spreadsheets/d/${SHEET_ID}/edit?gid=7#gid=7`);
        await page.press('#sheetLinkInput', 'Enter');

        await expect(page.locator('#previewList .preview-item')).toHaveCount(2);
        await expect(page.locator('#previewList .preview-item').first()).toContainText('Boston, MA 02101');
        await expect(page.locator('#status')).toContainText('Found 2 addresses');
        expect(requested).toEqual([`https://docs.google.com/spreadsheets/d/${SHEET_ID}/export?format=csv&gid=7`]);
    });

    test('a private sheet (Google sends a sign-in page) explains how to share it', async ({ page }) => {
        await page.route('https://docs.google.com/**', route => route.fulfill({
            status: 200, contentType: 'text/html; charset=utf-8', headers: { 'access-control-allow-origin': '*' }, body: '<html>Sign in</html>'
        }));
        await page.fill('#sheetLinkInput', `https://docs.google.com/spreadsheets/d/${SHEET_ID}/edit`);
        await page.click('#sheetLinkButton');
        await expect(page.locator('#status')).toHaveClass(/error/);
        await expect(page.locator('#status')).toContainText('Anyone with the link');
        await expect(page.locator('#previewList .preview-item')).toHaveCount(0);
        await expect(page.locator('#sheetLinkButton')).toBeEnabled();
    });

    test('a failed download explains how to share the sheet', async ({ page }) => {
        await page.route('https://docs.google.com/**', route => route.abort());
        await page.fill('#sheetLinkInput', `https://docs.google.com/spreadsheets/d/${SHEET_ID}/edit`);
        await page.click('#sheetLinkButton');
        await expect(page.locator('#status')).toContainText('Anyone with the link');
    });
});

test('the security policy still blocks requests to other sites', async ({ page }) => {
    const result = await page.evaluate(() => fetch('https://example.com/data.csv').then(() => 'allowed', () => 'blocked'));
    expect(result).toBe('blocked');
});
