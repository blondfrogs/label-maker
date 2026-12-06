const { test, expect, csvFile } = require('./helpers');

test('libraries are loaded from this site', async ({ page }) => {
    const versions = await page.evaluate(() => [window.jspdf.jsPDF.version, window.XLSX.version]);
    expect(versions).toEqual(['4.2.1', '0.20.3']);
    await page.waitForFunction(() => !!customElements.get('emoji-picker'));
    // The shared fixture fails this test if anything was requested from another server.
});

test('the content security policy blocks injected inline script', async ({ page }) => {
    const ran = await page.evaluate(async () => {
        const holder = document.createElement('div');
        holder.innerHTML = '<img src="data:," onerror="window.__inline = 1">';
        document.body.appendChild(holder);
        await new Promise(resolve => setTimeout(resolve, 300));
        return window.__inline;
    });
    expect(ran).toBeUndefined();
});

test('the page describes itself to search engines and AI assistants', async ({ page }) => {
    const description = await page.getAttribute('meta[name="description"]', 'content');
    expect(description.length).toBeGreaterThan(80);
    expect(description.length).toBeLessThanOrEqual(200);
    expect(await page.getAttribute('meta[property="og:description"]', 'content')).toBe(description);

    const data = JSON.parse(await page.textContent('script[type="application/ld+json"]'));
    expect(data['@type']).toBe('WebApplication');
    expect(data.description).toBe(description);

    // Search basics: a title that fits in a search result, icons, a sitemap, and real text
    const title = await page.title();
    expect(title).toContain('Address Label Maker');
    expect(title.length).toBeLessThanOrEqual(60);
    for (const [selector, type] of [['link[rel="icon"][type="image/svg+xml"]', 'image/svg+xml'], ['link[rel="icon"][type="image/png"]', 'image/png'], ['link[rel="apple-touch-icon"]', 'image/png']]) {
        const icon = await page.request.get(new URL(await page.getAttribute(selector, 'href'), page.url()).toString());
        expect(icon.headers()['content-type'], selector).toBe(type);
    }
    const sitemap = await (await page.request.get(new URL('sitemap.xml', page.url()).toString())).text();
    expect(sitemap).toContain(`<loc>${await page.getAttribute('link[rel="canonical"]', 'href')}</loc>`);
    expect(await page.locator('.faq details').count()).toBeGreaterThanOrEqual(6);
    await page.click('.faq details:nth-of-type(3) summary');
    await expect(page.locator('.faq details:nth-of-type(3) p')).toContainText('Avery 8160 and 5160');

    // The share image is a 1200 x 630 PNG in this repository, referenced by its public address
    const image = await page.getAttribute('meta[property="og:image"]', 'content');
    expect(image).toBe('https://blondfrogs.github.io/label-maker/og-image.png');
    expect(await page.getAttribute('meta[name="twitter:image"]', 'content')).toBe(image);
    const picture = await page.request.get(new URL('og-image.png', page.url()).toString());
    expect(picture.headers()['content-type']).toBe('image/png');
    const bytes = await picture.body();
    expect([bytes.readUInt32BE(16), bytes.readUInt32BE(20)]).toEqual([1200, 630]);

    // llms.txt is served, linked from the page, and lists every label template the app offers
    const href = await page.getAttribute('link[rel="alternate"][type="text/plain"]', 'href');
    const response = await page.request.get(new URL(href, page.url()).toString());
    expect(response.ok()).toBe(true);
    const text = await response.text();
    const templates = await page.evaluate(() => [...Object.keys(US_TEMPLATES), ...Object.keys(UK_TEMPLATES)]);
    expect(templates.length).toBeGreaterThan(10);
    for (const template of templates) expect(text, `llms.txt mentions ${template}`).toContain(template);
});

test('the footer shows the current year', async ({ page }) => {
    await expect(page.locator('#copyrightYear')).toHaveText(String(new Date().getFullYear()));
});

test('the page shows when it was last updated', async ({ page }) => {
    const expected = await page.evaluate(() => new Date(document.lastModified).toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' }));
    await expect(page.locator('#updatedAt')).toBeVisible();
    await expect(page.locator('#updatedAtDate')).toHaveText(expected);
    const box = await page.locator('#updatedAt').boundingBox();
    const heading = await page.locator('h1').boundingBox();
    expect(box.x).toBeGreaterThan(heading.x + 300); // on the right of the heading
});

test('tabs work with the arrow keys and expose their state', async ({ page }) => {
    await page.focus('#tab-upload');
    await page.keyboard.press('ArrowRight');
    await expect(page.locator('#tab-manual')).toBeFocused();
    await expect(page.locator('#tab-manual')).toHaveAttribute('aria-selected', 'true');
    await expect(page.locator('#tab-upload')).toHaveAttribute('aria-selected', 'false');
    await expect(page.locator('#manualSection')).toBeVisible();
    await expect(page.locator('#uploadSection')).toBeHidden();
    await page.keyboard.press('End');
    await expect(page.locator('#returnSection')).toBeVisible();
    await page.keyboard.press('ArrowRight');
    await expect(page.locator('#uploadSection')).toBeVisible();
});

test('icon options open from the keyboard', async ({ page }) => {
    await page.click('#tab-return');
    await page.focus('.icon-options-header');
    await page.keyboard.press('Enter');
    await expect(page.locator('#iconOptionsContent')).toBeVisible();
    await expect(page.locator('.icon-options-header')).toHaveAttribute('aria-expanded', 'true');
    await page.focus('.icon-option[data-icon="star"]');
    await page.keyboard.press(' ');
    await expect(page.locator('.icon-option[data-icon="star"]')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.locator('#previewIcon')).toBeVisible();
});

test('a status message does not follow you to another tab', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City,State,Zip\nJane Doe,456 Oak Ave,Boston,MA,02101\n'));
    await expect(page.locator('#status')).toBeVisible();
    await page.click('#tab-upload'); // clicking the current tab changes nothing
    await expect(page.locator('#status')).toBeVisible();
    await page.click('#tab-return');
    await expect(page.locator('#status')).toBeHidden();
});

test('saved addresses come back after a reload and can be forgotten', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City,State,Zip\nJane Doe,456 Oak Ave,Boston,MA,02101\n'));
    await page.click('#tab-manual');
    for (const [key, value] of Object.entries({ First: 'Ann', Last: 'Lee', Address1: '1 Elm St', City: 'Provo', State: 'UT', PostalCode: '84601' })) {
        await page.fill('#manual' + key, value);
    }
    await page.click('#manualFormButton');
    await page.click('#tab-return');
    await page.fill('#returnLast', 'Smith Family');
    await page.fill('#returnAddress1', '9 Oak Rd');
    await page.fill('#returnCity', 'Ogden');
    await page.fill('#returnState', 'UT');
    await page.fill('#returnPostalCode', '84401');
    await page.click('#downloadButton');

    await page.reload();
    await expect(page.locator('#previewList .preview-item')).toHaveCount(1);
    await expect(page.locator('#returnLast')).toHaveValue('Smith Family');

    page.once('dialog', dialog => dialog.accept());
    await page.click('[data-click="forgetSavedData"]');
    await expect(page.locator('#status')).toContainText('removed from this browser');
    await expect(page.locator('#previewList .preview-item')).toHaveCount(0);
    await expect(page.locator('#returnLast')).toHaveValue('');
    expect(await page.evaluate(() => Object.keys(localStorage).filter(key => /Address/.test(key)))).toEqual([]);

    await page.reload();
    await expect(page.locator('#previewList .preview-item')).toHaveCount(0);
    await page.click('#tab-manual');
    await expect(page.locator('#manualAddressesList .preview-item')).toHaveCount(0);
});
