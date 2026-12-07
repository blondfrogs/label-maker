const { test, expect, csvFile, fillReturnAddress, download } = require('./helpers');

const CSV = 'Fullname,Address,City,State,Zip\nJohn Smith,123 Main St,New York,NY,10001\nJane Doe,456 Oak Ave,Boston,MA,02101\n';
const items = page => page.locator('#previewList .preview-item');

// How much of the preview canvas is not white, and the colour at a point given in inches
const canvasInfo = (page, xInches, yInches) => page.evaluate(([x, y]) => {
    const canvas = document.getElementById('sheetPreviewCanvas');
    const ctx = canvas.getContext('2d');
    const data = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
    let dark = 0;
    for (let i = 0; i < data.length; i += 4) if (data[i] < 100 && data[i + 1] < 100 && data[i + 2] < 100) dark++;
    const scale = canvas.width / (currentRegion === 'US' ? 8.5 : 8.27);
    return { dark, width: canvas.width, height: canvas.height, pixel: Array.from(ctx.getImageData(Math.round(x * scale), Math.round(y * scale), 1, 1).data) };
}, [xInches, yInches]);

test('the page is laid out as three steps with one download button', async ({ page }) => {
    await expect(page.locator('.step-title')).toHaveText([/1\s*Add your addresses/, /2\s*Choose your labels/, /3\s*Check and download/]);
    await expect(page.locator('#downloadButton')).toBeDisabled();
    await expect(page.locator('#sheetPreviewEmpty')).toBeVisible();
    // Rarely needed options are tucked away until asked for
    await expect(page.locator('#skipLabels')).toBeHidden();
    await page.click('#moreOptions > summary');
    await expect(page.locator('#skipLabels')).toBeVisible();
    await expect(page.locator('#globalFontSelect')).toBeVisible();
    await expect(page.locator('select[id$="ontSelect"]')).toHaveCount(1); // one font picker only
});

test('identical templates are not listed twice', async ({ page }) => {
    const options = await page.locator('#templateSelect option').allTextContents();
    expect(options.filter(text => text.includes('5160'))).toHaveLength(1);
});

test('the sheet preview draws the labels and follows changes', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(page.locator('#sheetPreviewBody')).toBeVisible();
    await expect(page.locator('#downloadButton')).toBeEnabled();
    await expect(page.locator('#sheetPreviewSummary')).toContainText('2 labels on 1 page');
    await expect(page.locator('#sheetPreviewPager')).toBeHidden();

    const first = await canvasInfo(page, 0.3, 0.6);
    expect(first.width / first.height).toBeCloseTo(8.5 / 11, 2);
    expect(first.dark).toBeGreaterThan(200); // text has been drawn

    // Skipping positions shades them and moves the text along
    await page.click('#moreOptions > summary');
    await page.fill('#skipLabels', '4');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('2 labels on 1 page');
    await expect.poll(async () => (await canvasInfo(page, 0.3, 0.6)).pixel).toEqual([236, 239, 243, 255]);

    // A4 templates change the page shape
    await page.click('#regionUK');
    await expect.poll(async () => { const info = await canvasInfo(page, 0, 0); return info.width / info.height; }).toBeCloseTo(8.27 / 11.69, 2);
});

test('long lists can be paged through in the preview', async ({ page }) => {
    const rows = Array.from({ length: 35 }, (_, i) => `Person ${i + 1},${i + 1} Main St,Provo,UT,84601`).join('\n');
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City,State,Zip\n' + rows));
    await expect(page.locator('#sheetPreviewPage')).toHaveText('Page 1 of 2');
    await expect(page.locator('#sheetPreviewPrev')).toBeDisabled();
    const pageOne = (await canvasInfo(page, 0, 0)).dark;
    await page.click('#sheetPreviewNext');
    await expect(page.locator('#sheetPreviewPage')).toHaveText('Page 2 of 2');
    await expect(page.locator('#sheetPreviewNext')).toBeDisabled();
    await expect.poll(async () => (await canvasInfo(page, 0, 0)).dark).toBeLessThan(pageOne / 2); // 5 labels instead of 30
});

test('each tab previews its own labels', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(page.locator('#sheetPreviewBody')).toBeVisible();
    await page.click('#tab-manual');
    await expect(page.locator('#sheetPreviewEmpty')).toBeVisible();
    await expect(page.locator('#downloadButton')).toBeDisabled();

    await fillReturnAddress(page);
    await expect(page.locator('#sheetPreviewSummary')).toContainText('30 labels on 1 page');
});

test('recognised headings: the column panel is there but closed', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(page.locator('#columnMap')).toBeVisible();
    await expect(page.locator('#columnMapGrid')).toBeHidden();
    await page.click('#columnMap > summary');
    await expect(page.locator('#columnMap-fullname')).toHaveValue('0');
    await expect(page.locator('#columnMap-postalCode')).toHaveValue('4');
    await expect(page.locator('#columnMap-firstName')).toHaveValue('');
});

test('unrecognised headings: the guess is shown and can be corrected', async ({ page }) => {
    // Columns are in an unusual order with headings the app does not know
    await page.setInputFiles('#fileInput', csvFile('Where,Who,Place,Code\n456 Oak Ave,Jane Doe,Boston,02101\n'));
    await expect(page.locator('#columnMapNote')).toContainText('did not recognise');
    await expect(page.locator('#columnMapGrid')).toBeVisible(); // opened automatically
    await expect(items(page).first()).toContainText('456 Oak Ave'); // guessed: first column is the name
    await expect(page.locator('#columnMap-fullname + .column-map-example, #columnMap-fullname ~ .column-map-example')).toHaveText('e.g. 456 Oak Ave');

    await page.selectOption('#columnMap-fullname', '1');
    await page.selectOption('#columnMap-address1', '0');
    await expect(page.locator('#status')).toContainText('Now reading 1 address');
    const printed = await page.evaluate(() => {
        const f = formatAddressForLabel(previewAddresses[0]);
        return [f.fullname, f.addressLine1, f.location];
    });
    expect(printed).toEqual(['Jane Doe', '456 Oak Ave', 'Boston 02101']);

    // The correction survives a reload because the corrected addresses are what is saved
    await page.reload();
    await expect(items(page).first()).toContainText('Jane Doe');
    await expect(page.locator('#columnMap')).toBeHidden(); // the original file is no longer in memory
});

test('incomplete addresses are flagged', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(
        'First Name,Last Name,Address 1,City,State,Zip\nJane,Doe,456 Oak Ave,Boston,MA,02101\nAnn,Lee,,Provo,UT,\n,,9 Elm St,Ogden,UT,84401\n'));
    await expect(items(page)).toHaveCount(3);
    await expect(page.locator('#status')).toContainText('2 look incomplete');
    await expect(page.locator('#previewWarnings')).toHaveText('⚠ 2 incomplete');
    await expect(items(page).nth(0).locator('.preview-item-warning')).toHaveCount(0);
    await expect(items(page).nth(1).locator('.preview-item-warning')).toHaveText('⚠ Missing street address, ZIP code');
    await expect(items(page).nth(2).locator('.preview-item-warning')).toHaveText('⚠ Missing name');

    // Fixing one clears its flag
    await items(page).nth(2).locator('.btn-edit').click();
    await page.fill('#uploadEditFirst', 'Bo');
    await page.fill('#uploadEditLast', 'Li');
    await page.click('#uploadFormButton');
    await expect(page.locator('#previewWarnings')).toHaveText('⚠ 1 incomplete');
});

test('empty required fields are highlighted instead of a pop-up', async ({ page }) => {
    let dialogs = 0;
    page.on('dialog', dialog => { dialogs++; dialog.dismiss(); });

    await page.click('#tab-manual');
    await page.fill('#manualFirst', 'Ann');
    await page.click('#manualFormButton');
    await expect(page.locator('#status')).toContainText('highlighted fields');
    await expect(page.locator('#manualAddress1')).toHaveClass(/field-error/);
    await expect(page.locator('#manualAddress1')).toHaveAttribute('aria-invalid', 'true');
    await expect(page.locator('#manualAddress1')).toBeFocused();
    await expect(page.locator('#manualFirst')).not.toHaveClass(/field-error/);
    await expect(page.locator('#manualLast')).not.toHaveClass(/field-error/); // one name is enough
    await page.fill('#manualAddress1', '1 Elm St');
    await expect(page.locator('#manualAddress1')).not.toHaveClass(/field-error/);

    await page.click('#tab-return');
    await page.click('#downloadButton');
    await expect(page.locator('#returnLast')).toHaveClass(/field-error/);
    await expect(page.locator('#returnPostalCode')).toHaveClass(/field-error/);
    await expect(page.locator('#returnFirst')).not.toHaveClass(/field-error/); // optional
    expect(dialogs).toBe(0);
});

test('file format help is collapsed but the example files are one click away', async ({ page }) => {
    await expect(page.locator('[data-click="downloadExampleCSV"]')).toBeVisible();
    await expect(page.locator('#formatExample')).toBeHidden();
    await page.click('#formatHelp > summary');
    await expect(page.locator('#formatExample')).toContainText('First Name');
});

test('the status message stays inside the window wherever you are on the page', async ({ page }) => {
    await page.setViewportSize({ width: 1000, height: 700 });
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(page.locator('#status')).toContainText('Found 2 addresses');
    for (const scrollTo of [0, 600, 1200]) {
        await page.evaluate(y => window.scrollTo(0, y), scrollTo);
        await expect(page.locator('#status')).toBeInViewport({ ratio: 1 });
    }
});

test('a test sheet of sample addresses can be previewed and downloaded before adding any', async ({ page }) => {
    await expect(page.locator('#downloadButton')).toBeDisabled();
    await page.click('#showSampleSheet');
    await expect(page.locator('#sheetPreviewSummary')).toHaveText(/^Test sheet · 30 sample labels · Avery 8160/);
    await expect(page.locator('#sheetPreviewSample')).toBeVisible();
    await expect(page.locator('#downloadButton')).toHaveText('Download test sheet');
    expect((await canvasInfo(page, 0, 0)).dark).toBeGreaterThan(2000); // every label has text

    // It follows the template and paper size
    await page.selectOption('#templateSelect', '5163');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('10 sample labels');
    await page.click('#regionUK');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('21 sample labels');
    expect(await page.evaluate(() => getPrintList('upload')[0].city)).toBe('London');

    const pdf = await download(page, '#downloadButton');
    expect(pdf.name).toBe('J8160-test-sheet.pdf');
    await expect(page.locator('#status')).toContainText('test sheet of 21 sample labels');
    await expect(page.locator('#status')).toContainText('plain paper');
    expect(await page.evaluate(() => localStorage.getItem('labelMakerReturnAddress'))).toBeNull();

    // Real addresses take over as soon as there are some
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(page.locator('#sheetPreviewSummary')).toContainText('2 labels on 1 page');
    await expect(page.locator('#sheetPreviewSample')).toBeHidden();
    await expect(page.locator('#downloadButton')).toHaveText('Download PDF');

    // ...and it can be switched off again
    await page.click('#tab-manual');
    await expect(page.locator('#sheetPreviewSample')).toBeVisible();
    await page.click('[data-click="hideSampleSheet"]');
    await expect(page.locator('#sheetPreviewEmpty')).toBeVisible();
    await expect(page.locator('#downloadButton')).toBeDisabled();
});
