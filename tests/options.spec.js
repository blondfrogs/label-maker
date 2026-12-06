const { test, expect, csvFile, fillReturnAddress } = require('./helpers');

const CSV = 'Fullname,Address,City,State,Zip\nJohn Smith,123 Main St,New York,NY,10001\nJane Doe,456 Oak Ave,Boston,MA,02101\n';
const items = page => page.locator('#previewList .preview-item');

// Text the PDF code draws for the uploaded addresses: size, and gaps to the label's edges in inches
const drawnText = page => page.evaluate(async () => {
    const t = TEMPLATES[currentTemplate];
    const round = value => Math.round(value * 1000) / 1000;
    const ops = [];
    await generateLabelsPDF(previewAddresses, { drawOps: ops });
    return ops.filter(op => op.type === 'text').map(op => {
        const column = Math.floor((op.x - t.sideMargin) / t.hPitch);
        const labelLeft = t.sideMargin + column * t.hPitch;
        return { text: op.text, size: op.size, left: round(op.x - labelLeft), right: round(labelLeft + t.width - op.x - op.width) };
    });
});

test('the template, font, text position and text size are remembered between visits', async ({ page }) => {
    await page.selectOption('#templateSelect', '5163');
    await page.click('#moreOptions > summary');
    await page.selectOption('#globalFontSelect', 'times');
    await page.selectOption('#textPosition', 'left');
    await page.selectOption('#textSize', 'larger');

    await page.reload();
    await expect(page.locator('#templateSelect')).toHaveValue('5163');
    await expect(page.locator('#globalFontSelect')).toHaveValue('times');
    await expect(page.locator('#textPosition')).toHaveValue('left');
    await expect(page.locator('#textSize')).toHaveValue('larger');
    expect(await page.evaluate(() => [currentTemplate, getSelectedFont(), getTextPosition(), getTextSizeFactor()])).toEqual(['5163', 'times', 'left', 1.2]);
    await expect(page.locator('#returnTemplateInfo')).toContainText('5163');
});

test('an A4 template and a label-printer template are remembered too', async ({ page }) => {
    await page.click('#regionUK');
    await page.selectOption('#templateSelect', 'J8163');
    await page.reload();
    await expect(page.locator('#regionUK')).toHaveClass(/active/);
    await expect(page.locator('#templateSelect')).toHaveValue('J8163');

    await page.selectOption('#templateSelect', 'roll-dymo-30252');
    await page.reload();
    await expect(page.locator('#templateSelect')).toHaveValue('roll-dymo-30252');
    await expect(page.locator('#rollOptions')).toBeVisible();
    await expect(page.locator('#regionInfo')).toContainText('Label: 3.5" × 1.125"');
});

test('saved settings that no longer make sense are ignored', async ({ page }) => {
    await page.evaluate(() => localStorage.setItem('labelMakerSettings', JSON.stringify({ template: 'gone', font: 'comic', textPosition: 7, textSize: 'huge' })));
    await page.reload();
    await expect(page.locator('#templateSelect')).toHaveValue('8160');
    await expect(page.locator('#globalFontSelect')).toHaveValue('helvetica');
    await expect(page.locator('#textPosition')).toHaveValue('center');
    await expect(page.locator('#textSize')).toHaveValue('normal');
});

test('text size makes the text smaller or larger', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.selectOption('#templateSelect', '5163'); // a roomy 2" x 4" label
    await page.click('#moreOptions > summary');
    const sizeOf = async choice => {
        await page.selectOption('#textSize', choice);
        return Math.min(...(await drawnText(page)).map(item => item.size));
    };
    const normal = await sizeOf('normal');
    expect(await sizeOf('smaller')).toBeLessThan(normal);
    expect(await sizeOf('larger')).toBeGreaterThan(normal);
});

test('larger text still fits a small label', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City,State,Zip\nCurtis & Karianne Hutchingson,178 North 400 East Street Apartment 12,American Fork,UT,84003\n'));
    await page.click('#moreOptions > summary');
    await page.selectOption('#textSize', 'larger');
    const fits = await page.evaluate(async () => {
        const t = TEMPLATES[currentTemplate];
        const ops = [];
        await generateLabelsPDF(previewAddresses, { drawOps: ops });
        const text = ops.filter(op => op.type === 'text');
        return text.every(op => op.y < t.topMargin + t.height && op.x + op.width <= t.sideMargin + t.width - 0.12);
    });
    expect(fits).toBe(true);
});

test('each line can be centered on its own', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.click('#moreOptions > summary');
    await page.selectOption('#textPosition', 'center-lines');
    const lines = (await drawnText(page)).slice(0, 3);
    for (const line of lines) expect(Math.abs(line.left - line.right), line.text).toBeLessThan(0.005);
    expect(new Set(lines.map(line => line.left)).size).toBeGreaterThan(1); // lines of different length start at different places
});

test('the return label preview follows the text position and size', async ({ page }) => {
    await fillReturnAddress(page);
    await page.click('#moreOptions > summary');
    const box = async () => page.evaluate(() => {
        const text = document.getElementById('previewText');
        const label = document.getElementById('labelPreview').getBoundingClientRect();
        const rect = text.getBoundingClientRect();
        return { left: Math.round(rect.left - label.left), right: Math.round(label.right - rect.right), align: getComputedStyle(text).textAlign, size: parseFloat(getComputedStyle(text).fontSize) };
    });
    const centered = await box();
    expect(Math.abs(centered.left - centered.right)).toBeLessThanOrEqual(3);
    expect(centered.left).toBeGreaterThan(20);

    await page.selectOption('#textPosition', 'left');
    expect(await page.evaluate(() => document.getElementById('previewText').style.left)).toBe('12px'); // 1/8 inch at 96 pixels per inch

    await page.selectOption('#textPosition', 'center-lines');
    expect((await box()).align).toBe('center');

    await page.selectOption('#textSize', 'larger');
    expect((await box()).size).toBe(12);
});

test('duplicate addresses are flagged and can be removed', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(
        'Fullname,Address,City,State,Zip\n' +
        'John Smith,123 Main St,New York,NY,10001\n' +
        'Jane Doe,456 Oak Ave,Boston,MA,02101\n' +
        'john  smith,"123 Main St.",new york,ny,10001\n' +   // same as #1 apart from case, spacing and a full stop
        'Jane Doe,456 Oak Ave,Boston,MA,02101\n' +            // same as #2
        'Jane Doe,457 Oak Ave,Boston,MA,02101\n'));           // a different house: not a duplicate
    await expect(items(page)).toHaveCount(5);
    await expect(page.locator('#status')).toContainText('2 are duplicates');
    await expect(page.locator('#previewDuplicates')).toContainText('⚠ 2 duplicates');
    await expect(items(page).nth(2).locator('.preview-item-duplicate')).toHaveText('⚠ Same as address #1');
    await expect(items(page).nth(3).locator('.preview-item-duplicate')).toHaveText('⚠ Same as address #2');
    await expect(items(page).nth(4).locator('.preview-item-duplicate')).toHaveCount(0);
    await expect(items(page).nth(0).locator('.preview-item-duplicate')).toHaveCount(0);

    await page.click('#previewDuplicates button');
    await expect(items(page)).toHaveCount(3);
    await expect(page.locator('#status')).toContainText('Removed 2 duplicate addresses');
    await expect(page.locator('#previewDuplicates')).toBeHidden();
    await expect(page.locator('#sheetPreviewSummary')).toContainText('3 labels on 1 page');

    // The cleaned list is what is remembered
    await page.reload();
    await expect(items(page)).toHaveCount(3);
});

test('duplicates are flagged in the manual list too', async ({ page }) => {
    await page.click('#tab-manual');
    for (let i = 0; i < 2; i++) {
        for (const [key, value] of Object.entries({ First: 'Ann', Last: 'Lee', Address1: '1 Elm St', City: 'Provo', State: 'UT', PostalCode: '84601' })) {
            await page.fill('#manual' + key, value);
        }
        await page.click('#manualFormButton');
    }
    await expect(page.locator('#manualAddressesList .preview-item')).toHaveCount(2);
    await expect(page.locator('#manualDuplicates')).toContainText('⚠ 1 duplicate');
    await page.click('#manualDuplicates button');
    await expect(page.locator('#manualAddressesList .preview-item')).toHaveCount(1);
});
