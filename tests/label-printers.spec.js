const { test, expect, download, csvFile, fillReturnAddress } = require('./helpers');

const CSV = 'Fullname,Address,City,State,Zip\nJohn Smith,123 Main St,New York,NY,10001\nJane Doe,456 Oak Ave,Boston,MA,02101\n';

// Page count and the size of each page (in inches) of the PDF the app would make right now
const pdfPages = page => page.evaluate(async () => {
    const pdf = await generateLabelsPDF(getPrintList(activeSource()));
    const sizes = [];
    for (let i = 1; i <= pdf.getNumberOfPages(); i++) {
        pdf.setPage(i);
        sizes.push([pdf.internal.pageSize.getWidth(), pdf.internal.pageSize.getHeight()].map(v => Math.round(v * 1000) / 1000));
    }
    return sizes;
});

// Media boxes written in a PDF file, in points
const mediaBoxes = data => [...data.toString('latin1').matchAll(/\/MediaBox\s*\[\s*([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+([\d.]+)\s*\]/g)]
    .map(match => [Number(match[3]) - Number(match[1]), Number(match[4]) - Number(match[2])].map(Math.round));

test('label printers are listed separately from sheets', async ({ page }) => {
    const groups = await page.locator('#templateSelect optgroup').evaluateAll(list => list.map(group => [group.label, group.children.length]));
    expect(groups[0][0]).toBe('Label sheets (US Letter)');
    expect(groups[1][0]).toBe('Label printers (one label per page)');
    expect(groups[1][1]).toBeGreaterThanOrEqual(10);
    await expect(page.locator('#rollOptions')).toBeHidden();
});

test('a label printer template makes one label-sized page per address', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.selectOption('#templateSelect', 'roll-dymo-30857');

    await expect(page.locator('#rollOptions')).toBeVisible();
    await expect(page.locator('#rollCustomSize')).toBeHidden();
    await expect(page.locator('#regionInfo')).toHaveText('Label: 4" × 2.25", one per page');
    await expect(page.locator('#regionLabel')).toHaveText('Address style:');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('2 labels, one per page');
    await expect(page.locator('#sheetPreviewPage')).toHaveText('Label 1 of 2');
    await expect(page.locator('.instructions')).toContainText('choose your label (4" × 2.25") as the paper size');

    // The preview canvas has the label's shape
    await expect.poll(() => page.evaluate(() => { const c = document.getElementById('sheetPreviewCanvas'); return Math.round(c.width / c.height * 100) / 100; })).toBe(1.78);

    expect(await pdfPages(page)).toEqual([[4, 2.25], [4, 2.25]]);
    const pdf = await download(page, '#downloadButton');
    expect(pdf.name).toBe('roll-dymo-30857-labels.pdf');
    expect(mediaBoxes(pdf.data)).toEqual([[288, 162], [288, 162]]); // 4in x 2.25in in points
    await expect(page.locator('#status')).toContainText('2 labels (one per page)');
    await expect(page.locator('#status')).toContainText('paper size in the print dialog');
});

test('sheet-only options are hidden and copies multiply the labels', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.click('#moreOptions > summary');
    await page.fill('#skipLabels', '3');
    await page.selectOption('#templateSelect', 'roll-dymo-30252');
    await expect(page.locator('.skip-labels-section')).toBeHidden();
    expect((await pdfPages(page)).length).toBe(2); // the skip count is ignored

    await page.fill('#rollCopies', '3');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('6 labels, one per page');
    const order = await page.evaluate(() => getPrintList('upload').map(a => a.lastName));
    expect(order).toEqual(['Smith', 'Smith', 'Smith', 'Doe', 'Doe', 'Doe']);
    expect(await pdfPages(page)).toEqual(Array(6).fill([3.5, 1.125]));

    // Back on a sheet, copies no longer apply. Skip Labels is available again,
    // starting from 0 (a label printer has nothing to skip, so it was reset).
    await page.selectOption('#templateSelect', '8160');
    await expect(page.locator('.skip-labels-section')).toBeVisible();
    await expect(page.locator('#skipLabels')).toHaveValue('0');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('2 labels on 1 page');
    expect(await page.evaluate(() => getPrintList('upload').length)).toBe(2);
});

test('portrait labels such as 4 x 6 keep their shape', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.selectOption('#templateSelect', 'roll-4x6');
    expect(await pdfPages(page)).toEqual([[4, 6], [4, 6]]);
    const pdf = await download(page, '#downloadButton');
    expect(mediaBoxes(pdf.data)).toEqual([[288, 432], [288, 432]]);
});

test('a custom label size can be typed in inches or millimetres and is remembered', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.selectOption('#templateSelect', 'roll-custom');
    await expect(page.locator('#rollCustomSize')).toBeVisible();
    expect(await pdfPages(page)).toEqual([[4, 2.25], [4, 2.25]]); // the default

    await page.fill('#rollWidth', '3');
    await page.fill('#rollHeight', '1.5');
    await expect(page.locator('#regionInfo')).toHaveText('Label: 3" × 1.5", one per page');
    await expect(page.locator('#templateSelect option:checked')).toHaveText('Custom size (3" × 1.5")');
    expect(await pdfPages(page)).toEqual([[3, 1.5], [3, 1.5]]);

    await page.selectOption('#rollUnit', 'mm');
    await page.fill('#rollWidth', '89');
    await page.fill('#rollHeight', '36');
    expect(await pdfPages(page)).toEqual([[3.504, 1.417], [3.504, 1.417]]);

    // Emptying a box does not break anything; the last good size is kept
    await page.fill('#rollWidth', '');
    expect(await pdfPages(page)).toEqual([[3.504, 1.417], [3.504, 1.417]]);

    await page.reload();
    await expect(page.locator('#rollWidth')).toHaveValue('89');
    await expect(page.locator('#rollUnit')).toHaveValue('mm');
    await page.selectOption('#templateSelect', 'roll-custom');
    expect(await pdfPages(page)).toEqual([[3.504, 1.417]].concat([[3.504, 1.417]]));
});

test('return address labels on a label printer use the copies count', async ({ page }) => {
    await fillReturnAddress(page);
    await page.selectOption('#templateSelect', 'roll-dymo-30330');
    await expect(page.locator('#returnTemplateInfo')).toContainText('1 label');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('1 label, one per page');
    await page.fill('#rollCopies', '25');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('25 labels, one per page');
    expect(await pdfPages(page)).toEqual(Array(25).fill([2, 0.75]));
});

test('the label printer choice survives switching address style, and the test sheet works', async ({ page }) => {
    await page.selectOption('#templateSelect', 'roll-brother-dk1202');
    await page.click('#regionUK');
    await expect(page.locator('#templateSelect')).toHaveValue('roll-brother-dk1202');
    await expect(page.locator('#templateSelect optgroup').first()).toHaveAttribute('label', 'Label sheets (A4)');

    await page.click('#showSampleSheet');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('3 sample labels');
    expect(await pdfPages(page)).toEqual(Array(3).fill([3.94, 2.44]));
    expect(await page.evaluate(() => getPrintList('upload')[0].city)).toBe('London');
});

test('bigger label-printer labels use bigger text, and long addresses still fit', async ({ page }) => {
    const sizes = async key => page.evaluate(async key => {
        currentTemplate = key;
        const ops = [];
        const long = { title: '', firstName: 'Christopher', lastName: 'Martinez-Hernandez', suffix: '', address1: '12345 West Mountain View Boulevard', address2: 'Apartment 1204', address2SameLine: false, city: 'Salt Lake City', state: 'UT', postalCode: '84101', country: '' };
        const pdf = await generateLabelsPDF([long], { drawOps: ops });
        const text = ops.filter(op => op.type === 'text');
        return { size: Math.min(...text.map(op => op.size)), lowest: Math.max(...text.map(op => op.y)), height: pdf.internal.pageSize.getHeight() };
    }, key);

    const small = await sizes('roll-dymo-30252');
    const medium = await sizes('roll-dymo-30857');
    const large = await sizes('roll-4x6');
    expect(medium.size).toBeGreaterThan(small.size);
    expect(large.size).toBeGreaterThan(medium.size);
    for (const result of [small, medium, large]) expect(result.lowest).toBeLessThan(result.height); // nothing runs off the label
});
