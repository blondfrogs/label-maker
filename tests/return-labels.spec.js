const { test, expect, download, fillReturnAddress, csvFile } = require('./helpers');

const SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><script>window.__xss=1</script><circle cx="12" cy="12" r="10" fill="red"/></svg>';
// A red PNG twice as wide as it is tall, made in the browser
const redPng = async page => Buffer.from(await page.evaluate(() => {
    const canvas = document.createElement('canvas');
    canvas.width = 200;
    canvas.height = 100;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ff0000';
    ctx.fillRect(0, 0, 200, 100);
    return canvas.toDataURL('image/png').split(',')[1];
}), 'base64');

const openIconOptions = page => page.click('[data-click="toggleIconOptions"]');
const iconPixel = (page, x, y) => page.evaluate(async ([px, py]) => {
    const img = document.querySelector('#previewIconContent img');
    await img.decode();
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(img, 0, 0);
    return { size: img.naturalWidth, rgba: Array.from(ctx.getImageData(Math.floor(px * img.naturalWidth), Math.floor(py * img.naturalHeight), 1, 1).data) };
}, [x, y]);

test('preset icon and colour appear in the preview and the PDF', async ({ page }) => {
    await fillReturnAddress(page);
    await openIconOptions(page);
    await page.click('.icon-option[data-icon="heart"]');
    await expect(page.locator('.icon-option[data-icon="heart"]')).toHaveAttribute('aria-pressed', 'true');
    await page.click('[data-click="pickIconColor"][data-arg="#c41e3a"]');
    await expect(page.locator('#previewIconContent path')).toHaveAttribute('fill', '#c41e3a');
    await expect(page.locator('#iconColor')).toHaveValue('#c41e3a');

    const plain = await page.evaluate(async () => (await generateLabelsPDF([getReturnAddressFromForm()])).output('arraybuffer').byteLength);
    const pdf = await download(page, '#downloadButton');
    expect(pdf.name).toMatch(/return-labels\.pdf$/);
    expect(pdf.data.length).toBeGreaterThan(plain);
});

test('uploading an SVG shows it in the preview straight away', async ({ page }) => {
    await fillReturnAddress(page);
    await openIconOptions(page);
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('[data-click="chooseCustomIcon"]')]);
    await chooser.setFiles({ name: 'dot.svg', mimeType: 'image/svg+xml', buffer: Buffer.from(SVG) });

    await expect(page.locator('#previewIconContent img')).toBeVisible();
    await expect(page.locator('#customIconName')).toHaveText('dot.svg');
    const pixel = await iconPixel(page, 0.5, 0.5);
    expect(pixel.size).toBe(400);
    expect(pixel.rgba).toEqual([255, 0, 0, 255]);
    expect(await page.evaluate(() => window.__xss)).toBeUndefined();

    await page.click('#clearCustomIcon');
    await expect(page.locator('#previewIcon')).toBeHidden();
});

test('uploading a PNG keeps its proportions', async ({ page }) => {
    await fillReturnAddress(page);
    await openIconOptions(page);
    await page.setInputFiles('#customIconInput', { name: 'logo.png', mimeType: 'image/png', buffer: await redPng(page) });
    await expect(page.locator('#previewIconContent img')).toBeVisible();
    // A 2:1 image is centred with transparent bands above and below
    expect((await iconPixel(page, 0.5, 0.5)).rgba).toEqual([255, 0, 0, 255]);
    expect((await iconPixel(page, 0.5, 0.1)).rgba[3]).toBe(0);
    const pdf = await download(page, '#downloadButton');
    expect(pdf.data.subarray(0, 5).toString()).toBe('%PDF-');
});

test('a file that is not an image is refused', async ({ page }) => {
    await openIconOptionsOnReturnTab(page);
    await page.setInputFiles('#customIconInput', { name: 'notes.txt', mimeType: 'text/plain', buffer: Buffer.from('hello') });
    await expect(page.locator('#status')).toHaveClass(/error/);
    await expect(page.locator('#status')).toContainText('SVG, PNG or JPG');
    await expect(page.locator('#previewIcon')).toBeHidden();
});

async function openIconOptionsOnReturnTab(page) {
    await page.click('#tab-return');
    await openIconOptions(page);
}

test('the emoji picker loads from this site and selects an emoji', async ({ page }) => {
    await fillReturnAddress(page);
    await openIconOptions(page);
    await page.click('#emojiPickerToggle');
    await expect(page.locator('#emojiPickerToggle')).toHaveAttribute('aria-expanded', 'true');
    await page.locator('emoji-picker button.emoji[id^="emo-"]').first().click();
    await expect(page.locator('#previewIconContent')).not.toBeEmpty();
    await expect(page.locator('#emojiPickerToggle')).toHaveAttribute('aria-expanded', 'false');
    expect(await page.evaluate(() => selectedIcon)).toBe('emoji');
    const pdf = await download(page, '#downloadButton');
    expect(pdf.data.subarray(0, 5).toString()).toBe('%PDF-');
});

test('typed emoji are recognised by the text fallback', async ({ page }) => {
    expect(await page.evaluate(() => [firstEmoji('hi 🎄 there'), firstEmoji('❤️'), firstEmoji('🇨🇦'), firstEmoji('plain')]))
        .toEqual(['🎄', '❤️', '🇨🇦', '']);
});

// Names of the fonts referenced by a PDF
function pdfFontNames(data) {
    const names = new Set();
    for (const match of data.toString('latin1').matchAll(/\/BaseFont\s*\/([A-Za-z0-9+-]+)/g)) names.add(match[1]);
    return names;
}

test('plain addresses use the built-in PDF font', async ({ page }) => {
    await fillReturnAddress(page, { Last: 'Müller', Address1: '9 Rue de l\'Église' });
    const pdf = await download(page, '#downloadButton');
    expect([...pdfFontNames(pdf.data)].some(name => name.startsWith('DejaVu'))).toBe(false);
    await expect(page.locator('#status')).not.toContainText('Note:');
});

for (const [font, expected] of [['helvetica', 'DejaVuSans'], ['times', 'DejaVuSerif'], ['courier', 'DejaVuSansMono']]) {
    test(`addresses beyond Western European text embed a Unicode font (${font})`, async ({ page }) => {
        await fillReturnAddress(page, { First: 'Łukasz', Last: 'Żółć', Address1: 'ul. Świętokrzyska 5', City: 'Αθήνα Москва' });
        await page.click('#moreOptions > summary');
        await page.selectOption('#globalFontSelect', font);
        const pdf = await download(page, '#downloadButton');
        expect([...pdfFontNames(pdf.data)]).toContain(expected);
        expect(await page.evaluate(() => Object.keys(window.LABEL_MAKER_FONTS).sort())).toEqual([expected + '-Bold.ttf', expected + '.ttf']);
        await expect(page.locator('#status')).toContainText('Success');
        await expect(page.locator('#status')).not.toContainText('Note:');
    });
}

test('characters the font cannot print are reported', async ({ page }) => {
    await fillReturnAddress(page, { Last: '田中', City: 'Łódź' });
    await download(page, '#downloadButton');
    await expect(page.locator('#status')).toContainText('not available in the PDF font');
    await expect(page.locator('#status')).toContainText('田');
});

test('an icon chosen for return labels is not printed on other labels', async ({ page }) => {
    const sizes = () => page.evaluate(async () => {
        const size = async options => (await generateLabelsPDF(getPrintList(activeSource()), options)).output('arraybuffer').byteLength;
        return { without: await size({}), withIcon: await size({ withIcon: true }) };
    });
    // Images placed by the code that draws the preview for the tab that is showing
    const previewImages = () => page.evaluate(async () => {
        const ops = [];
        const source = activeSource();
        await generateLabelsPDF(getPrintList(source), { drawOps: ops, withIcon: source === 'return' && !showingSampleSheet(source) });
        return ops.filter(op => op.type === 'image').length;
    });

    await fillReturnAddress(page);
    await openIconOptions(page);
    await page.click('.icon-option[data-icon="heart"]');
    expect(await previewImages()).toBe(30);
    const returnPdf = await download(page, '#downloadButton');
    const returnSizes = await sizes();
    expect(returnPdf.data.length).toBe(returnSizes.withIcon);
    expect(returnSizes.withIcon).toBeGreaterThan(returnSizes.without);

    // Uploaded addresses: same icon still selected, but none on the labels
    await page.click('#tab-upload');
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City,State,Zip\nJane Doe,456 Oak Ave,Boston,MA,02101\n'));
    await expect(page.locator('#sheetPreviewSummary')).toContainText('1 label on 1 page');
    expect(await previewImages()).toBe(0);
    const uploadPdf = await download(page, '#downloadButton');
    expect(uploadPdf.data.length).toBe((await sizes()).without);
});
