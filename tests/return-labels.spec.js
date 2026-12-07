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

// Where the PDF code puts the icon and text on the first label, in inches from that label's top left corner
const iconLayout = page => page.evaluate(async () => {
    const t = TEMPLATES[currentTemplate];
    const round = value => Math.round(value * 1000) / 1000;
    const ops = [];
    await generateLabelsPDF([getReturnAddressFromForm()], { drawOps: ops, withIcon: true });
    const place = op => ({ x: round(op.x - t.sideMargin), y: round(op.y - t.topMargin), width: round(op.width), height: round(op.height || 0) });
    return { label: { width: t.width, height: t.height }, images: ops.filter(op => op.type === 'image').map(place), text: ops.filter(op => op.type === 'text').map(place) };
});

// The same icon as the single-label preview shows it, converted to inches
const previewIconBox = page => page.evaluate(() => {
    const round = value => Math.round(value * 1000) / 1000;
    const icon = document.getElementById('previewIcon');
    return { x: round(parseFloat(icon.style.left) / 96), y: round(parseFloat(icon.style.top) / 96), width: round(parseFloat(icon.style.width) / 96), height: round(parseFloat(icon.style.height) / 96) };
});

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
    expect(pixel.size).toBe(600);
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
    // A 2:1 image stays 2:1: no square box with empty bands around it
    expect((await iconPixel(page, 0.5, 0.5)).rgba).toEqual([255, 0, 0, 255]);
    expect((await iconPixel(page, 0.5, 0.05)).rgba).toEqual([255, 0, 0, 255]);
    const shape = await page.evaluate(() => {
        const img = document.querySelector('#previewIconContent img');
        const box = document.getElementById('previewIcon').getBoundingClientRect();
        return [img.naturalWidth / img.naturalHeight, Math.round(box.width / box.height * 100) / 100];
    });
    expect(shape).toEqual([2, 2]);
    expect((await iconLayout(page)).images.every(image => Math.abs(image.width / image.height - 2) < 0.01)).toBe(true);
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

test('the icon is printed where the preview shows it, centred beside the text with a gap', async ({ page }) => {
    await fillReturnAddress(page);
    await openIconOptions(page);
    await page.click('.icon-option[data-icon="star"]');

    for (const side of ['left', 'right']) {
        await page.selectOption('#iconPosition', side);
        const layout = await iconLayout(page);
        const icon = layout.images[0];
        const preview = await previewIconBox(page);
        // Same place and size as the preview
        for (const key of ['x', 'y', 'width', 'height']) expect(Math.abs(icon[key] - preview[key]), `${side} ${key}`).toBeLessThan(0.006);
        // Vertically centred on the label
        expect(Math.abs(icon.y + icon.height / 2 - layout.label.height / 2), side).toBeLessThan(0.002);
        // A gap between icon and text, on whichever side the icon is
        const gaps = layout.text.map(line => (side === 'left' ? line.x - (icon.x + icon.width) : icon.x - (line.x + line.width)));
        expect(Math.min(...gaps), side).toBeGreaterThanOrEqual(0.08);
    }
});

test('the size slider makes the icon bigger, within limits', async ({ page }) => {
    await fillReturnAddress(page);
    await openIconOptions(page);
    await page.click('.icon-option[data-icon="star"]');
    const normal = (await iconLayout(page)).images[0];

    await page.fill('#iconSizeSlider', '150');
    await expect(page.locator('#iconSizeValue')).toHaveText('150%');
    const bigger = (await iconLayout(page)).images[0];
    expect(bigger.width).toBeCloseTo(normal.width * 1.5, 2);
    expect((await previewIconBox(page)).width).toBeCloseTo(bigger.width, 2);

    // At the largest setting it still fits inside the label and leaves room for the text
    await page.fill('#iconSizeSlider', '250');
    const layout = await iconLayout(page);
    const largest = layout.images[0];
    expect(largest.height).toBeLessThanOrEqual(layout.label.height - 0.12 + 0.001);
    expect(largest.width).toBeLessThanOrEqual(layout.label.width * 0.45 + 0.001);
    expect(largest.y).toBeGreaterThanOrEqual(0.06 - 0.001);
    expect(layout.text.every(line => line.x + line.width <= layout.label.width - 0.12)).toBe(true);

    await page.fill('#iconSizeSlider', '50');
    expect((await iconLayout(page)).images[0].width).toBeCloseTo(normal.width * 0.5, 2);
});

test('the icon, its colour, size and position are remembered between visits', async ({ page }) => {
    await fillReturnAddress(page);
    await download(page, '#downloadButton'); // saves the return address
    await openIconOptions(page);
    await page.click('.icon-option[data-icon="heart"]');
    await page.click('[data-click="pickIconColor"][data-arg="#c41e3a"]');
    await page.fill('#iconSizeSlider', '130');
    await page.selectOption('#iconPosition', 'right');
    const before = await iconLayout(page);
    await page.waitForTimeout(500); // the save is slightly delayed

    await page.reload();
    await page.click('#tab-return');
    await expect(page.locator('#previewIcon')).toBeVisible();
    await expect(page.locator('#previewIconContent path')).toHaveAttribute('fill', '#c41e3a');
    await expect(page.locator('.icon-option[data-icon="heart"]')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.locator('#iconSizeSlider')).toHaveValue('130');
    await expect(page.locator('#iconPosition')).toHaveValue('right');
    expect((await iconLayout(page)).images).toEqual(before.images);
});

test('an uploaded image and a dragged position are remembered, and forgetting removes them', async ({ page }) => {
    await fillReturnAddress(page);
    await download(page, '#downloadButton');
    await openIconOptions(page);
    await page.setInputFiles('#customIconInput', { name: 'logo.png', mimeType: 'image/png', buffer: await redPng(page) });
    await expect(page.locator('#previewIconContent img')).toBeVisible();

    // Drag the image towards the top right corner
    await page.locator('#labelPreview').scrollIntoViewIfNeeded();
    const box = await page.locator('#previewIcon').boundingBox();
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + 150, box.y - 20, { steps: 5 });
    await page.mouse.up();
    const before = await iconLayout(page);
    expect(before.images[0].x).toBeGreaterThan(1);
    await page.waitForTimeout(500);

    await page.reload();
    await page.click('#tab-return');
    await expect(page.locator('#previewIconContent img')).toBeVisible();
    await expect(page.locator('#customIconName')).toHaveText('logo.png');
    expect((await iconLayout(page)).images).toEqual(before.images);

    page.once('dialog', dialog => dialog.accept());
    await page.click('[data-click="forgetSavedData"]');
    await expect(page.locator('#status')).toContainText('removed from this browser');
    await page.waitForTimeout(500);
    // Nothing of the image is left in storage (only "no icon" defaults may be saved again)
    const stored = await page.evaluate(() => JSON.parse(localStorage.getItem('labelMakerReturnIcon') || '{"icon":"none","image":null}'));
    expect([stored.icon, stored.image]).toEqual(['none', null]);
    await page.reload();
    await page.click('#tab-return');
    await expect(page.locator('#previewIcon')).toBeHidden();
});

test('an emoji is remembered, and a damaged saved icon is ignored', async ({ page }) => {
    await fillReturnAddress(page);
    await openIconOptions(page);
    await page.evaluate(() => selectEmoji('🎄'));
    await page.waitForTimeout(500);
    await page.reload();
    expect(await page.evaluate(() => [selectedIcon, currentEmoji])).toEqual(['emoji', '🎄']);

    await page.evaluate(() => localStorage.setItem('labelMakerReturnIcon', JSON.stringify({ icon: 'custom', image: 'javascript:alert(1)', color: 'red', size: 99, x: 7, customPosition: true })));
    await page.reload();
    expect(await page.evaluate(() => [selectedIcon, customIconData, iconColor, iconSizeFactor, useCustomIconPosition])).toEqual(['none', null, '#000000', 1, false]);
});
