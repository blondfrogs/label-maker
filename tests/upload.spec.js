const { test, expect, download, csvFile } = require('./helpers');

const CSV = 'Fullname,Address,City,State,Zip\nJohn Smith,123 Main St,New York,NY,10001\nJane Doe,456 Oak Ave,Boston,MA,02101\n';
const items = page => page.locator('#previewList .preview-item');

test('clicking the drop zone opens the file chooser and loads a CSV', async ({ page }) => {
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('#dropZone')]);
    await chooser.setFiles(csvFile(CSV));
    await expect(items(page)).toHaveCount(2);
    await expect(page.locator('#status')).toContainText('Found 2 addresses');
});

test('the drop zone works from the keyboard', async ({ page }) => {
    const chooser = page.waitForEvent('filechooser');
    await page.focus('#dropZone');
    await page.keyboard.press('Enter');
    expect(await chooser).toBeTruthy();
});

test('edit, delete, export and PDF from an uploaded list', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(items(page)).toHaveCount(2);

    await items(page).nth(1).locator('.btn-edit').click();
    await expect(page.locator('#uploadEditFirst')).toHaveValue('Jane');
    await page.fill('#uploadEditFirst', 'Janet');
    await page.click('#uploadFormButton');
    await expect(items(page).nth(1)).toContainText('Janet Doe');

    const csv = await download(page, '[data-click="exportUploadedAddressesCSV"]');
    expect(csv.data.toString()).toContain('Janet,Doe');

    page.once('dialog', dialog => dialog.accept());
    await items(page).nth(0).locator('.btn-delete').click();
    await expect(items(page)).toHaveCount(1);

    const pdf = await download(page, '#downloadButton');
    expect(pdf.name).toMatch(/labels\.pdf$/);
    expect(pdf.data.subarray(0, 5).toString()).toBe('%PDF-');
    await expect(page.locator('#status')).toBeVisible();
    await expect(page.locator('#status')).toContainText('Success');
    await expect(page.locator('#status')).toContainText('100% scale');

    // The list is kept, so the font or template can be changed and the PDF made again
    await expect(items(page)).toHaveCount(1);
    await page.selectOption('#templateSelect', '5163');
    const again = await download(page, '#downloadButton');
    expect(again.name).toBe('5163-labels.pdf');
});

test('text from an uploaded file is never treated as HTML', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(
        'Fullname,Address,City,State,Zip\n"<img src=x onerror=window.__xss=1>","<img src=x onerror=window.__xss=2> Main St",Provo,UT,84601\n'));
    await expect(items(page)).toHaveCount(1);
    await expect(page.locator('#previewList img')).toHaveCount(0);
    await expect(items(page)).toContainText('<img src=x onerror=window.__xss=2> Main St');
    expect(await page.evaluate(() => window.__xss)).toBeUndefined();
});

test('the example Excel file uploads the same as the example CSV', async ({ page }) => {
    const csv = await download(page, '[data-click="downloadExampleCSV"]');
    const xlsx = await download(page, '[data-click="downloadExampleExcel"]');
    expect(xlsx.data.subarray(0, 2).toString()).toBe('PK');

    await page.setInputFiles('#fileInput', { name: csv.name, mimeType: 'text/csv', buffer: csv.data });
    await expect(items(page)).toHaveCount(10);
    const fromCsv = await page.evaluate(() => JSON.stringify(previewAddresses));

    await page.setInputFiles('#fileInput', { name: xlsx.name, mimeType: 'application/octet-stream', buffer: xlsx.data });
    await expect(page.locator('#status')).toContainText('Found 10 addresses');
    expect(await page.evaluate(() => JSON.stringify(previewAddresses))).toBe(fromCsv);
});

test('Excel workbooks: first sheet only, numeric ZIPs padded, blank rows skipped', async ({ page }) => {
    const workbooks = await page.evaluate(() => {
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
            ['Fullname', 'Address', 'City', 'State', 'Zip'],
            ['Jane Doe', '456 Oak Ave', 'Boston', 'MA', 2101],
            [],
            ['Bo Li', '7 Elm\nApt 2', 'Holtsville', 'NY', 501]
        ]), 'Addresses');
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['ignore', 'this', 'sheet'], ['a', 'b', 'c']]), 'Other');
        const bytes = type => Array.from(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: type })));
        return { xlsx: bytes('xlsx'), xls: bytes('biff8') };
    });

    for (const [name, bytes] of [['book.xlsx', workbooks.xlsx], ['book.xls', workbooks.xls], ['no-extension', workbooks.xlsx]]) {
        await page.setInputFiles('#fileInput', { name, mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) });
        await expect(items(page), name).toHaveCount(2);
        await expect(items(page).nth(0), name).toContainText('Boston, MA 02101');
        await expect(items(page).nth(1), name).toContainText('7 Elm Apt 2');
        await expect(items(page).nth(1), name).toContainText('Holtsville, NY 00501');
        await page.click('[data-click="cancelPreview"]');
    }
});

test('a file that is not really a spreadsheet gives a clear message', async ({ page }) => {
    await page.setInputFiles('#fileInput', { name: 'bad.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from('not a spreadsheet') });
    await expect(page.locator('#status')).toHaveClass(/error/);
});

test('manual entry adds an address and makes a PDF', async ({ page }) => {
    await page.click('#tab-manual');
    for (const [key, value] of Object.entries({ First: 'Ann', Last: 'Lee', Address1: '1 Elm St', City: 'Provo', State: 'UT', PostalCode: '84601' })) {
        await page.fill('#manual' + key, value);
    }
    await page.click('#manualFormButton');
    await expect(page.locator('#manualAddressesList .preview-item')).toHaveCount(1);
    const pdf = await download(page, '#downloadButton');
    expect(pdf.data.subarray(0, 5).toString()).toBe('%PDF-');
});

// What the PDF code draws for some addresses on the chosen template: each piece of text with
// the gap to the left and right edges of its label, in inches
const drawnText = (page, csv, template = '8160') => page.evaluate(async ([csv, template]) => {
    currentTemplate = template;
    const t = TEMPLATES[template];
    const round = value => Math.round(value * 1000) / 1000;
    const ops = [];
    await generateLabelsPDF(parseData(csv), { drawOps: ops });
    return ops.filter(op => op.type === 'text').map(op => {
        const column = Math.floor((op.x - t.sideMargin) / t.hPitch);
        const labelLeft = t.sideMargin + column * t.hPitch;
        return { text: op.text, column, left: round(op.x - labelLeft), right: round(labelLeft + t.width - op.x - op.width), size: op.size };
    });
}, [csv, template]);

const SIX = 'Fullname,Address,City,State,Zip\n' + Array.from({ length: 6 }, (_, i) => `Person ${i},${i} Main Street,Provo,UT,84601`).join('\n');

test('each address is centered across its label as a block', async ({ page }) => {
    for (const template of ['8160', '5167', '5163']) {
        const text = await drawnText(page, SIX, template);
        expect(text.length).toBe(18);
        for (let label = 0; label < 6; label++) {
            const lines = text.slice(label * 3, label * 3 + 3);
            // Every line of an address starts at the same place...
            expect(new Set(lines.map(line => line.left)).size, `${template} label ${label}`).toBe(1);
            // ...and the longest line has the same space on both sides, never less than 1/8"
            const tightest = Math.min(...lines.map(line => line.right));
            expect(Math.abs(lines[0].left - tightest), `${template} label ${label}`).toBeLessThan(0.005);
            expect(lines[0].left).toBeGreaterThanOrEqual(0.125);
        }
    }
});

test('text can be put at the left edge instead, an eighth of an inch in', async ({ page }) => {
    await page.click('#moreOptions > summary');
    await page.selectOption('#textPosition', 'left');
    for (const template of ['8160', '5167', '5163']) {
        for (const item of await drawnText(page, SIX, template)) expect(item.left, `${template}: ${item.text}`).toBe(0.125);
    }
});

test('a long name is printed slightly smaller rather than broken over two lines', async ({ page }) => {
    const text = await drawnText(page, 'Fullname,Address,City,State,Zip\nCurtis & Karianne Hutchingson-Smith,178 N 400 E ST,American Fork,UT,84003\nAnn Lee,1 A St,Provo,UT,84601');
    const long = text.filter(item => item.column === 0);
    const short = text.filter(item => item.column === 1);
    expect(long.map(item => item.text)).toEqual(['Curtis & Karianne Hutchingson-Smith', '178 N 400 E ST', 'American Fork, UT 84003']);
    expect(Math.max(...long.map(item => item.size))).toBeLessThan(Math.max(...short.map(item => item.size)));

    // A name that cannot fit even when smaller still wraps, and nothing is lost
    const huge = await drawnText(page, 'Fullname,Address,City,State,Zip\nThe Honourable Maximilian Featherstonehaugh-Cholmondeley III,1 A St,Provo,UT,84601');
    expect(huge.length).toBeGreaterThan(3);
    expect(huge.map(item => item.text).join(' ')).toContain('Cholmondeley III');
});
