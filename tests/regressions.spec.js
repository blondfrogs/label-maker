// One test for each problem found by the code review of 6 December 2026.
const { test, expect, csvFile, fillReturnAddress } = require('./helpers');

const CSV = 'Fullname,Address,City,State,Zip\nJohn Smith,123 Main St,New York,NY,10001\nJane Doe,456 Oak Ave,Boston,MA,02101\nAnn Lee,1 Elm St,Provo,UT,84601\n';
const items = page => page.locator('#previewList .preview-item');
const addManual = async (page, first = 'Ann') => {
    for (const [key, value] of Object.entries({ First: first, Last: 'Lee', Address1: '1 Elm St', City: 'Provo', State: 'UT', PostalCode: '84601' })) {
        await page.fill('#manual' + key, value);
    }
    await page.click('#manualFormButton');
};

test('a stray quote inside a cell does not swallow the rows after it', async ({ page }) => {
    const rows = await page.evaluate(() => parseData('Name,Address,City,State,Zip\nJoe,12" Pipe Rd,Xville,NY,10001\nAnn,1 A St,Yton,NY,10002\nBob,2 B St,Zburg,NY,10003').map(a => [a.firstName, a.address1, a.postalCode]));
    expect(rows).toEqual([['Joe', '12" Pipe Rd', '10001'], ['Ann', '1 A St', '10002'], ['Bob', '2 B St', '10003']]);

    // A quote opened at the start of a cell and never closed is treated as text
    const unclosed = await page.evaluate(() => parseData('Name,Address,City,State,Zip\n"Joe,1 A St,Xville,NY,10001\nAnn,2 B St,Yton,NY,10002').map(a => a.address1));
    expect(unclosed).toEqual(['1 A St', '2 B St']);

    // Properly quoted cells still work, including a semicolon file with a quoted semicolon
    const quoted = await page.evaluate(() => parseData('Name;Address;City;State;Zip\n"Smith; John";"1 A St";Xville;NY;10001').map(a => [a.firstName, a.lastName, a.address1]));
    expect(quoted).toEqual([['Smith;', 'John', '1 A St']]);
});

test('leading zeros are restored for US ZIP codes only', async ({ page }) => {
    const codes = await page.evaluate(() => parseData(
        'First Name,Last Name,Address 1,City,State,Zip/Postal Code,Country\n' +
        'Ann,Lee,1 George St,Sydney,NSW,2000,Australia\n' +
        'Bo,Li,9 Bahnhofstrasse,Zurich,ZH,8001,Switzerland\n' +
        'Cy,Ng,1 Main St,Boston,MA,2101,USA\n' +
        'Di,Wu,2 Main St,Boston,MA,2101,\n' +
        'Ed,Xu,3 Main St,Holtsville,NY,501,United States').map(a => a.postalCode));
    expect(codes).toEqual(['2000', '8001', '02101', '02101', '00501']);
});

test('changing a column asks before undoing edits made in the list', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.click('#columnMap > summary');

    // With no edits, a column can be changed without a question
    let dialogs = 0;
    page.on('dialog', () => dialogs++);
    await page.selectOption('#columnMap-country', '3');
    await expect(page.locator('#status')).toContainText('Now reading 3 addresses');
    expect(dialogs).toBe(0);
    page.removeAllListeners('dialog');

    await items(page).nth(0).locator('.btn-delete').click();
    await expect(items(page)).toHaveCount(2);

    // Declining keeps the edited list and puts the dropdown back
    page.once('dialog', dialog => dialog.dismiss());
    await page.selectOption('#columnMap-country', '');
    await expect(items(page)).toHaveCount(2);
    await expect(page.locator('#columnMap-country')).toHaveValue('3');

    // Accepting re-reads the file
    page.once('dialog', dialog => dialog.accept());
    await page.selectOption('#columnMap-country', '');
    await expect(items(page)).toHaveCount(3);
    await expect(page.locator('#columnMap-country')).toHaveValue('');
});

test('emptying the manual list clears the sheet preview', async ({ page }) => {
    await page.click('#tab-manual');
    await addManual(page);
    await expect(page.locator('#sheetPreviewBody')).toBeVisible();
    await expect(page.locator('#downloadButton')).toBeEnabled();

    page.once('dialog', dialog => dialog.accept());
    await page.click('[data-click="clearAllAddresses"]');
    await expect(page.locator('#sheetPreviewEmpty')).toBeVisible();
    await expect(page.locator('#sheetPreviewBody')).toBeHidden();
    await expect(page.locator('#downloadButton')).toBeDisabled();

    // The same when the last address is deleted
    await addManual(page);
    await expect(page.locator('#sheetPreviewBody')).toBeVisible();
    page.once('dialog', dialog => dialog.accept());
    await page.click('#manualAddressesList .btn-delete');
    await expect(page.locator('#sheetPreviewEmpty')).toBeVisible();

    // And asking for a PDF with nothing to print says so
    await page.evaluate(() => downloadPdf());
    await expect(page.locator('#status')).toHaveClass(/error/);
    await expect(page.locator('#status')).toContainText('nothing to print');
});

test('the preview of one page uses the font the whole PDF will use', async ({ page }) => {
    // 31 addresses on a 30-per-sheet template; only the last needs the extended font
    const rows = Array.from({ length: 30 }, (_, i) => `Person ${i},${i} Main St,Provo,UT,84601`).concat(['Łukasz Żółć,ul. Świętokrzyska 5,Łódź,MA,02101']);
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City,State,Zip\n' + rows.join('\n')));
    await expect(page.locator('#sheetPreviewPage')).toHaveText('Page 1 of 2');
    // Drawing page 1 loaded the extended font, because the PDF as a whole needs it
    await expect.poll(() => page.evaluate(() => Object.keys(window.LABEL_MAKER_FONTS || {}).length)).toBe(2);

    const fonts = await page.evaluate(async () => {
        const pageOne = previewAddresses.slice(0, 30);
        const alone = [], inContext = [];
        await generateLabelsPDF(pageOne, { drawOps: alone });
        await generateLabelsPDF(pageOne, { drawOps: inContext, fontFrom: previewAddresses });
        return [alone[0].fontName, inContext[0].fontName];
    });
    expect(fonts).toEqual(['helvetica', 'DejaVuSans']);
});

test('the "same line" checkbox on the return tab redraws the preview', async ({ page }) => {
    await fillReturnAddress(page, { Address2: 'Suite 200' });
    await expect(page.locator('#returnAddress2SameLine')).toBeVisible();
    await expect(page.locator('#sheetPreviewSummary')).toContainText('30 labels');
    const linesDrawn = () => page.evaluate(async () => {
        const ops = [];
        await generateLabelsPDF([getReturnAddressFromForm()], { drawOps: ops });
        return ops.length;
    });
    expect(await linesDrawn()).toBe(4);

    await page.waitForTimeout(300); // let earlier redraws finish
    const before = await page.evaluate(() => sheetPreviewRun);
    await page.check('#returnAddress2SameLine');
    await expect.poll(() => page.evaluate(() => sheetPreviewRun)).toBeGreaterThan(before);
    expect(await linesDrawn()).toBe(3);
});

test('an edit left open cannot be saved over the wrong address', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));

    // Open an edit, then go and add a manual address instead
    await items(page).nth(1).locator('.btn-edit').click();
    await expect(page.locator('#uploadEditForm')).toBeVisible();
    await page.click('#tab-manual');
    await addManual(page, 'Zed');
    await expect(page.locator('#manualAddressesList .preview-item')).toHaveCount(1);
    await expect(page.locator('#manualAddressesList .preview-item')).toContainText('Zed Lee');
    await page.click('#tab-upload');
    await expect(items(page).nth(1)).toContainText('Jane Doe');
    await expect(page.locator('#uploadEditForm')).toBeHidden();

    // Open an edit on the third address, then delete the first: the edit is closed
    await items(page).nth(2).locator('.btn-edit').click();
    await items(page).nth(0).locator('.btn-delete').click();
    await expect(items(page)).toHaveCount(2);
    await expect(page.locator('#uploadEditForm')).toBeHidden();
    expect(await page.evaluate(() => isEditing)).toBe(false);
    await expect(items(page)).toContainText(['Jane Doe', 'Ann Lee']);
});

test('the review header counts copies on a label printer', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await page.selectOption('#templateSelect', 'roll-dymo-30252');
    await page.fill('#rollCopies', '3');
    await expect(page.locator('#previewCount')).toHaveText('9 labels');
    await expect(page.locator('#previewPages')).toHaveText('9 pages');
    await expect(page.locator('#sheetPreviewSummary')).toContainText('9 labels, one per page');

    await page.click('#tab-manual');
    await addManual(page);
    await expect(page.locator('#manualAddressCount')).toHaveText('3 labels');

    // Sheets are unaffected by the copies box
    await page.selectOption('#templateSelect', '8160');
    await expect(page.locator('#manualAddressCount')).toHaveText('1 label');
});

test('keycap emoji are recognised and remembered', async ({ page }) => {
    expect(await page.evaluate(() => [firstEmoji('1️⃣'), firstEmoji('#️⃣ tag'), firstEmoji('room 12'), firstEmoji('#1')])).toEqual(['1️⃣', '#️⃣', '', '']);
    await page.evaluate(() => selectEmoji('1️⃣'));
    await page.waitForTimeout(500);
    await page.reload();
    expect(await page.evaluate(() => [selectedIcon, currentEmoji])).toEqual(['emoji', '1️⃣']);
});

test('forgetting saved data leaves no trace of the icon settings', async ({ page }) => {
    await fillReturnAddress(page);
    await page.click('[data-click="toggleIconOptions"]');
    await page.click('.icon-option[data-icon="heart"]');
    await page.click('[data-click="pickIconColor"][data-arg="#c41e3a"]');
    await page.fill('#iconSizeSlider', '150');
    await page.selectOption('#iconPosition', 'right');
    await page.waitForTimeout(500);
    expect(await page.evaluate(() => JSON.parse(localStorage.getItem('labelMakerReturnIcon')).color)).toBe('#c41e3a');

    page.once('dialog', dialog => dialog.accept());
    await page.click('[data-click="forgetSavedData"]');
    await expect(page.locator('#status')).toContainText('removed from this browser');
    await page.waitForTimeout(600); // longer than the delayed save
    expect(await page.evaluate(() => localStorage.getItem('labelMakerReturnIcon'))).toBeNull();
    await expect(page.locator('#iconSizeSlider')).toHaveValue('100');
    await expect(page.locator('#iconPosition')).toHaveValue('left');

    await page.reload();
    expect(await page.evaluate(() => [selectedIcon, iconColor, iconSizeFactor])).toEqual(['none', '#000000', 1]);
});
