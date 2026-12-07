// One test for each problem found by the three code reviews of 6 December 2026.
const { test, expect, csvFile, fillReturnAddress, download } = require('./helpers');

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

// ---------- Second review ----------

// Text lines the PDF code draws for the first address of a list
const linesDrawn = (page, list) => page.evaluate(async list => {
    const ops = [];
    const pdf = await generateLabelsPDF(list || previewAddresses, { drawOps: ops });
    return { text: ops.filter(op => op.type === 'text').map(op => op.text), note: pdf.fontNote };
}, list);

test('no line is left off a very short label', async ({ page }) => {
    // Five lines (UK layout with a flat number) on a 0.75" tall label
    await page.click('#regionUK');
    await page.selectOption('#templateSelect', 'roll-dymo-30330');
    const uk = [{ title: '', firstName: 'Emma', lastName: 'Williams', suffix: '', address1: '221B Baker Street', address2: 'Flat 2', address2SameLine: false, city: 'London', state: '', postalCode: 'NW1 6XE', country: '' }];
    const result = await linesDrawn(page, uk);
    expect(result.text).toEqual(['Emma Williams', '221B Baker Street', 'Flat 2', 'LONDON', 'NW1 6XE']);
    expect(result.note).toBe('');

    // When nothing can make it fit, the user is told instead of the line vanishing quietly
    await page.selectOption('#templateSelect', 'roll-custom');
    await page.fill('#rollWidth', '2');
    await page.fill('#rollHeight', '0.5');
    const many = [{ ...uk[0], address1: '1 A St', address2: 'Flat 2, Floor 3, Block C, The Very Long Named Building, Off Another Road, Near Somewhere Else Entirely', country: 'France' }];
    const cramped = await linesDrawn(page, many);
    expect(cramped.note).toContain('more lines than fit');
});

test.describe('second review, Google', () => {
    test.use({ allowedExternal: ['https://docs.google.com/'] });

    test('pressing Enter twice does not start two Google Sheet loads', async ({ page }) => {
        let requests = 0;
        await page.route('https://docs.google.com/**', async route => {
            requests++;
            await new Promise(resolve => setTimeout(resolve, 400));
            route.fulfill({ status: 200, contentType: 'text/csv; charset=utf-8', headers: { 'access-control-allow-origin': '*' }, body: 'Fullname,Address,City,State,Zip\nJane Doe,456 Oak Ave,Boston,MA,02101\n' });
        });
        await page.fill('#sheetLinkInput', 'https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789abcdEFG/edit');
        await page.press('#sheetLinkInput', 'Enter');
        await page.press('#sheetLinkInput', 'Enter');
        await expect(items(page)).toHaveCount(1);
        expect(requests).toBe(1);
    });

    test('a second load is possible once the first has finished', async ({ page }) => {
        await page.route('https://docs.google.com/**', route => route.fulfill({ status: 200, contentType: 'text/csv; charset=utf-8', headers: { 'access-control-allow-origin': '*' }, body: 'Fullname,Address,City,State,Zip\nJane Doe,456 Oak Ave,Boston,MA,02101\n' }));
        await page.fill('#sheetLinkInput', 'https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789abcdEFG/edit');
        await page.press('#sheetLinkInput', 'Enter');
        await expect(items(page)).toHaveCount(1);
        await expect(page.locator('#sheetLinkButton')).toBeEnabled();
        await page.click('#sheetLinkButton');
        await expect(page.locator('#status')).toContainText('Found 1 address');
    });
});

test('a combined City State cell is only split where that is safe', async ({ page }) => {
    const parsed = await page.evaluate(() => parseData(
        'Name,Address,City/State,Zip\n' +
        'Ann Lee,1 A St,Santa Fe,87501\n' +
        'Bo Li,2 B St,Provo UT,84601\n' +
        'Cy Ng,3 C St,"Salt Lake City, UT",84101').map(a => [a.city, a.state]));
    expect(parsed).toEqual([['Santa Fe', ''], ['Provo', 'UT'], ['Salt Lake City', 'UT']]);
});

test('a City/State column next to a State column does not print the state twice', async ({ page }) => {
    const printed = await page.evaluate(() => parseData(
        'Name,Address,City/State,State,Zip\nAnn Lee,1 A St,"Austin, TX",TX,78701\nBo Li,2 B St,"Austin, Travis County",TX,78701').map(a => formatAddressForLabel(a).location));
    expect(printed).toEqual(['Austin, TX 78701', 'Austin, Travis County, TX 78701']);
});

test('simple-format addresses print their town and postcode in UK mode', async ({ page }) => {
    await page.click('#regionUK');
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City Postcode\nJames Smith,10 Downing Street,London SW1A 2AA\n'));
    await expect(items(page)).toHaveCount(1);
    expect((await linesDrawn(page)).text).toEqual(['James Smith', '10 Downing Street', 'London SW1A 2AA']);
});

test('an address with a one-word name can be edited and saved', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile('Name,Address,City,State,Zip\nCostco,1 Warehouse Way,Provo,UT,84601\n'));
    await items(page).first().locator('.btn-edit').click();
    await page.fill('#uploadEditAddress1', '2 Warehouse Way');
    await page.click('#uploadFormButton');
    await expect(page.locator('#status')).toContainText('Address updated');
    await expect(items(page).first()).toContainText('2 Warehouse Way');

    // With no name at all, both name boxes are asked for
    await items(page).first().locator('.btn-edit').click();
    await page.fill('#uploadEditFirst', '');
    await page.fill('#uploadEditLast', '');
    await page.click('#uploadFormButton');
    await expect(page.locator('#uploadEditFirst')).toHaveClass(/field-error/);
    await expect(page.locator('#uploadEditLast')).toHaveClass(/field-error/);
});

test('a file with no heading row keeps its first address', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile('John Smith,123 Main St,New York NY 10001\nJane Doe,456 Oak Ave,Boston MA 02101\n'));
    await expect(items(page)).toHaveCount(2);
    await expect(items(page).first()).toContainText('John Smith');
    await expect(page.locator('#status')).toContainText('no heading row');
    await expect(page.locator('#columnMap-fullname')).toHaveValue('0');
    await expect(page.locator('#columnMap-fullname option').nth(1)).toHaveText('A: Column A');

    // A file with headings the app does not know is still treated as having headings
    await page.setInputFiles('#fileInput', csvFile('Who,Where,Place\nJohn Smith,123 Main St,New York NY 10001\n'));
    await expect(items(page)).toHaveCount(1);
    await expect(page.locator('#status')).not.toContainText('no heading row');
});

test('switching paper size resizes the return label preview', async ({ page }) => {
    await fillReturnAddress(page);
    const size = () => page.evaluate(() => { const box = document.getElementById('labelPreview').getBoundingClientRect(); return Math.round(box.height); });
    const letter = await size();
    await page.click('#regionUK');
    await expect.poll(size).toBeGreaterThan(letter + 20); // J8160 is 1.5" tall, 8160 is 1"
});

test('column choices that match nothing reset the counts', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(page.locator('#previewCount')).toHaveText('3 labels');
    await page.click('#columnMap > summary');
    for (const field of ['fullname', 'address1', 'city', 'state', 'postalCode']) await page.selectOption('#columnMap-' + field, '');
    await expect(items(page)).toHaveCount(0);
    await expect(page.locator('#previewCount')).toHaveText('0 labels');
    await expect(page.locator('#previewPages')).toHaveText('0 pages');
});

test('missing-field highlights are cleared when the form is cancelled or reused', async ({ page }) => {
    await page.click('#tab-manual');
    await page.click('#manualFormButton');
    await expect(page.locator('#manualSection .field-error')).toHaveCount(5);
    await page.click('#manualClearButton');
    await expect(page.locator('#manualSection .field-error')).toHaveCount(0);

    await page.click('#tab-upload');
    await page.setInputFiles('#fileInput', csvFile('First Name,Last Name,Address 1,City,State,Zip\nAnn,Lee,1 Elm St,Provo,UT,\nBo,Li,2 Oak St,Ogden,UT,84401\n'));
    await items(page).nth(0).locator('.btn-edit').click();
    await page.click('#uploadFormButton');
    await expect(page.locator('#uploadEditPostalCode')).toHaveClass(/field-error/);
    await items(page).nth(1).locator('.btn-edit').click();
    await expect(page.locator('#uploadEditPostalCode')).toHaveValue('84401');
    await expect(page.locator('#uploadEditForm .field-error')).toHaveCount(0);
});

// ---------- Third review ----------

test('the same file can be chosen again after it has been corrected', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile(CSV));
    await expect(items(page)).toHaveCount(3);
    // Browsers only report a change when the choice differs, so the choice must be forgotten
    expect(await page.inputValue('#fileInput')).toBe('');
});

test('CSV files saved by Excel on Windows keep their accented letters', async ({ page }) => {
    const windows1252 = Buffer.from('Fullname,Address,City,State,Zip\nJos\xe9 M\xfcller,1 Rue Caf\xe9,Qu\xe9bec,QC,10001\n', 'latin1');
    await page.setInputFiles('#fileInput', { name: 'excel.csv', mimeType: 'text/csv', buffer: windows1252 });
    await expect(items(page).first()).toContainText('José Müller');
    await expect(items(page).first()).toContainText('1 Rue Café');

    // Excel's "Unicode Text" (UTF-16 with tabs) and ordinary UTF-8 still work
    const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('Fullname\tAddress\tCity\tState\tZip\nZoë Brontë\t2 High St\tLeeds\tWY\t10002\n', 'utf16le')]);
    await page.setInputFiles('#fileInput', { name: 'unicode.txt', mimeType: 'text/plain', buffer: utf16 });
    await expect(items(page).first()).toContainText('Zoë Brontë');
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City,State,Zip\nŁukasz Żak,3 Low St,Kraków,MA,10003\n'));
    await expect(items(page).first()).toContainText('Łukasz Żak');
});

test('with the icon in the middle at the top, the whole address fits underneath it', async ({ page }) => {
    await fillReturnAddress(page);
    const result = await page.evaluate(async () => {
        selectIcon('heart');
        useCustomIconPosition = true;
        iconPosX = 0.5;
        iconPosY = 0.1;
        const ops = [];
        const pdf = await generateLabelsPDF(getPrintList('return').slice(0, 1), { drawOps: ops, withIcon: true });
        return { image: ops.find(op => op.type === 'image'), text: ops.filter(op => op.type === 'text'), note: pdf.fontNote };
    });
    expect(result.text.map(op => op.text)).toEqual(['Smith Family', '9 Oak Rd', 'Ogden, UT 84401']);
    expect(result.note).toBe('');
    // The top of the first line is below the icon, and the last line is on the label (0.5" to 1.5")
    expect(result.text[0].y - result.text[0].size / 72).toBeGreaterThanOrEqual(result.image.y + result.image.height);
    expect(result.text[2].y).toBeLessThan(1.5 - 0.06);
});

test('the return label preview shows the lines that will be printed', async ({ page }) => {
    await page.click('#tab-return');
    const previewLines = async () => (await page.locator('#previewText').innerText()).split('\n');
    // Nothing typed yet: a made-up address
    expect(await previewLines()).toEqual(['Your Name', '123 Main Street', 'City, ST 12345']);

    await page.click('#regionUK');
    await fillReturnAddress(page, { Address2: 'Flat 2', City: 'London', State: '', PostalCode: 'sw1a 2aa' });
    const printed = await page.evaluate(async () => {
        const ops = [];
        await generateLabelsPDF(getPrintList('return').slice(0, 1), { drawOps: ops });
        return ops.map(op => op.text);
    });
    expect(printed).toEqual(['Smith Family', '9 Oak Rd', 'Flat 2', 'LONDON', 'SW1A 2AA']);
    expect(await previewLines()).toEqual(printed);

    // "Same line" joins the two address lines in both
    await page.check('#returnAddress2SameLine');
    expect(await previewLines()).toEqual(['Smith Family', '9 Oak Rd Flat 2', 'LONDON', 'SW1A 2AA']);
});

test('the country is left off at home and printed on its own line for mail abroad', async ({ page }) => {
    const printed = await page.evaluate(async () => {
        const list = parseData(
            'First Name,Last Name,Address 1,City,State,Zip,Country\n' +
            'Ann,Lee,1 Main St,Boston,MA,02101,United States\n' +
            'Cy,Ng,2 Main St,Boston,MA,02101,U.S.A.\n' +
            'Bo,Li,10 High St,London,,SW1A 2AA,United Kingdom');
        const ops = [];
        await generateLabelsPDF(list, { drawOps: ops });
        return ops.map(op => op.text);
    });
    expect(printed).toEqual([
        'Ann Lee', '1 Main St', 'Boston, MA 02101',
        'Cy Ng', '2 Main St', 'Boston, MA 02101',
        'Bo Li', '10 High St', 'London SW1A 2AA', 'UNITED KINGDOM'
    ]);
});

test('editing an address from a three-column file fills in the city, state and ZIP', async ({ page }) => {
    await page.setInputFiles('#fileInput', csvFile('Fullname,Address,City State Zip\nJohn Smith,123 Main St,"New York, NY 10001"\n'));
    await items(page).first().locator('.btn-edit').click();
    await expect(page.locator('#uploadEditCity')).toHaveValue('New York');
    await expect(page.locator('#uploadEditState')).toHaveValue('NY');
    await expect(page.locator('#uploadEditPostalCode')).toHaveValue('10001');
    // So it can be saved straight away
    await page.click('#uploadEditForm [data-click="saveAddress"]');
    await expect(page.locator('#status')).toContainText('Address updated');

    const split = await page.evaluate(() => ['Salt Lake City UT 84101-1234', 'London SW1A 2AA', 'Santa Fe 87501', 'Somewhere'].map(value => Object.values(splitCityStateZip(value))));
    expect(split).toEqual([['Salt Lake City', 'UT', '84101-1234'], ['London', '', 'SW1A 2AA'], ['Santa Fe', '', '87501'], ['Somewhere', '', '']]);
});

test('damaged saved addresses are ignored instead of breaking the page', async ({ page }) => {
    await page.evaluate(() => {
        localStorage.setItem('labelMakerAddresses', '{"not":"a list"}');
        localStorage.setItem('labelMakerUploadedAddresses', '[null, 5, {"firstName":"Ann","lastName":"Lee","address1":"1 Elm St","city":"Provo","postalCode":"84601","country":7}, {"firstName":"Bo","lastName":"Li","address1":"2 Elm St","city":"Provo","postalCode":"84601"}]');
    });
    await page.reload();
    // The one sound uploaded address is kept
    await expect(items(page)).toHaveCount(1);
    await expect(items(page).first()).toContainText('Bo Li');
    // And the manual list still works
    await page.click('#tab-manual');
    await addManual(page);
    await expect(page.locator('#manualAddressesList .preview-item')).toHaveCount(1);
});

test('a file dropped beside the drop zone does not make the browser leave the page', async ({ page }) => {
    const prevented = await page.evaluate(() => {
        const data = new DataTransfer();
        data.items.add(new File(['a,b'], 'addresses.csv', { type: 'text/csv' }));
        return ['dragover', 'drop'].map(type => !document.body.dispatchEvent(new DragEvent(type, { dataTransfer: data, bubbles: true, cancelable: true })));
    });
    expect(prevented).toEqual([true, true]);
});
