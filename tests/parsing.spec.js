const { test, expect } = require('./helpers');

// Parse text with the app's own parser and return each address as it would be printed
const labels = (page, text) => page.evaluate(t => {
    if (currentRegion !== 'US') setRegion('US');
    return parseData(t).map(a => {
        const f = formatAddressForLabel(a);
        return [f.fullname, f.addressLine1, f.addressLine2, f.location].join(' | ');
    });
}, text);

const cases = [
    ['expanded format in standard order',
        'Title,First Name,Last Name,Suffix,Address 1,Address 2,City,State,Postal Code,Country\nDr.,Jane,Doe,PhD,456 Oak Ave,Suite 200,Boston,MA,02101,USA',
        ['Dr. Jane Doe PhD | 456 Oak Ave | Suite 200 | Boston, MA 02101']],
    ['columns in any order, extra columns ignored, ZIP zero restored',
        'Zip,Email,Last Name,City,First Name,State,Address 1\n2101,j@x.com,Doe,Boston,Jane,MA,456 Oak Ave',
        ['Jane Doe | 456 Oak Ave |  | Boston, MA 02101']],
    ['simple three-column format',
        'Fullname,Address,City State Zip Code\nJohn Smith,123 Main St,New York NY 10001',
        ['John Smith | 123 Main St |  | New York NY 10001']],
    ['one name column with separate city, state and zip',
        'Fullname,Address,City,State,Zip\nJohn Smith,123 Main St,New York,NY,10001',
        ['John Smith | 123 Main St |  | New York, NY 10001']],
    ['quoted commas, escaped quotes, line break in a cell, CRLF, BOM, blank line',
        '﻿Name,Address,City,State,Zip\r\n"Smith, John ""JJ""","12 Elm St\r\nApt 4",Provo,UT,84601\r\n\r\nAnn Lee,1 A St,Ogden,UT,84401\r\n',
        ['Smith, John "JJ" | 12 Elm St Apt 4 |  | Provo, UT 84601', 'Ann Lee | 1 A St |  | Ogden, UT 84401']],
    ['semicolon separated',
        'First Name;Last Name;Address 1;City;State;Zip\nJane;Doe;456 Oak Ave, Rear;Boston;MA;02101',
        ['Jane Doe | 456 Oak Ave, Rear |  | Boston, MA 02101']],
    ['tab separated',
        'Fullname\tAddress\tCity State Zip\nJohn Smith\t123 Main St, Apt 2\tNew York NY 10001',
        ['John Smith | 123 Main St, Apt 2 |  | New York NY 10001']],
    ['unrecognised headings are read by position',
        'Who,Where,Place\nJohn Smith,123 Main St,New York NY 10001',
        ['John Smith | 123 Main St |  | New York NY 10001']],
    ['short rows and empty rows',
        'First Name,Last Name,Address 1,City,State,Zip\nJane,Doe,456 Oak Ave\n,,,,,',
        ['Jane Doe | 456 Oak Ave |  | ']],
    ['city and state together in one column, ZIP in another',
        'Fullname,Address,City State,Zip Code\nJohn Smith,123 Main St,"Salt Lake City, UT",84101\nAnn & Bob Lee,9 Elm Rd,Provo UT,84601\nJo Park,1 A St,Boston,2101',
        ['John Smith | 123 Main St |  | Salt Lake City, UT 84101', 'Ann & Bob Lee | 9 Elm Rd |  | Provo, UT 84601', 'Jo Park | 1 A St |  | Boston 02101']],
    ['header only', 'First Name,Last Name,Address 1,City,State,Zip\n', []]
];

for (const [name, input, expected] of cases) {
    test(`parses: ${name}`, async ({ page }) => {
        expect(await labels(page, input)).toEqual(expected);
    });
}

test('UK headings in any order switch the paper size to A4', async ({ page }) => {
    const result = await page.evaluate(() => {
        const [a] = parseData('Postcode,Town,Surname,Forename,Street,County\nNW1 6XE,London,Williams,Emma,221B Baker Street,');
        return [currentRegion, a.postalCode, a.city, a.firstName, a.lastName, a.address1];
    });
    expect(result).toEqual(['UK', 'NW1 6XE', 'London', 'Emma', 'Williams', '221B Baker Street']);
});

test('a combined City State column leaves nothing flagged as missing', async ({ page }) => {
    const result = await page.evaluate(() => {
        const [a] = parseData('Fullname,Address,City State,Zip Code\nJohn Smith,123 Main St,"Salt Lake City, UT",84101');
        return [a.city, a.state, a.postalCode, addressProblems(a)];
    });
    expect(result).toEqual(['Salt Lake City', 'UT', '84101', []]);
});
