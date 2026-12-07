// Reading address data: CSV/TSV text, spreadsheets, Google Sheets links, column matching, and turning an address into label lines.

// Split delimited text (CSV, TSV or semicolon-separated) into rows of cells.
// Follows the usual CSV rules: a field may be wrapped in double quotes, a quoted
// field may contain the delimiter or line breaks, and "" inside quotes is a
// literal quote. A quote only starts a quoted field at the beginning of a cell;
// anywhere else (12" Pipe Rd) it is an ordinary character. Line breaks inside
// a cell become spaces; blank rows are dropped.
function parseDelimited(content) {
    const text = content.replace(/^\uFEFF/, '');
    const rows = splitDelimited(text, true);
    // A quote that is opened and never closed would swallow the rest of the
    // file into one cell. In that case read the file again with quotes as text.
    return rows === null ? splitDelimited(text, false) : rows;
}

// Returns null if honorQuotes is set and the text ends inside a quoted field
function splitDelimited(text, honorQuotes) {
    const delimiter = detectDelimiter(text, honorQuotes);
    const rows = [];
    let row = [];
    let cell = '';
    let inQuotes = false;

    const endCell = () => {
        row.push(cell.replace(/\s*[\r\n]+\s*/g, ' ').trim());
        cell = '';
    };
    const endRow = () => {
        endCell();
        if (row.some(value => value !== '')) rows.push(row);
        row = [];
    };

    for (let i = 0; i < text.length; i++) {
        const char = text[i];
        if (inQuotes) {
            if (char === '"') {
                if (text[i + 1] === '"') {
                    cell += '"';
                    i++;
                } else {
                    inQuotes = false;
                }
            } else {
                cell += char;
            }
        } else if (char === '"' && honorQuotes && cell.trim() === '') {
            inQuotes = true;
        } else if (char === delimiter) {
            endCell();
        } else if (char === '\n' || char === '\r') {
            if (char === '\r' && text[i + 1] === '\n') i++;
            endRow();
        } else {
            cell += char;
        }
    }
    if (inQuotes) return null;
    endRow();
    return rows;
}

// Pick the separator used most often in the first line (outside quoted fields)
function detectDelimiter(text, honorQuotes = true) {
    const counts = { '\t': 0, ',': 0, ';': 0 };
    let inQuotes = false;
    let cellStart = true;
    for (let i = 0; i < text.length; i++) {
        const char = text[i];
        if (inQuotes) {
            if (char === '"') {
                if (text[i + 1] === '"') i++;
                else inQuotes = false;
            }
        } else if (char === '"' && honorQuotes && cellStart) {
            inQuotes = true;
            cellStart = false;
        } else if (char === '\n' || char === '\r') {
            break;
        } else if (char in counts) {
            counts[char]++;
            cellStart = true;
        } else if (char !== ' ') {
            cellStart = false;
        }
    }
    let best = ',';
    for (const candidate of ['\t', ',', ';']) {
        if (counts[candidate] > counts[best]) best = candidate;
    }
    return best;
}

// Column headings we recognise for each address field, compared after
// lowercasing and removing spaces and punctuation ("First Name" -> "firstname").
const HEADER_ALIASES = {
    title: ['title', 'prefix', 'salutation'],
    firstName: ['firstname', 'first', 'givenname', 'forename'],
    lastName: ['lastname', 'last', 'surname', 'familyname'],
    suffix: ['suffix'],
    fullname: ['fullname', 'name', 'recipient', 'addressee', 'contact', 'contactname'],
    address1: ['address1', 'addressline1', 'address', 'street', 'streetaddress', 'street1', 'addr1'],
    address2: ['address2', 'addressline2', 'street2', 'addr2', 'apt', 'apartment', 'unit', 'suite'],
    city: ['city', 'town', 'towncity', 'citytown'],
    state: ['state', 'province', 'stateprovince', 'county', 'region', 'countyregion', 'st'],
    postalCode: ['zip', 'zipcode', 'postalcode', 'postcode', 'postal', 'zippostalcode', 'zippostcode'],
    country: ['country'],
    cityState: ['citystate', 'cityst', 'citystateprovince', 'cityprovince', 'citycounty', 'towncounty', 'cityregion'],
    cityStateZip: ['citystatezip', 'citystatezipcode', 'citystatepostalcode', 'citypostcode', 'citystpostcode']
};

// Work out which column holds which field. Returns { field: columnIndex }.
function mapHeaderColumns(headerRow) {
    const columns = {};
    headerRow.forEach((heading, index) => {
        const key = heading.toLowerCase().replace(/[^a-z0-9]/g, '');
        for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
            if (aliases.includes(key) && columns[field] === undefined) {
                columns[field] = index;
                break;
            }
        }
    });
    return columns;
}

// Guess which column is which from position alone, for files whose headings
// are not recognised: name, street, then city / state / ZIP.
function guessColumnsByPosition(headerRow) {
    const count = headerRow.length;
    const looksExpanded = headerRow.some(heading => /first|last|postal|address 1/i.test(heading));

    if (looksExpanded && count >= 7) {
        // Title, First, Last, Suffix, Address 1, Address 2, City, State, Postal Code, Country
        const fields = ['title', 'firstName', 'lastName', 'suffix', 'address1', 'address2', 'city', 'state', 'postalCode', 'country'];
        const columns = {};
        fields.forEach((field, index) => {
            if (index < count) columns[field] = index;
        });
        return columns;
    }
    if (count === 3) return { fullname: 0, address1: 1, cityStateZip: 2 };
    if (count === 4) return { fullname: 0, address1: 1, city: 2, postalCode: 3 };
    if (count === 5) return { fullname: 0, address1: 1, city: 2, state: 3, postalCode: 4 };
    if (count >= 6) return { fullname: 0, address1: 1, city: 2, state: 3, postalCode: 4, country: 5 };
    return {};
}

// Decide which column holds which field: by heading when the headings are
// recognised, otherwise by position (guessed: true).
function resolveColumns(headerRow) {
    const columns = mapHeaderColumns(headerRow);
    const hasName = columns.fullname !== undefined || columns.firstName !== undefined || columns.lastName !== undefined;
    const hasPlace = columns.city !== undefined || columns.cityState !== undefined || columns.postalCode !== undefined || columns.cityStateZip !== undefined;
    if (hasName && columns.address1 !== undefined && hasPlace) {
        return { columns, guessed: false };
    }
    return { columns: guessColumnsByPosition(headerRow), guessed: true };
}

// Split a combined "City, ST" cell into its two parts. Without a comma, a
// trailing two-letter code ("Salt Lake City UT") is taken as the state.
function splitCityState(value) {
    const comma = value.lastIndexOf(',');
    if (comma > 0) return [value.slice(0, comma).trim(), value.slice(comma + 1).trim()];
    // Capitals only, so that "Santa Fe" is not read as the city "Santa" in "Fe"
    const match = value.match(/^(.+)\s+([A-Z]{2})$/);
    if (match) return [match[1].trim(), match[2]];
    return [value, ''];
}

// Split a combined "City, ST 12345" or "Town AB1 2CD" value into
// { city, state, postalCode }. Whatever cannot be recognised stays in city.
function splitCityStateZip(value) {
    const text = (value || '').trim();
    // Capitals only for the state, so that "Santa Fe 87501" keeps its city whole
    const withState = text.match(/^(.+?)[,\s]+([A-Z]{2})[,\s]+(\d{5}(?:-\d{4})?)$/);
    if (withState) return { city: withState[1].trim(), state: withState[2], postalCode: withState[3] };
    const withCode = text.match(/^(.+?)[,\s]+(\d{5}(?:-\d{4})?|[A-Za-z]{1,2}\d[A-Za-z\d]?\s*\d[A-Za-z]{2})$/);
    if (withCode) {
        const [city, state] = splitCityState(withCode[1].trim());
        return { city, state, postalCode: withCode[2] };
    }
    return { city: text, state: '', postalCode: '' };
}

// True if a row reads like an address rather than a row of headings: it has
// a US ZIP code, a UK postcode or a house number in it.
function looksLikeAddressRow(row) {
    return row.some(cell =>
        /(^|\s)\d{5}(-\d{4})?$/.test(cell) ||
        /(^|\s)[A-Za-z]{1,2}\d[A-Za-z\d]?\s*\d[A-Za-z]{2}$/.test(cell) ||
        /^\d+[A-Za-z]?\s+[A-Za-z]/.test(cell)
    );
}

// A file with no heading row would lose its first address, because the first
// row is always taken as headings. When the first row is not recognised as
// headings and reads like an address, put a row of stand-in headings above it.
// Returns the rows to use and whether headings were added.
function ensureHeaderRow(rows) {
    if (rows.length === 0 || !resolveColumns(rows[0]).guessed || !looksLikeAddressRow(rows[0])) {
        return { rows, added: false };
    }
    const width = Math.max(...rows.map(row => row.length));
    const headings = Array.from({ length: width }, (_, index) => 'Column ' + (index < 26 ? String.fromCharCode(65 + index) : index + 1));
    return { rows: [headings, ...rows], added: true };
}

function parseData(content) {
    return parseRows(ensureHeaderRow(parseDelimited(content)).rows);
}

// Turn rows of cells (first row = headings) into address objects.
// columnsOverride ({ field: columnIndex }) replaces the automatic column
// matching when the user has corrected it.
function parseRows(rows, columnsOverride = null) {
    if (rows.length < 2) return [];

    const headerParts = rows[0].map(p => p.toLowerCase());

    // Detect region from headers and auto-switch if needed
    const hasUKHeaders = headerParts.some(h =>
        h.includes('county') || h.includes('region') || h === 'postcode'
    );
    const hasUSHeaders = headerParts.some(h =>
        h === 'state' || h.includes('zip')
    );

    // Auto-switch region if we detect a clear match (only when the file is first read)
    if (columnsOverride) {
        // keep the paper size the user has now
    } else if (hasUKHeaders && !hasUSHeaders && currentRegion === 'US') {
        setRegion('UK');
        showStatus('Detected UK/EU format - automatically switched to A4 templates.', 'success');
    } else if (hasUSHeaders && !hasUKHeaders && currentRegion === 'UK') {
        setRegion('US');
        showStatus('Detected US format - automatically switched to Letter templates.', 'success');
    }

    const dataRows = rows.slice(1);

    const columns = columnsOverride || resolveColumns(rows[0]).columns;

    // Spreadsheets store ZIP codes as numbers and drop leading zeros (02101 ->
    // 2101). Put them back, but only for US addresses in a column that is
    // called a ZIP: other countries have real 3- and 4-digit postcodes.
    const zipColumn = columns.postalCode !== undefined && (headerParts[columns.postalCode] || '').includes('zip');
    const restoreZip = (postalCode, country) => {
        const isUS = /^(|us|usa|u\.s\.|u\.s\.a\.|united states|united states of america)$/i.test(country.trim());
        return zipColumn && currentRegion === 'US' && isUS && /^\d{3,4}$/.test(postalCode) ? postalCode.padStart(5, '0') : postalCode;
    };
    const hasPlace = columns.city !== undefined || columns.cityState !== undefined || columns.postalCode !== undefined;

    return dataRows.map(row => {
        const get = field => (columns[field] === undefined ? '' : row[columns[field]] || '');

        if (!hasPlace) {
            // Simple format: one combined "City State Zip" column
            const fullname = get('fullname') || [get('title'), get('firstName'), get('lastName'), get('suffix')].filter(Boolean).join(' ');
            const address = [get('address1'), get('address2')].filter(Boolean).join(' ');
            const cityStateZip = get('cityStateZip');
            return (fullname || address || cityStateZip) ? { fullname, address, cityStateZip } : null;
        }

        let firstName = get('firstName');
        let lastName = get('lastName');
        if (!firstName && !lastName && get('fullname')) {
            // A single name column: first word is the first name, the rest the last name
            const nameParts = get('fullname').split(/\s+/);
            firstName = nameParts[0];
            lastName = nameParts.slice(1).join(' ');
        }

        const address = {
            title: get('title'),
            firstName,
            lastName,
            suffix: get('suffix'),
            address1: get('address1'),
            address2: get('address2'),
            address2SameLine: false,
            city: get('city'),
            state: get('state'),
            postalCode: restoreZip(get('postalCode'), get('country')),
            country: get('country')
        };
        // A combined "City State" column fills in whichever of the two has no column of its own
        if (get('cityState')) {
            const [city, state] = splitCityState(get('cityState'));
            if (!address.city && !address.state) {
                address.city = city;
                address.state = state;
            } else if (!address.city) {
                // There is a separate State column too. If the combined cell
                // repeats that state ("Austin, TX" next to "TX"), keep only the city.
                address.city = state && state.toLowerCase() === address.state.toLowerCase() ? city : get('cityState');
            }
        }
        const hasContent = Object.values(address).some(value => value !== '' && value !== false);
        return hasContent ? address : null;
    }).filter(item => item !== null);
}

// ---------- Incomplete addresses ----------

// What an address is missing, as a list of words ([] when it looks complete)
function addressProblems(address) {
    const problems = [];
    if (address.firstName !== undefined) {
        if (!address.firstName && !address.lastName) problems.push('name');
        if (!address.address1) problems.push('street address');
        if (!address.city) problems.push('city');
        if (!address.postalCode) problems.push(currentRegion === 'US' ? 'ZIP code' : 'postcode');
    } else {
        if (!address.fullname) problems.push('name');
        if (!address.address) problems.push('street address');
        if (!address.cityStateZip) problems.push(currentRegion === 'US' ? 'city, state and ZIP' : 'town and postcode');
    }
    return problems;
}

// True when a country is the one the labels are being posted in, so it is
// not printed: the United States for US labels, the United Kingdom otherwise.
function isDomesticCountry(country) {
    const name = (country || '').trim().toLowerCase().replace(/\./g, '').replace(/\s+/g, ' ');
    const domestic = currentRegion === 'US'
        ? ['', 'us', 'usa', 'united states', 'united states of america']
        : ['', 'uk', 'gb', 'united kingdom', 'great britain'];
    return domestic.includes(name);
}

// The parts of an address as they are printed. location is the whole last
// line ("Boston, MA 02101", plus the country for mail going abroad);
// cityLine is the same without the country.
function formatAddressForLabel(addressData) {
    // Check if this is the new format (has firstName field) or old format
    if (addressData.firstName !== undefined) {
        // New format - build name line from components
        const nameParts = [];
        if (addressData.title) nameParts.push(addressData.title);
        if (addressData.firstName) nameParts.push(addressData.firstName);
        if (addressData.lastName) nameParts.push(addressData.lastName);
        if (addressData.suffix) nameParts.push(addressData.suffix);
        const fullname = nameParts.join(' ');

        // Build address lines
        let addressLine1 = addressData.address1 || '';
        let addressLine2 = addressData.address2 || '';
        const address2SameLine = addressData.address2SameLine || false;

        // Store individual components for region-specific formatting
        const city = addressData.city || '';
        const state = addressData.state || '';
        const postalCode = addressData.postalCode || '';
        const country = addressData.country || '';

        // Build US-style location line (City, State ZIP)
        const locationParts = [];
        if (city) locationParts.push(city);
        if (state) {
            if (locationParts.length > 0) {
                locationParts[locationParts.length - 1] += ',';
            }
            locationParts.push(state);
        }
        if (postalCode) locationParts.push(postalCode);
        const cityLine = locationParts.join(' ');
        const abroad = country && !isDomesticCountry(country);
        const location = abroad ? (cityLine + ' ' + country).trim() : cityLine;

        return { fullname, addressLine1, addressLine2, address2SameLine, location, cityLine, city, state, postalCode, country };
    } else {
        // Old format - use as-is for backward compatibility
        return {
            fullname: addressData.fullname || '',
            addressLine1: addressData.address || '',
            addressLine2: '',
            address2SameLine: false,
            location: addressData.cityStateZip || '',
            cityLine: addressData.cityStateZip || '',
            city: '',
            state: '',
            postalCode: '',
            country: ''
        };
    }
}

const MAX_SPREADSHEET_BYTES = 10 * 1024 * 1024;

// Read a text file (CSV, TSV). Most are UTF-8, but Excel on Windows saves
// "CSV (Comma delimited)" in the Windows-1252 character set and "Unicode
// Text" as UTF-16; read as UTF-8 those would turn José into Jos\uFFFD.
async function readTextFile(file) {
    const bytes = new Uint8Array(await file.arrayBuffer());
    if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
    if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
    try {
        return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch (e) {
        return new TextDecoder('windows-1252').decode(bytes);
    }
}

// True for Excel workbooks (.xlsx/.xls), judged by name or by the file's first bytes
async function isSpreadsheetFile(file) {
    if (/\.(xlsx|xlsm|xls)$/i.test(file.name)) return true;
    const head = new Uint8Array(await file.slice(0, 4).arrayBuffer());
    const isZip = head[0] === 0x50 && head[1] === 0x4b && head[2] === 0x03 && head[3] === 0x04;
    const isOldExcel = head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0;
    return isZip || isOldExcel;
}

// Read the first sheet of an Excel workbook as rows of cell text
function spreadsheetToRows(buffer) {
    if (typeof XLSX === 'undefined') {
        throw new Error('Excel support could not be loaded. Please save the file as CSV and try again.');
    }
    const workbook = XLSX.read(buffer, { type: 'array' });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    if (!sheet) return [];

    // raw:false gives each cell as it is displayed in Excel (keeps formatted ZIP codes)
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '', blankrows: false });
    return rows
        .map(row => row.map(cell => String(cell).replace(/\s*[\r\n\t]+\s*/g, ' ').trim()))
        .filter(row => row.some(value => value !== ''));
}

// Turn a Google Sheets link into the address Google serves that sheet from
// as CSV. Returns null if the link is not a Google Sheets link.
function googleSheetCsvUrl(link) {
    let url;
    try {
        url = new URL(link.trim());
    } catch (e) {
        return null;
    }
    if (url.protocol !== 'https:' || url.hostname !== 'docs.google.com') return null;

    // The tab that was open when the link was copied (…#gid=123 or …?gid=123)
    const gid = ((url.search + '&' + url.hash).match(/[?&#]gid=(\d+)/) || [])[1];

    // "Publish to web" links: /spreadsheets/d/e/<published id>/pubhtml
    const published = url.pathname.match(/^\/spreadsheets\/d\/e\/([A-Za-z0-9_-]+)/);
    if (published) {
        return `https://docs.google.com/spreadsheets/d/e/${published[1]}/pub?output=csv` + (gid ? `&gid=${gid}&single=true` : '');
    }

    // Ordinary share links: /spreadsheets/d/<sheet id>/edit
    const shared = url.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/([A-Za-z0-9_-]{20,})/);
    if (!shared) return null;
    return `https://docs.google.com/spreadsheets/d/${shared[1]}/export?format=csv` + (gid ? `&gid=${gid}` : '');
}

// Helper to get display text for an address (handles both old and new formats)
function getAddressDisplayText(addr) {
    const formatted = formatAddressForLabel(addr);
    // "address" is returned as HTML (it may contain a <br>), so escape the parts
    let addressDisplay = escapeHtml(formatted.addressLine1 || '');
    if (formatted.addressLine2) {
        if (formatted.address2SameLine) {
            addressDisplay += ' ' + escapeHtml(formatted.addressLine2);
        } else {
            addressDisplay += '<br>' + escapeHtml(formatted.addressLine2);
        }
    }
    return {
        name: formatted.fullname,
        address: addressDisplay,
        location: formatted.location
    };
}
