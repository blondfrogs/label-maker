// Upload File tab: loading a file or Google Sheet, the column panel, and the review list.

// Save uploaded addresses to localStorage
function saveUploadedAddressesToStorage() {
    try {
        localStorage.setItem(UPLOAD_STORAGE_KEY, JSON.stringify(previewAddresses));
    } catch (e) {
        console.warn('Could not save uploaded addresses to localStorage:', e);
    }
}

// Load uploaded addresses from localStorage
function loadUploadedAddressesFromStorage() {
    try {
        const saved = localStorage.getItem(UPLOAD_STORAGE_KEY);
        if (saved) {
            previewAddresses = cleanStoredAddresses(JSON.parse(saved));
            if (previewAddresses.length > 0) {
                showPreview(previewAddresses);
                showStatus(`Restored ${previewAddresses.length} uploaded address${previewAddresses.length !== 1 ? 'es' : ''} from your last session.`, 'success');
            }
        }
    } catch (e) {
        console.warn('Could not load uploaded addresses from localStorage:', e);
    }
}

// Clear uploaded addresses from storage
function clearUploadedAddressesFromStorage() {
    try {
        localStorage.removeItem(UPLOAD_STORAGE_KEY);
    } catch (e) {
        console.warn('Could not clear uploaded addresses from localStorage:', e);
    }
}

// File upload handlers
dropZone.addEventListener('click', () => fileInput.click());

dropZone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        fileInput.click();
    }
});

dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('dragover');
});

dropZone.addEventListener('dragleave', () => {
    dropZone.classList.remove('dragover');
});

dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    if (e.dataTransfer.files.length > 0) {
        handleFile(e.dataTransfer.files[0]);
    }
});

document.getElementById('sheetLinkInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
        e.preventDefault();
        loadSheetLink();
    }
});

fileInput.addEventListener('change', (e) => {
    if (e.target.files.length > 0) {
        handleFile(e.target.files[0]);
    }
    // Browsers do not report a change when the same file is chosen again, so
    // forget the choice: a file that was corrected and saved can be re-loaded
    fileInput.value = '';
});

// A file dropped beside the drop zone would otherwise make the browser leave
// this page to open it
for (const type of ['dragover', 'drop']) {
    window.addEventListener(type, (e) => {
        if (e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files')) e.preventDefault();
    });
}

// ---------- "How your columns were read" panel ----------

const COLUMN_FIELDS = [
    ['title', 'Title'],
    ['firstName', 'First name'],
    ['lastName', 'Last name'],
    ['suffix', 'Suffix'],
    ['fullname', 'Full name (one column)'],
    ['address1', 'Address line 1'],
    ['address2', 'Address line 2'],
    ['city', 'City'],
    ['state', 'State / County'],
    ['postalCode', 'ZIP / Postcode'],
    ['country', 'Country'],
    ['cityState', 'City and State (one column)'],
    ['cityStateZip', 'City, State and ZIP (one column)']
];

// The rows of the file or sheet that was last loaded (null once it is cleared
// or after a page reload), and which of its columns is used for each field.
let uploadedRows = null;

let uploadedColumns = null;

// True once the user has edited, deleted or de-duplicated the uploaded list,
// because re-reading the file with other columns would undo that work
let uploadListEdited = false;

function setUploadedRows(rows) {
    const panel = document.getElementById('columnMap');
    uploadedRows = rows;
    uploadListEdited = false;
    if (!rows) {
        uploadedColumns = null;
        if (panel) panel.hidden = true;
        return;
    }
    const resolved = resolveColumns(rows[0]);
    uploadedColumns = { ...resolved.columns };
    renderColumnMap(resolved.guessed);
}

function columnLetter(index) {
    return index < 26 ? String.fromCharCode(65 + index) : 'Column ' + (index + 1);
}

function renderColumnMap(guessed) {
    const panel = document.getElementById('columnMap');
    const grid = document.getElementById('columnMapGrid');
    const note = document.getElementById('columnMapNote');
    if (!panel || !grid || !uploadedRows) return;

    note.textContent = guessed
        ? 'We did not recognise your column headings, so we guessed from their order. Please check these and correct any that are wrong.'
        : 'Matched from your column headings. Change any that are wrong.';
    note.classList.toggle('column-map-warning', guessed);

    const headings = uploadedRows[0];
    const firstRow = uploadedRows[1] || [];
    grid.textContent = '';

    for (const [field, label] of COLUMN_FIELDS) {
        const wrapper = document.createElement('div');
        wrapper.className = 'column-map-field';

        const labelElement = document.createElement('label');
        labelElement.htmlFor = 'columnMap-' + field;
        labelElement.textContent = label;

        const select = document.createElement('select');
        select.id = 'columnMap-' + field;
        select.add(new Option('— not used —', ''));
        headings.forEach((heading, index) => {
            select.add(new Option(`${columnLetter(index)}: ${heading || '(no heading)'}`, String(index)));
        });
        select.value = uploadedColumns[field] === undefined ? '' : String(uploadedColumns[field]);

        const example = document.createElement('span');
        example.className = 'column-map-example';
        const showExample = () => {
            const value = uploadedColumns[field] === undefined ? '' : firstRow[uploadedColumns[field]] || '';
            example.textContent = value ? 'e.g. ' + value : '';
        };
        showExample();

        select.addEventListener('change', () => {
            if (uploadListEdited && !confirm('Changing a column re-reads your file and undoes the edits, deletions and duplicate removals you made in the list below. Continue?')) {
                // Put the dropdown back as it was
                select.value = uploadedColumns[field] === undefined ? '' : String(uploadedColumns[field]);
                return;
            }
            if (select.value === '') delete uploadedColumns[field];
            else uploadedColumns[field] = Number(select.value);
            showExample();
            applyColumnMap();
        });

        wrapper.append(labelElement, select, example);
        grid.appendChild(wrapper);
    }

    panel.hidden = false;
    panel.open = guessed;
}

// Re-read the loaded rows with the user's column choices
function applyColumnMap() {
    if (!uploadedRows) return;
    if (isEditing && editingSource === 'upload') cancelEdit();

    previewAddresses = parseRows(uploadedRows, uploadedColumns);
    uploadListEdited = false;
    saveUploadedAddressesToStorage();
    renderUploadPreviewList();

    const count = previewAddresses.length;
    if (count > 0) {
        showStatus(`Now reading ${count} address${count !== 1 ? 'es' : ''} with your column choices.`, 'success');
    } else {
        showStatus('No addresses found with those column choices.', 'error');
    }
}

// Show the addresses in rows that came from a file or a Google Sheet
function useLoadedRows(loadedRows, source) {
    const { rows, added: headingsAdded } = ensureHeaderRow(loadedRows);
    const addresses = parseRows(rows);
    if (addresses.length === 0) {
        showStatus(`No valid addresses found in ${source}. Please check the format.`, 'error');
        return;
    }

    // An edit of the list being replaced must not be saved into the new one
    if (isEditing && editingSource === 'upload') cancelEdit();

    // Store addresses for preview and save to storage
    previewAddresses = addresses;
    saveUploadedAddressesToStorage();
    showPreview(addresses);
    setUploadedRows(rows);

    const incomplete = addresses.filter(address => addressProblems(address).length > 0).length;
    let message = `Found ${addresses.length} address${addresses.length !== 1 ? 'es' : ''}. Review them below, then download your PDF in step 3.`;
    if (incomplete > 0) {
        message += ` ${incomplete} look${incomplete === 1 ? 's' : ''} incomplete.`;
    }
    const duplicateCount = findDuplicates(addresses).size;
    if (duplicateCount > 0) {
        message += ` ${duplicateCount} ${duplicateCount === 1 ? 'is a duplicate' : 'are duplicates'}.`;
    }
    if (headingsAdded) {
        message += ' Your file has no heading row, so the first row was read as an address.';
    }
    showStatus(message, 'success');
}

// Download a link-shared Google Sheet and load its addresses
async function loadSheetLink() {
    const input = document.getElementById('sheetLinkInput');
    const button = document.getElementById('sheetLinkButton');
    // One load at a time: pressing Enter again must not start a second one
    // whose answer could arrive later and replace the newer sheet
    if (button.disabled) return;
    const csvUrl = googleSheetCsvUrl(input.value);
    if (!csvUrl) {
        showStatus('That does not look like a Google Sheets link. It should start with https://docs.google.com/spreadsheets/', 'error');
        return;
    }

    showStatus('Loading the sheet from Google...', 'processing');
    button.disabled = true;
    try {
        // No cookies or referrer are sent, so only sheets anyone can open will load
        const response = await fetch(csvUrl, { credentials: 'omit', referrerPolicy: 'no-referrer', cache: 'no-store' });
        const contentType = response.headers.get('content-type') || '';
        if (!response.ok || !/^text\/csv/i.test(contentType)) {
            throw new Error(`Unexpected response (${response.status} ${contentType})`);
        }
        const text = await response.text();
        if (text.length > MAX_SPREADSHEET_BYTES) {
            showStatus('That sheet is too large. Please use one under 10 MB.', 'error');
            return;
        }
        useLoadedRows(parseDelimited(text), 'that sheet');
    } catch (error) {
        console.warn('Could not load Google Sheet:', error);
        showStatus('Could not read that sheet. In Google Sheets, click Share and set General access to "Anyone with the link", then try again. Or use File → Download → CSV and upload the file.', 'error');
    } finally {
        button.disabled = false;
    }
}

async function handleFile(file) {
    showStatus('Processing file...', 'processing');

    try {
        let rows;
        if (await isSpreadsheetFile(file)) {
            if (file.size > MAX_SPREADSHEET_BYTES) {
                showStatus('That spreadsheet is too large. Please use a file under 10 MB.', 'error');
                return;
            }
            rows = spreadsheetToRows(await file.arrayBuffer());
        } else {
            rows = parseDelimited(await readTextFile(file));
        }

        useLoadedRows(rows, 'file');

    } catch (error) {
        console.error(error);
        showStatus('Error processing file: ' + error.message, 'error');
    }
}

function showPreview(addresses) {
    const previewSection = document.getElementById('previewSection');
    const previewList = document.getElementById('previewList');
    const fullSheetOption = document.getElementById('uploadFullSheetOption');
    const fullSheetCheckbox = document.getElementById('uploadFullSheetCheckbox');

    // Show/hide full sheet option based on address count
    if (addresses.length === 1) {
        fullSheetOption.style.display = '';
        updateUploadFullSheetHint();
    } else {
        fullSheetOption.style.display = 'none';
        fullSheetCheckbox.checked = false;
    }

    // Update stats
    updateUploadPreviewStats();

    // Build preview list with edit/delete buttons
    renderUploadPreviewList();

    // Show preview section
    previewSection.classList.add('active');
}

function renderUploadPreviewList() {
    const previewList = document.getElementById('previewList');
    const duplicates = findDuplicates(previewAddresses);
    previewList.innerHTML = previewAddresses.map((addr, index) => addressItemHtml(addr, index, 'upload-preview', 'Upload', duplicates.get(index))).join('');
    showDuplicateCount('previewDuplicates', duplicates, 'upload');
    showIncompleteCount('previewWarnings', previewAddresses);

    // Update full sheet visibility
    const fullSheetOption = document.getElementById('uploadFullSheetOption');
    if (previewAddresses.length === 1) {
        fullSheetOption.style.display = '';
    } else {
        fullSheetOption.style.display = 'none';
        document.getElementById('uploadFullSheetCheckbox').checked = false;
    }

    updateUploadPreviewStats();
}

function editUploadAddress(index) {
    const addr = previewAddresses[index];
    clearFieldErrors();

    // Set editing state
    isEditing = true;
    editingIndex = index;
    editingSource = 'upload';

    // Show inline edit form
    const editForm = document.getElementById('uploadEditForm');
    editForm.style.display = '';

    // Load address into upload edit form
    if (addr.firstName !== undefined) {
        // New format
        document.getElementById('uploadEditTitle').value = addr.title || '';
        document.getElementById('uploadEditFirst').value = addr.firstName || '';
        document.getElementById('uploadEditLast').value = addr.lastName || '';
        document.getElementById('uploadEditSuffix').value = addr.suffix || '';
        document.getElementById('uploadEditAddress1').value = addr.address1 || '';
        document.getElementById('uploadEditAddress2').value = addr.address2 || '';
        document.getElementById('uploadEditAddress2SameLine').checked = addr.address2SameLine || false;
        document.getElementById('uploadEditAddress2Option').style.display = addr.address2 ? '' : 'none';
        document.getElementById('uploadEditCity').value = addr.city || '';
        document.getElementById('uploadEditState').value = addr.state || '';
        document.getElementById('uploadEditPostalCode').value = addr.postalCode || '';
        document.getElementById('uploadEditCountry').value = addr.country || '';
    } else {
        // Old format - parse as best we can
        const nameParts = (addr.fullname || '').split(' ');
        document.getElementById('uploadEditTitle').value = '';
        document.getElementById('uploadEditFirst').value = nameParts[0] || '';
        document.getElementById('uploadEditLast').value = nameParts.slice(1).join(' ') || '';
        document.getElementById('uploadEditSuffix').value = '';
        document.getElementById('uploadEditAddress1').value = addr.address || '';
        document.getElementById('uploadEditAddress2').value = '';
        document.getElementById('uploadEditAddress2SameLine').checked = false;
        document.getElementById('uploadEditAddress2Option').style.display = 'none';
        const place = splitCityStateZip(addr.cityStateZip);
        document.getElementById('uploadEditCity').value = place.city;
        document.getElementById('uploadEditState').value = place.state;
        document.getElementById('uploadEditPostalCode').value = place.postalCode;
        document.getElementById('uploadEditCountry').value = '';
    }

    // Update form labels for region
    updateUploadEditFormLabels();

    // Scroll to form and focus
    editForm.scrollIntoView({ behavior: 'smooth', block: 'start' });
    document.getElementById('uploadEditFirst').focus();

    showStatus('Editing address. Click "Save Address" when done.', 'success');
}

function updateUploadEditFormLabels() {
    const isUS = currentRegion === 'US';
    const config = isUS ? {
        stateLabel: 'State',
        statePlaceholder: 'NY',
        postalLabel: 'ZIP Code *',
        postalPlaceholder: '10001',
        cityPlaceholder: 'New York',
        countryPlaceholder: 'USA',
        address2Hint: 'Per USPS, some addresses require this'
    } : {
        stateLabel: 'County/Region',
        statePlaceholder: 'Greater London',
        postalLabel: 'Postcode *',
        postalPlaceholder: 'SW1A 1AA',
        cityPlaceholder: 'London',
        countryPlaceholder: 'United Kingdom',
        address2Hint: 'Some addresses may require this on one line'
    };

    const stateLabel = document.getElementById('uploadEditStateLabel');
    const postalLabel = document.getElementById('uploadEditPostalLabel');
    const state = document.getElementById('uploadEditState');
    const postalCode = document.getElementById('uploadEditPostalCode');
    const city = document.getElementById('uploadEditCity');
    const country = document.getElementById('uploadEditCountry');
    const hint = document.getElementById('uploadEditAddress2Hint');

    if (stateLabel) stateLabel.textContent = config.stateLabel;
    if (postalLabel) postalLabel.textContent = config.postalLabel;
    if (state) state.placeholder = config.statePlaceholder;
    if (postalCode) postalCode.placeholder = config.postalPlaceholder;
    if (city) city.placeholder = config.cityPlaceholder;
    if (country) country.placeholder = config.countryPlaceholder;
    if (hint) hint.textContent = config.address2Hint;
}

function deleteUploadAddress(index) {
    // An edit in progress would otherwise be saved over a different row
    if (isEditing) cancelEdit();
    if (previewAddresses.length === 1) {
        if (confirm('This will remove the last address and cancel the preview. Continue?')) {
            cancelPreview();
        }
        return;
    }
    previewAddresses.splice(index, 1);
    uploadListEdited = true;
    saveUploadedAddressesToStorage();
    renderUploadPreviewList();
}

function updateUploadFullSheetHint() {
    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const hint = document.getElementById('uploadFullSheetHint');
    if (hint) {
        hint.textContent = `Creates ${labelsPerPage} labels of the same address (based on current template)`;
    }
}

function updateUploadPreviewStats() {
    scheduleSheetPreview();
    if (previewAddresses.length === 0) {
        // Nothing to count (the list was cleared, or the column choices match no rows)
        document.getElementById('previewCount').textContent = '0 labels';
        document.getElementById('previewPages').textContent = '0 pages';
        return;
    }

    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const fullSheetCheckbox = document.getElementById('uploadFullSheetCheckbox');
    const skipCount = getSkipCount();

    let labelCount = previewAddresses.length;
    if (fullSheetCheckbox && fullSheetCheckbox.checked && previewAddresses.length === 1) {
        labelCount = labelsPerPage - skipCount; // Full sheet minus skipped
    }

    // Label printers print each address as many times as "Copies" says
    labelCount *= getRollCopies();

    // Total positions needed = skipped + actual labels
    const totalPositions = skipCount + labelCount;
    const totalPages = Math.ceil(totalPositions / labelsPerPage);

    let labelText = `${labelCount} label${labelCount !== 1 ? 's' : ''}`;
    if (skipCount > 0) {
        labelText += ` (skip ${skipCount})`;
    }

    document.getElementById('previewCount').textContent = labelText;
    document.getElementById('previewPages').textContent = `${totalPages} page${totalPages !== 1 ? 's' : ''}`;
}

function cancelPreview() {
    if (isEditing && editingSource === 'upload') cancelEdit();
    previewAddresses = [];
    clearUploadedAddressesFromStorage();
    document.getElementById('previewSection').classList.remove('active');
    document.getElementById('previewList').innerHTML = '';
    document.getElementById('uploadFullSheetOption').style.display = 'none';
    document.getElementById('uploadFullSheetCheckbox').checked = false;
    fileInput.value = '';
    status.style.display = 'none';
    setUploadedRows(null);
    scheduleSheetPreview();
}

// Export uploaded addresses to CSV
function exportUploadedAddressesCSV() {
    if (previewAddresses.length === 0) return;
    downloadAddressesCSV(previewAddresses, 'updated-addresses.csv');
    showStatus(`Exported ${previewAddresses.length} address${previewAddresses.length !== 1 ? 'es' : ''} to CSV.`, 'success');
}
