// Shared by the Upload and Manual tabs: review-list rows, the add/edit form, and CSV export.

// Setup address2 field listeners to show/hide same-line option
function setupAddress2Listeners() {
    const manualAddr2 = document.getElementById('manualAddress2');
    const returnAddr2 = document.getElementById('returnAddress2');
    const uploadEditAddr2 = document.getElementById('uploadEditAddress2');

    if (manualAddr2) {
        manualAddr2.addEventListener('input', () => {
            const option = document.getElementById('address2Option');
            option.style.display = manualAddr2.value.trim() ? '' : 'none';
        });
    }

    if (returnAddr2) {
        returnAddr2.addEventListener('input', () => {
            const option = document.getElementById('returnAddress2Option');
            option.style.display = returnAddr2.value.trim() ? '' : 'none';
        });
    }

    if (uploadEditAddr2) {
        uploadEditAddr2.addEventListener('input', () => {
            const option = document.getElementById('uploadEditAddress2Option');
            option.style.display = uploadEditAddr2.value.trim() ? '' : 'none';
        });
    }
}

// Addresses read back from the browser's storage: anything that is not a
// list of addresses (damaged, or written by something else) is dropped, so
// it cannot break the page on every visit.
function cleanStoredAddresses(value) {
    if (!Array.isArray(value)) return [];
    return value.filter(address =>
        address && typeof address === 'object' && !Array.isArray(address) &&
        Object.values(address).every(part => typeof part === 'string' || typeof part === 'boolean'));
}

// One row of a review list (uploaded or manual addresses)
// duplicateOf is the index of an earlier, identical address (undefined if there is none)
function addressItemHtml(address, index, idPrefix, kind, duplicateOf) {
    const display = getAddressDisplayText(address);
    const problems = addressProblems(address);
    let warning = problems.length > 0
        ? `<div class="preview-item-warning">⚠ Missing ${escapeHtml(problems.join(', '))}</div>`
        : '';
    if (duplicateOf !== undefined) {
        warning += `<div class="preview-item-warning preview-item-duplicate">⚠ Same as address #${duplicateOf + 1}</div>`;
    }
    return `
        <div class="preview-item${warning ? ' has-warning' : ''}" id="${idPrefix}-${index}">
            <div class="preview-item-content">
                <div class="preview-item-number">Address #${index + 1}</div>
                <div class="preview-item-name">${escapeHtml(display.name)}</div>
                <div class="preview-item-details">${display.address}<br>${escapeHtml(display.location)}</div>
                ${warning}
            </div>
            <div class="preview-item-actions">
                <button class="btn-edit" data-click="edit${kind}Address" data-arg="${index}">Edit</button>
                <button class="btn-delete" data-click="delete${kind}Address" data-arg="${index}">Delete</button>
            </div>
        </div>
    `;
}

// Show how many addresses in a list are incomplete
function showIncompleteCount(elementId, addresses) {
    const element = document.getElementById(elementId);
    if (!element) return;
    const count = addresses.filter(address => addressProblems(address).length > 0).length;
    element.textContent = count > 0 ? `⚠ ${count} incomplete` : '';
    element.hidden = count === 0;
}

// Manual entry functions
function saveAddress() {
    // Determine which form we're using based on editing source
    const prefix = (isEditing && editingSource === 'upload') ? 'uploadEdit' : 'manual';

    const title = document.getElementById(prefix + 'Title').value.trim();
    const firstName = document.getElementById(prefix + 'First').value.trim();
    const lastName = document.getElementById(prefix + 'Last').value.trim();
    const suffix = document.getElementById(prefix + 'Suffix').value.trim();
    const address1 = document.getElementById(prefix + 'Address1').value.trim();
    const address2 = document.getElementById(prefix + 'Address2').value.trim();
    const address2SameLine = document.getElementById(prefix + 'Address2SameLine').checked;
    const city = document.getElementById(prefix + 'City').value.trim();
    const state = document.getElementById(prefix + 'State').value.trim();
    const postalCode = document.getElementById(prefix + 'PostalCode').value.trim();
    const country = document.getElementById(prefix + 'Country').value.trim();

    // Validate required fields - State/County is optional (supports international addresses)
    // One name is enough ("Costco", "The Smiths"): only ask for both when both are empty
    const required = firstName || lastName ? ['Address1', 'City', 'PostalCode'] : ['First', 'Last', 'Address1', 'City', 'PostalCode'];
    clearFieldErrors();
    if (!checkRequiredFields(required.map(name => prefix + name))) {
        return;
    }

    const addressData = {
        title, firstName, lastName, suffix,
        address1, address2, address2SameLine,
        city, state, postalCode, country
    };

    if (isEditing) {
        if (editingSource === 'upload') {
            // Update the uploaded address at the original index
            previewAddresses[editingIndex] = addressData;
            uploadListEdited = true;
            saveUploadedAddressesToStorage();
            renderUploadPreviewList();
            showStatus('Address updated successfully.', 'success');
        } else if (editingSource === 'manual') {
            // Update the manual address at the original index
            manualAddresses[editingIndex] = addressData;
            saveAddressesToStorage();
            updateAddressesList();
            showStatus('Address updated successfully.', 'success');
        }
    } else {
        // Adding new address to manual list
        manualAddresses.push(addressData);
        saveAddressesToStorage();
        updateAddressesList();
        showStatus('Address added successfully.', 'success');
    }

    cancelEdit();
}

// Remove the "missing" highlight from every field of the add and edit forms
function clearFieldErrors() {
    document.querySelectorAll('#manualSection .field-error, #uploadEditForm .field-error').forEach(input => setFieldError(input, false));
}

function cancelEdit() {
    clearFieldErrors();

    // Reset editing state
    isEditing = false;
    editingIndex = -1;
    editingSource = null;

    // Reset manual form UI
    document.getElementById('manualFormTitle').textContent = 'Add Address';
    document.getElementById('manualFormButton').textContent = 'Add Address';
    document.getElementById('manualClearButton').textContent = 'Clear';

    // Clear manual form
    document.getElementById('manualTitle').value = '';
    document.getElementById('manualFirst').value = '';
    document.getElementById('manualLast').value = '';
    document.getElementById('manualSuffix').value = '';
    document.getElementById('manualAddress1').value = '';
    document.getElementById('manualAddress2').value = '';
    document.getElementById('manualAddress2SameLine').checked = false;
    document.getElementById('address2Option').style.display = 'none';
    document.getElementById('manualCity').value = '';
    document.getElementById('manualState').value = '';
    document.getElementById('manualPostalCode').value = '';
    document.getElementById('manualCountry').value = '';

    // Hide and clear upload edit form
    const uploadEditForm = document.getElementById('uploadEditForm');
    if (uploadEditForm) {
        uploadEditForm.style.display = 'none';
        document.getElementById('uploadEditTitle').value = '';
        document.getElementById('uploadEditFirst').value = '';
        document.getElementById('uploadEditLast').value = '';
        document.getElementById('uploadEditSuffix').value = '';
        document.getElementById('uploadEditAddress1').value = '';
        document.getElementById('uploadEditAddress2').value = '';
        document.getElementById('uploadEditAddress2SameLine').checked = false;
        document.getElementById('uploadEditAddress2Option').style.display = 'none';
        document.getElementById('uploadEditCity').value = '';
        document.getElementById('uploadEditState').value = '';
        document.getElementById('uploadEditPostalCode').value = '';
        document.getElementById('uploadEditCountry').value = '';
    }
}

// Legacy function name for backwards compatibility
function clearForm() {
    cancelEdit();
}

// Helper function to download addresses as CSV
function downloadAddressesCSV(addresses, filename) {
    const header = ['Title', 'First Name', 'Last Name', 'Suffix', 'Address 1', 'Address 2', 'City', 'State', 'Postal Code', 'Country'];

    const escapeCsvField = (field) => {
        const str = field || '';
        if (str.includes(',') || str.includes('"') || str.includes('\n')) {
            return '"' + str.replace(/"/g, '""') + '"';
        }
        return str;
    };

    const rows = addresses.map(addr => {
        // Handle both old and new format
        if (addr.firstName !== undefined) {
            // New format
            return [
                escapeCsvField(addr.title),
                escapeCsvField(addr.firstName),
                escapeCsvField(addr.lastName),
                escapeCsvField(addr.suffix),
                escapeCsvField(addr.address1),
                escapeCsvField(addr.address2),
                escapeCsvField(addr.city),
                escapeCsvField(addr.state),
                escapeCsvField(addr.postalCode),
                escapeCsvField(addr.country)
            ].join(',');
        } else {
            // Old format - convert to new header format as best we can
            const nameParts = (addr.fullname || '').split(' ');
            const place = splitCityStateZip(addr.cityStateZip);
            return [
                '', // title
                escapeCsvField(nameParts[0] || ''),
                escapeCsvField(nameParts.slice(1).join(' ') || ''),
                '', // suffix
                escapeCsvField(addr.address),
                '', // address2
                escapeCsvField(place.city),
                escapeCsvField(place.state),
                escapeCsvField(place.postalCode),
                ''  // country
            ].join(',');
        }
    });

    const csvContent = [header.join(','), ...rows].join('\n');
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);

    link.setAttribute('href', url);
    link.setAttribute('download', filename);
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
}
