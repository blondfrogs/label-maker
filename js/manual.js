// Manual Entry tab: the list of typed-in addresses.

// Save addresses to localStorage
function saveAddressesToStorage() {
    try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(manualAddresses));
    } catch (e) {
        console.warn('Could not save to localStorage:', e);
    }
}

// Load addresses from localStorage
function loadAddressesFromStorage() {
    try {
        const saved = localStorage.getItem(STORAGE_KEY);
        if (saved) {
            manualAddresses = cleanStoredAddresses(JSON.parse(saved));
            updateAddressesList();
            if (manualAddresses.length > 0) {
                showStatus(`Restored ${manualAddresses.length} saved address${manualAddresses.length !== 1 ? 'es' : ''} from your last session.`, 'success');
            }
        }
    } catch (e) {
        console.warn('Could not load from localStorage:', e);
    }
}

// Clear all saved addresses
function clearAllAddresses() {
    if (manualAddresses.length === 0) return;
    if (confirm(`Are you sure you want to delete all ${manualAddresses.length} address${manualAddresses.length !== 1 ? 'es' : ''}? This cannot be undone.`)) {
        if (isEditing) cancelEdit();
        manualAddresses = [];
        saveAddressesToStorage();
        updateAddressesList();
        showStatus('All addresses have been cleared.', 'success');
    }
}

function updateAddressesList() {
    const section = document.getElementById('manualAddressesSection');
    const list = document.getElementById('manualAddressesList');
    const fullSheetOption = document.getElementById('manualFullSheetOption');

    if (manualAddresses.length === 0) {
        section.classList.remove('active');
        // The sheet preview and Download button must stop showing the old labels
        scheduleSheetPreview();
        return;
    }

    // Show the section
    section.classList.add('active');

    // Update stats
    updateManualStats();

    // Only show full sheet option when exactly 1 address
    if (manualAddresses.length === 1) {
        fullSheetOption.style.display = '';
        updateManualFullSheetHint();
    } else {
        fullSheetOption.style.display = 'none';
        document.getElementById('manualFullSheetCheckbox').checked = false;
    }

    // Render addresses like file upload preview
    const duplicates = findDuplicates(manualAddresses);
    list.innerHTML = manualAddresses.map((addr, index) => addressItemHtml(addr, index, 'manual-item', 'Manual', duplicates.get(index))).join('');
    showDuplicateCount('manualDuplicates', duplicates, 'manual');
    showIncompleteCount('manualWarnings', manualAddresses);
}

function updateManualStats() {
    scheduleSheetPreview();
    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const fullSheetCheckbox = document.getElementById('manualFullSheetCheckbox');
    const skipCount = getSkipCount();

    let labelCount = manualAddresses.length;
    if (fullSheetCheckbox && fullSheetCheckbox.checked && manualAddresses.length === 1) {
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

    document.getElementById('manualAddressCount').textContent = labelText;
    document.getElementById('manualPageCount').textContent = `${totalPages} page${totalPages !== 1 ? 's' : ''}`;
}

function updateManualFullSheetHint() {
    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const hint = document.getElementById('manualFullSheetHint');
    if (hint) {
        hint.textContent = `Creates ${labelsPerPage} labels of the same address (based on current template)`;
    }
}

// Edit loads address into the form for modification
function editManualAddress(index) {
    const addr = manualAddresses[index];
    clearFieldErrors();

    // Set editing state
    isEditing = true;
    editingIndex = index;
    editingSource = 'manual';

    // Update form UI to show editing mode
    document.getElementById('manualFormTitle').textContent = 'Edit Address';
    document.getElementById('manualFormButton').textContent = 'Save Address';
    document.getElementById('manualClearButton').textContent = 'Cancel';

    // Handle both old and new format
    if (addr.firstName !== undefined) {
        // New format
        document.getElementById('manualTitle').value = addr.title || '';
        document.getElementById('manualFirst').value = addr.firstName || '';
        document.getElementById('manualLast').value = addr.lastName || '';
        document.getElementById('manualSuffix').value = addr.suffix || '';
        document.getElementById('manualAddress1').value = addr.address1 || '';
        document.getElementById('manualAddress2').value = addr.address2 || '';
        document.getElementById('manualAddress2SameLine').checked = addr.address2SameLine || false;
        document.getElementById('address2Option').style.display = addr.address2 ? '' : 'none';
        document.getElementById('manualCity').value = addr.city || '';
        document.getElementById('manualState').value = addr.state || '';
        document.getElementById('manualPostalCode').value = addr.postalCode || '';
        document.getElementById('manualCountry').value = addr.country || '';
    } else {
        // Old format - parse as best we can
        const nameParts = (addr.fullname || '').split(' ');
        document.getElementById('manualTitle').value = '';
        document.getElementById('manualFirst').value = nameParts[0] || '';
        document.getElementById('manualLast').value = nameParts.slice(1).join(' ') || '';
        document.getElementById('manualSuffix').value = '';
        document.getElementById('manualAddress1').value = addr.address || '';
        document.getElementById('manualAddress2').value = '';
        document.getElementById('manualAddress2SameLine').checked = false;
        document.getElementById('address2Option').style.display = 'none';
        const place = splitCityStateZip(addr.cityStateZip);
        document.getElementById('manualCity').value = place.city;
        document.getElementById('manualState').value = place.state;
        document.getElementById('manualPostalCode').value = place.postalCode;
        document.getElementById('manualCountry').value = '';
    }

    // Scroll to form
    document.getElementById('manualSection').scrollIntoView({ behavior: 'smooth', block: 'start' });
    document.getElementById('manualFirst').focus();

    showStatus('Editing address. Click "Save Address" when done.', 'success');
}

function deleteManualAddress(index) {
    // An edit in progress would otherwise be saved over a different row
    if (isEditing) cancelEdit();
    if (manualAddresses.length === 1) {
        if (confirm('This will remove the last address. Continue?')) {
            manualAddresses = [];
            saveAddressesToStorage();
            updateAddressesList();
        }
        return;
    }
    manualAddresses.splice(index, 1);
    saveAddressesToStorage();
    updateAddressesList();
}

// Export manual addresses to CSV
function exportManualAddressesCSV() {
    if (manualAddresses.length === 0) return;
    downloadAddressesCSV(manualAddresses, 'my-addresses.csv');
    showStatus(`Exported ${manualAddresses.length} address${manualAddresses.length !== 1 ? 'es' : ''} to CSV.`, 'success');
}
