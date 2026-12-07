// Duplicate addresses: finding them in a list, flagging them in the review
// lists and removing them.

// Text that is the same for two addresses a person would call identical:
// case, punctuation and extra spaces are ignored.
function duplicateKey(address) {
    const formatted = formatAddressForLabel(address);
    return [formatted.fullname, formatted.addressLine1, formatted.addressLine2, formatted.location]
        .join('|')
        .toLowerCase()
        .replace(/[^\p{L}\p{N}|]+/gu, ' ')
        .replace(/\s+/g, ' ')
        .replace(/ ?\| ?/g, '|')
        .trim();
}

// For each address that repeats an earlier one, the index of that earlier
// address: Map { laterIndex => firstIndex }
function findDuplicates(addresses) {
    const firstSeen = new Map();
    const duplicates = new Map();
    addresses.forEach((address, index) => {
        const key = duplicateKey(address);
        if (key.replace(/\|/g, '') === '') return; // nothing to compare
        if (firstSeen.has(key)) duplicates.set(index, firstSeen.get(key));
        else firstSeen.set(key, index);
    });
    return duplicates;
}

// Show how many duplicates a list has, with a button to remove them
function showDuplicateCount(elementId, duplicates, kind) {
    const element = document.getElementById(elementId);
    if (!element) return;
    element.hidden = duplicates.size === 0;
    element.textContent = '';
    if (duplicates.size === 0) return;

    element.append(`⚠ ${duplicates.size} duplicate${duplicates.size !== 1 ? 's' : ''} `);
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'link-button';
    button.dataset.click = 'removeDuplicates';
    button.dataset.arg = kind;
    button.textContent = 'Remove';
    element.appendChild(button);
}

// Drop every address that repeats an earlier one (kind: 'upload' or 'manual')
function removeDuplicates(kind) {
    const addresses = kind === 'upload' ? previewAddresses : manualAddresses;
    const duplicates = findDuplicates(addresses);
    if (duplicates.size === 0) return;
    if (isEditing) cancelEdit();

    const kept = addresses.filter((address, index) => !duplicates.has(index));
    if (kind === 'upload') {
        previewAddresses = kept;
        uploadListEdited = true;
        saveUploadedAddressesToStorage();
        renderUploadPreviewList();
    } else {
        manualAddresses = kept;
        saveAddressesToStorage();
        updateAddressesList();
    }
    showStatus(`Removed ${duplicates.size} duplicate address${duplicates.size !== 1 ? 'es' : ''}.`, 'success');
}
