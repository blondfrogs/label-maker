// Start-up: wires buttons and inputs to their actions, tabs, and page initialisation. Loaded last.

// Show when the site was last updated, using the date the web server reports
// for this page (on GitHub Pages that is the time of the last deployment).
function showUpdatedDate() {
    const holder = document.getElementById('updatedAt');
    const dateElement = document.getElementById('updatedAtDate');
    if (!holder || !dateElement) return;

    const modified = new Date(document.lastModified);
    // When the server reports no date, browsers substitute the current time,
    // which would be misleading, so show nothing in that case.
    if (isNaN(modified) || Math.abs(Date.now() - modified.getTime()) < 5000) return;

    dateElement.dateTime = modified.toISOString();
    dateElement.textContent = modified.toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' });
    holder.title = 'Last updated ' + modified.toLocaleString();
    holder.hidden = false;
}

// Buttons and inputs declare what they do with data-click / data-change
// attributes instead of inline onclick="..." handlers, so the page can run
// under a Content-Security-Policy that blocks inline script.
const CLICK_ACTIONS = {
    setRegion: arg => setRegion(arg),
    switchTab: arg => switchTab(arg),
    selectIcon: arg => selectIcon(arg),
    pickIconColor: arg => {
        document.getElementById('iconColor').value = arg;
        setIconColor(arg);
    },
    chooseCustomIcon: () => document.getElementById('customIconInput').click(),
    editUploadAddress: arg => editUploadAddress(Number(arg)),
    deleteUploadAddress: arg => deleteUploadAddress(Number(arg)),
    editManualAddress: arg => editManualAddress(Number(arg)),
    deleteManualAddress: arg => deleteManualAddress(Number(arg)),
    resetSkipLabels: () => resetSkipLabels(),
    downloadExampleCSV: () => downloadExampleCSV(),
    downloadExampleExcel: () => downloadExampleExcel(),
    saveAddress: () => saveAddress(),
    cancelEdit: () => cancelEdit(),
    cancelPreview: () => cancelPreview(),
    exportUploadedAddressesCSV: () => exportUploadedAddressesCSV(),
    clearAllAddresses: () => clearAllAddresses(),
    exportManualAddressesCSV: () => exportManualAddressesCSV(),
    toggleIconOptions: () => toggleIconOptions(),
    toggleEmojiPicker: () => toggleEmojiPicker(),
    clearEmoji: () => clearEmoji(),
    clearCustomIcon: () => clearCustomIcon(),
    resetIconPosition: () => resetIconPosition(),
    downloadPdf: () => downloadPdf(),
    showSampleSheet: () => setSampleSheet(true),
    hideSampleSheet: () => setSampleSheet(false),
    removeDuplicates: arg => removeDuplicates(arg),
    previewPrevPage: () => changeSheetPreviewPage(-1),
    previewNextPage: () => changeSheetPreviewPage(1),
    clearReturnForm: () => clearReturnForm(),
    forgetSavedData: () => forgetSavedData(),
    loadSheetLink: () => loadSheetLink()
};

const CHANGE_ACTIONS = {
    updateFontFromGlobal: () => updateFontFromGlobal(),
    updateTextOptions: () => updateTextOptions(),
    updateUploadPreviewStats: () => updateUploadPreviewStats(),
    updateManualStats: () => updateManualStats(),
    setIconColor: value => setIconColor(value),
    setIconPosition: value => setIconPosition(value),
    toggleSnap: value => toggleSnap(value),
    setIconSize: value => setIconSize(value)
};

function setupActionHandlers() {
    document.addEventListener('click', (e) => {
        const el = e.target.closest('[data-click]');
        if (!el) return;
        const action = CLICK_ACTIONS[el.dataset.click];
        if (!action) return;
        if (el.tagName === 'A') e.preventDefault();
        action(el.dataset.arg);
    });

    // Enter/Space activates controls that are not native buttons or links
    document.addEventListener('keydown', (e) => {
        const el = e.target;
        if (e.key === 'Enter' || e.key === ' ') {
            if (!el.matches || !el.matches('[data-click]') || /^(BUTTON|A|INPUT|SELECT|TEXTAREA)$/.test(el.tagName)) return;
            const action = CLICK_ACTIONS[el.dataset.click];
            if (!action) return;
            e.preventDefault();
            action(el.dataset.arg);
            return;
        }

        // Arrow keys move between the tabs
        if (el.matches && el.matches('[role="tab"]')) {
            const tabs = Array.from(document.querySelectorAll('.tab-button'));
            const current = tabs.indexOf(el);
            let next = -1;
            if (e.key === 'ArrowRight') next = (current + 1) % tabs.length;
            else if (e.key === 'ArrowLeft') next = (current - 1 + tabs.length) % tabs.length;
            else if (e.key === 'Home') next = 0;
            else if (e.key === 'End') next = tabs.length - 1;
            if (next < 0) return;
            e.preventDefault();
            switchTab(tabs[next].dataset.arg);
            tabs[next].focus();
        }
    });

    // A highlighted field stops being highlighted once something is typed in it
    document.addEventListener('input', (e) => {
        if (e.target.classList && e.target.classList.contains('field-error') && e.target.value.trim()) {
            setFieldError(e.target, false);
        }

        // Controls that should act while they are being moved (sliders) use data-input
        const live = e.target.closest ? e.target.closest('[data-input]') : null;
        if (live && CHANGE_ACTIONS[live.dataset.input]) {
            CHANGE_ACTIONS[live.dataset.input](live.value);
        }
    });

    document.addEventListener('change', (e) => {
        const el = e.target.closest('[data-change]');
        if (!el) return;
        const action = CHANGE_ACTIONS[el.dataset.change];
        if (!action) return;
        action(el.dataset.pass === 'checked' ? el.checked : el.value);
    });
}

// Initialize on page load
document.addEventListener('DOMContentLoaded', () => {
    setupActionHandlers();

    // Keep the footer copyright year current
    const copyrightYear = document.getElementById('copyrightYear');
    if (copyrightYear) copyrightYear.textContent = new Date().getFullYear();
    showUpdatedDate();

    // Google refuses sheet downloads to a page opened straight from disk, so
    // only offer the link box when the page is served from a website.
    if (location.protocol === 'file:') {
        document.getElementById('sheetLink').style.display = 'none';
    }
    // Initialize templates dropdown, form labels, and format example (before loading region which may change them)
    updateTemplateDropdown();
    updateFormLabels();
    updateUploadEditFormLabels();
    updateFormatExample();
    loadRegionFromStorage();
    setupLabelPrinterOptions();
    loadSettings();
    loadAddressesFromStorage();
    loadUploadedAddressesFromStorage();
    loadReturnAddressFromStorage();
    setupAddress2Listeners();
    updateReturnTemplateInfo();
    updateSkipLabelsMax();
    setupSkipLabelsListener();
    updateSkipExample();
    setupCustomIconUpload();
    preloadIcons();
    setupReturnAddressPreviewListeners();
    setupIconDragDrop();
    setupStyleOptionListeners();
    setupEmojiPicker();
    updateLabelPreview();
    loadReturnIcon();

    // Re-center preview text after fonts and layout are fully loaded
    setTimeout(() => updateLabelPreview(), 100);
});

// Also update preview after all resources (fonts, images) are loaded
window.addEventListener('load', () => {
    updateLabelPreview();
});

// Remove every address this browser has remembered (manual, uploaded and return)
function forgetSavedData() {
    if (!confirm('Remove all addresses saved in this browser? This cannot be undone.')) return;

    cancelEdit();
    manualAddresses = [];
    updateAddressesList();
    cancelPreview();
    clearReturnForm();
    // The icon or image chosen for return labels goes too, with its colour, size and position
    resetReturnIcon();
    try {
        [STORAGE_KEY, UPLOAD_STORAGE_KEY, RETURN_STORAGE_KEY].forEach(key => localStorage.removeItem(key));
    } catch (e) {
        console.warn('Could not clear saved addresses:', e);
    }
    updateLabelPreview();
    // Last, so that the refresh above does not save the icon settings again
    clearSavedReturnIcon();
    showStatus('Saved addresses have been removed from this browser.', 'success');
}

function switchTab(tab) {
    const sectionIds = { upload: 'uploadSection', manual: 'manualSection', return: 'returnSection' };
    const section = document.getElementById(sectionIds[tab]);
    if (!section || section.classList.contains('active')) return;

    // An address being edited belongs to the tab being left
    if (isEditing) cancelEdit();

    document.querySelectorAll('.tab-button').forEach(btn => {
        const isActive = btn.dataset.arg === tab;
        btn.classList.toggle('active', isActive);
        btn.setAttribute('aria-selected', isActive ? 'true' : 'false');
        btn.tabIndex = isActive ? 0 : -1;
    });
    document.querySelectorAll('.input-section').forEach(el => {
        el.classList.toggle('active', el === section);
    });

    // A message about one tab should not linger on another
    status.style.display = 'none';

    sheetPreviewPage = 0;
    scheduleSheetPreview();
}
