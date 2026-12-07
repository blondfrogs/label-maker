// Step 2: paper size, label template, Skip Labels and font.

// The font picker changed
function updateFontFromGlobal() {
    updateGlobalFontPreview();
    updateLabelPreview();
    saveSettings();
}

// The text position or text size changed
function updateTextOptions() {
    updateLabelPreview();
    saveSettings();
}

// Update global font preview text
function updateGlobalFontPreview() {
    const select = document.getElementById('globalFontSelect');
    const previewText = document.getElementById('globalFontPreviewText');
    const selectedText = document.getElementById('globalStyleOptionsSelected');
    if (!select) return;

    const fontMap = {
        'helvetica': 'Helvetica, Arial, sans-serif',
        'times': '"Times New Roman", Times, serif',
        'courier': '"Courier New", Courier, monospace'
    };

    const fontNames = {
        'helvetica': 'Helvetica',
        'times': 'Times New Roman',
        'courier': 'Courier'
    };

    if (previewText) {
        previewText.style.fontFamily = fontMap[select.value] || fontMap['helvetica'];
    }

    if (selectedText) {
        selectedText.textContent = '(' + (fontNames[select.value] || 'Helvetica') + ')';
    }
}

templateSelect.addEventListener('change', (e) => {
    currentTemplate = e.target.value;
    applyTemplateChange();
    saveSettings();
});

// Refresh everything that depends on which template is chosen
function applyTemplateChange() {
    updateManualFullSheetHint();
    updateManualStats();
    updateUploadFullSheetHint();
    updateUploadPreviewStats();
    updateReturnTemplateInfo();
    updateSkipLabelsMax();
    updateSkipExample();
    updateTemplateKind();
    updateLabelPreview();
}

// ---------- Remembering the template, font and text choices between visits ----------

const SETTINGS_STORAGE_KEY = 'labelMakerSettings';
let settingsLoaded = false;

function saveSettings() {
    // Nothing is saved until the saved choices have been read, so that start-up
    // defaults cannot overwrite them
    if (!settingsLoaded) return;
    try {
        localStorage.setItem(SETTINGS_STORAGE_KEY, JSON.stringify({
            template: currentTemplate,
            font: document.getElementById('globalFontSelect').value,
            textPosition: document.getElementById('textPosition').value,
            textSize: document.getElementById('textSize').value
        }));
    } catch (e) {
        console.warn('Could not save settings:', e);
    }
}

// Put back the choices from the last visit (call after the paper size has been loaded)
function loadSettings() {
    try {
        const saved = JSON.parse(localStorage.getItem(SETTINGS_STORAGE_KEY) || 'null') || {};

        // Only accept values that are still real choices
        for (const [id, value] of [['globalFontSelect', saved.font], ['textPosition', saved.textPosition], ['textSize', saved.textSize]]) {
            const select = document.getElementById(id);
            if (typeof value === 'string' && Array.from(select.options).some(option => option.value === value)) {
                select.value = value;
            }
        }
        updateGlobalFontPreview();

        if (typeof saved.template === 'string' && TEMPLATES[saved.template]) {
            currentTemplate = saved.template;
            templateSelect.value = currentTemplate;
        }
        applyTemplateChange();
    } catch (e) {
        console.warn('Could not load settings:', e);
    }
    settingsLoaded = true;
}

// Draw the little picture that explains Skip Labels: the top of the chosen
// sheet with the skipped positions marked as used and the rest numbered in
// printing order. With Skip Labels at 0 it shows an example of skipping 4.
function updateSkipExample() {
    const svg = document.getElementById('skipExampleSvg');
    const caption = document.getElementById('skipExampleCaption');
    const template = TEMPLATES[currentTemplate];
    if (!svg || !caption || !template) return;

    const total = template.cols * template.rows;
    const actual = getSkipCount();
    const skipped = actual > 0 ? actual : Math.min(4, total - 1);

    // Show enough rows to include the first few printed labels
    const rows = Math.min(template.rows, Math.max(3, Math.ceil((skipped + 1) / template.cols) + 1));
    const cellWidth = 270 / template.cols;
    const cellHeight = Math.max(18, Math.min(cellWidth * (template.height / template.width), 60));
    const gap = 5;
    const width = 270 + gap * (template.cols + 1);
    const height = rows * cellHeight + gap * (rows + 1) + (rows < template.rows ? 8 : 0);

    const make = (name, attributes, text) => {
        const element = document.createElementNS('http://www.w3.org/2000/svg', name);
        for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
        if (text !== undefined) element.textContent = text;
        return element;
    };

    svg.textContent = '';
    svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
    svg.setAttribute('width', width);
    svg.setAttribute('height', height);
    svg.appendChild(make('rect', { x: 0.5, y: 0.5, width: width - 1, height: height - 1, rx: 4, fill: '#ffffff', stroke: '#d5d9e0' }));

    const fontSize = Math.min(12, cellHeight * 0.55);
    for (let row = 0; row < rows; row++) {
        for (let col = 0; col < template.cols; col++) {
            const index = row * template.cols + col;
            const used = index < skipped;
            const x = gap + col * (cellWidth + gap);
            const y = gap + row * (cellHeight + gap);
            svg.appendChild(make('rect', {
                x, y, width: cellWidth, height: cellHeight, rx: 3,
                fill: used ? '#e3e6eb' : '#eef1ff',
                stroke: used ? '#b9bfc9' : '#667eea',
                'stroke-dasharray': used ? '3 2' : 'none'
            }));
            svg.appendChild(make('text', {
                x: x + cellWidth / 2, y: y + cellHeight / 2, 'text-anchor': 'middle', 'dominant-baseline': 'central',
                'font-size': fontSize, 'font-family': 'Helvetica, Arial, sans-serif',
                fill: used ? '#8a919c' : '#3f51b5', 'font-weight': used ? 'normal' : 'bold'
            }, used ? 'used' : `Label ${index - skipped + 1}`));
        }
    }

    const ordinal = n => {
        const lastTwo = n % 100;
        if (lastTwo >= 11 && lastTwo <= 13) return n + 'th';
        return n + (['th', 'st', 'nd', 'rd'][n % 10] || 'th');
    };
    const blank = `${skipped} position${skipped !== 1 ? 's' : ''}`;
    caption.textContent = actual > 0
        ? `The first ${blank} (grey) will be left blank and printing starts at the ${ordinal(skipped + 1)}. Positions are counted left to right, then down.`
        : `Example: if the first ${blank} on your sheet are already used, set Skip Labels to ${skipped}. They are left blank and printing starts at the ${ordinal(skipped + 1)}. Positions are counted left to right, then down.`;
}

// Update skip labels max based on template
function updateSkipLabelsMax() {
    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const skipInput = document.getElementById('skipLabels');
    if (skipInput) {
        skipInput.max = labelsPerPage - 1;
        // Reset if current value exceeds max
        if (parseInt(skipInput.value, 10) >= labelsPerPage) {
            skipInput.value = labelsPerPage - 1;
        }
    }
}

// Reset skip labels to 0
function resetSkipLabels() {
    const skipInput = document.getElementById('skipLabels');
    if (skipInput) {
        skipInput.value = 0;
        updateManualStats();
        updateUploadPreviewStats();
        updateSkipExample();
    }
}

// Region switching function
function setRegion(region) {
    // A label-printer template is the same for both regions, so keep it selected
    const keepTemplate = isRollTemplate();
    currentRegion = region;

    // Update button styles
    document.getElementById('regionUS').classList.toggle('active', region === 'US');
    document.getElementById('regionUK').classList.toggle('active', region === 'UK');

    // Update region info text
    const regionInfo = document.getElementById('regionInfo');
    if (region === 'US') {
        regionInfo.textContent = 'Paper: 8.5" × 11" (Letter)';
        TEMPLATES = { ...US_TEMPLATES, ...ROLL_TEMPLATES };
        if (!keepTemplate) currentTemplate = '8160'; // Default US template
    } else {
        regionInfo.textContent = 'Paper: 210 × 297mm (A4)';
        TEMPLATES = { ...UK_TEMPLATES, ...ROLL_TEMPLATES };
        if (!keepTemplate) currentTemplate = 'J8160'; // Default UK template
    }

    // Update template dropdown
    updateTemplateDropdown();

    // Save preference
    saveRegionToStorage();

    // Update all displays
    updateManualFullSheetHint();
    updateManualStats();
    updateUploadFullSheetHint();
    updateUploadPreviewStats();
    updateReturnTemplateInfo();
    updatePrintingInstructions();
    updateFormLabels();
    updateUploadEditFormLabels();
    updateFormatExample();
    updateSkipLabelsMax();
    updateSkipExample();
    updateTemplateKind();
    updateLabelPreview();
    saveSettings();
}

// Update template dropdown based on current region
function updateTemplateDropdown() {
    const select = document.getElementById('templateSelect');
    select.innerHTML = '';

    const sheets = document.createElement('optgroup');
    sheets.label = currentRegion === 'US' ? 'Label sheets (US Letter)' : 'Label sheets (A4)';
    const printers = document.createElement('optgroup');
    printers.label = 'Label printers (one label per page)';

    Object.keys(TEMPLATES).forEach(key => {
        const t = TEMPLATES[key];
        const option = document.createElement('option');
        option.value = key;
        option.textContent = `${t.name} (${t.desc})${t.popular ? ' ⭐ Most Popular' : ''}`;
        (t.roll ? printers : sheets).appendChild(option);
    });

    select.append(sheets, printers);
    select.value = currentTemplate;
}

// Update printing instructions based on region
function updatePrintingInstructions() {
    const instructions = document.querySelector('.instructions ul');
    if (instructions) {
        if (isRollTemplate()) {
            const page = getPageSize();
            instructions.innerHTML = `
                <li><strong>Print Scale:</strong> Set to <strong>100%</strong> or "Actual Size" (NOT "Fit to Page")</li>
                <li><strong>Paper Size:</strong> In the print dialog choose your label (${formatInches(page.width)} × ${formatInches(page.height)}) as the paper size</li>
                <li><strong>Orientation:</strong> If the text comes out sideways, switch between portrait and landscape in the print dialog</li>
                <li><strong>Test First:</strong> Print a single label before printing the whole list</li>
            `;
            return;
        }
        const paperSize = currentRegion === 'US' ? 'US Letter (8.5" × 11")' : 'A4 (210 × 297mm)';
        instructions.innerHTML = `
            <li><strong>Print Scale:</strong> Set to <strong>100%</strong> or "Actual Size" (NOT "Fit to Page")</li>
            <li><strong>Paper Size:</strong> ${paperSize}</li>
            <li><strong>Test First:</strong> Print one page on regular paper and hold it up to the light against your label sheet to check alignment</li>
            <li><strong>No Margins Override:</strong> Use the PDF's built-in margins</li>
        `;
    }
}

// Update form labels and placeholders based on region
function updateFormLabels() {
    const isUS = currentRegion === 'US';

    // Define region-specific labels and placeholders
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

    // Update Manual Entry form
    const manualStateLabel = document.getElementById('manualStateLabel');
    const manualPostalLabel = document.getElementById('manualPostalLabel');
    const manualState = document.getElementById('manualState');
    const manualPostalCode = document.getElementById('manualPostalCode');
    const manualCity = document.getElementById('manualCity');
    const manualCountry = document.getElementById('manualCountry');
    const manualAddress2Hint = document.getElementById('manualAddress2Hint');

    if (manualStateLabel) manualStateLabel.textContent = config.stateLabel;
    if (manualPostalLabel) manualPostalLabel.textContent = config.postalLabel;
    if (manualState) manualState.placeholder = config.statePlaceholder;
    if (manualPostalCode) manualPostalCode.placeholder = config.postalPlaceholder;
    if (manualCity) manualCity.placeholder = config.cityPlaceholder;
    if (manualCountry) manualCountry.placeholder = config.countryPlaceholder;
    if (manualAddress2Hint) manualAddress2Hint.textContent = config.address2Hint;

    // Update Return Address form
    const returnStateLabel = document.getElementById('returnStateLabel');
    const returnPostalLabel = document.getElementById('returnPostalLabel');
    const returnState = document.getElementById('returnState');
    const returnPostalCode = document.getElementById('returnPostalCode');
    const returnCity = document.getElementById('returnCity');
    const returnCountry = document.getElementById('returnCountry');
    const returnAddress2Hint = document.getElementById('returnAddress2Hint');

    if (returnStateLabel) returnStateLabel.textContent = config.stateLabel;
    if (returnPostalLabel) returnPostalLabel.textContent = config.postalLabel;
    if (returnState) returnState.placeholder = config.statePlaceholder;
    if (returnPostalCode) returnPostalCode.placeholder = config.postalPlaceholder;
    if (returnCity) returnCity.placeholder = config.cityPlaceholder;
    if (returnCountry) returnCountry.placeholder = config.countryPlaceholder;
    if (returnAddress2Hint) returnAddress2Hint.textContent = config.address2Hint;
}

// Save region preference to localStorage
function saveRegionToStorage() {
    try {
        localStorage.setItem(REGION_STORAGE_KEY, currentRegion);
    } catch (e) {
        console.warn('Could not save region to localStorage:', e);
    }
}

// Load region preference from localStorage
function loadRegionFromStorage() {
    try {
        const saved = localStorage.getItem(REGION_STORAGE_KEY);
        if (saved && (saved === 'US' || saved === 'UK')) {
            setRegion(saved);
        }
    } catch (e) {
        console.warn('Could not load region from localStorage:', e);
    }
}

// Setup listeners for style options to update preview
function setupStyleOptionListeners() {
    const globalFontSelect = document.getElementById('globalFontSelect');
    if (globalFontSelect) {
        updateGlobalFontPreview(); // Initialize global font preview on load
    }

    // Icon position
    const iconPosition = document.getElementById('iconPosition');
    if (iconPosition) {
        iconPosition.addEventListener('change', () => {
            // When changing position via dropdown, reset custom position
            useCustomIconPosition = false;
            updateLabelPreview();
        });
    }
}

// Setup skip labels input listener
function setupSkipLabelsListener() {
    const skipInput = document.getElementById('skipLabels');
    if (skipInput) {
        skipInput.addEventListener('input', () => {
            updateManualStats();
            updateUploadPreviewStats();
            updateSkipExample();
        });
    }
}

// Update return template info display
function updateReturnTemplateInfo() {
    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const info = document.getElementById('returnTemplateInfo');
    if (info) {
        // Use the name from the template object, or fall back to the template key
        const templateName = template.name ? template.name.split(' - ')[0] : currentTemplate;
        if (template.roll) {
            const copies = getRollCopies();
            info.textContent = `${templateName} - ${copies} label${copies !== 1 ? 's' : ''} (set Copies in step 2 for more)`;
            return;
        }
        info.textContent = `${templateName} - ${labelsPerPage} labels per sheet`;
    }
}
