// Label printers (DYMO, Brother QL, thermal): templates where each label is its
// own page. The template list itself is ROLL_TEMPLATES in core.js; this file
// holds everything else that is specific to them.

const ROLL_STORAGE_KEY = 'labelMakerRollCustomSize';
const ROLL_MIN_INCHES = 0.5;
const ROLL_MAX_INCHES = 12;
const ROLL_MAX_COPIES = 500;

// True when the chosen template is a label printer rather than a sheet
function isRollTemplate() {
    const template = TEMPLATES[currentTemplate];
    return !!(template && template.roll);
}

// Size of one PDF page in inches: the label itself for label printers,
// otherwise Letter or A4.
function getPageSize() {
    const template = TEMPLATES[currentTemplate];
    if (template && template.roll) return { width: template.width, height: template.height };
    return currentRegion === 'US' ? { width: 8.5, height: 11 } : { width: 8.27, height: 11.69 };
}

// 2.3125 -> 2.313", 4 -> 4"
function formatInches(value) {
    return `${Math.round(value * 1000) / 1000}"`;
}

// How many of each label to print (label printers only; sheets always 1)
function getRollCopies() {
    if (!isRollTemplate()) return 1;
    const value = parseInt(document.getElementById('rollCopies').value, 10);
    if (isNaN(value) || value < 1) return 1;
    return Math.min(value, ROLL_MAX_COPIES);
}

// Set the size of the "Custom size" template (inches)
function setCustomRollSize(width, height) {
    const clamp = value => Math.min(Math.max(value, ROLL_MIN_INCHES), ROLL_MAX_INCHES);
    const template = ROLL_TEMPLATES[ROLL_CUSTOM_KEY];
    template.width = clamp(width);
    template.height = clamp(height);
    template.hPitch = template.width;
    template.vPitch = template.height;
    template.desc = `${formatInches(template.width)} × ${formatInches(template.height)}`;
}

// Read the custom size boxes; returns false if they do not hold two sizes yet
function readCustomRollSize() {
    const unit = document.getElementById('rollUnit').value;
    const toInches = value => (unit === 'mm' ? value / 25.4 : value);
    const width = parseFloat(document.getElementById('rollWidth').value);
    const height = parseFloat(document.getElementById('rollHeight').value);
    if (!(width > 0) || !(height > 0)) return false;

    setCustomRollSize(toInches(width), toInches(height));
    try {
        localStorage.setItem(ROLL_STORAGE_KEY, JSON.stringify({ width, height, unit }));
    } catch (e) {
        console.warn('Could not save the custom label size:', e);
    }
    return true;
}

function loadCustomRollSize() {
    try {
        const saved = JSON.parse(localStorage.getItem(ROLL_STORAGE_KEY) || 'null');
        if (saved && saved.width > 0 && saved.height > 0 && (saved.unit === 'in' || saved.unit === 'mm')) {
            document.getElementById('rollWidth').value = saved.width;
            document.getElementById('rollHeight').value = saved.height;
            document.getElementById('rollUnit').value = saved.unit;
        }
    } catch (e) {
        console.warn('Could not load the custom label size:', e);
    }
    readCustomRollSize();
}

// Show or hide what only applies to sheets (Skip Labels, fill the sheet) or
// only to label printers (copies, custom size), and refresh text that depends on it.
function updateTemplateKind() {
    const roll = isRollTemplate();
    document.body.classList.toggle('roll-template', roll);
    document.getElementById('rollCustomSize').hidden = currentTemplate !== ROLL_CUSTOM_KEY;

    // The US / UK switch still decides how addresses are written (State and ZIP,
    // or County and Postcode), even though it no longer decides the paper.
    const regionLabel = document.getElementById('regionLabel');
    if (regionLabel) regionLabel.textContent = roll ? 'Address style:' : 'Paper Size:';

    const regionInfo = document.getElementById('regionInfo');
    if (regionInfo) {
        const page = getPageSize();
        regionInfo.textContent = roll
            ? `Label: ${formatInches(page.width)} × ${formatInches(page.height)}, one per page`
            : (currentRegion === 'US' ? 'Paper: 8.5" × 11" (Letter)' : 'Paper: 210 × 297mm (A4)');
    }

    updatePrintingInstructions();
    updateReturnTemplateInfo();
}

// Everything that shows label counts or the layout
function refreshAfterLabelPrinterChange() {
    updateTemplateKind();
    updateManualStats();
    updateUploadPreviewStats();
    updateLabelPreview();
}

function setupLabelPrinterOptions() {
    loadCustomRollSize();

    for (const id of ['rollWidth', 'rollHeight', 'rollUnit']) {
        document.getElementById(id).addEventListener('input', () => {
            if (!readCustomRollSize()) return;
            // The size is part of the template's name in the dropdown
            updateTemplateDropdown();
            refreshAfterLabelPrinterChange();
        });
    }
    document.getElementById('rollCopies').addEventListener('input', refreshAfterLabelPrinterChange);

    updateTemplateDropdown();
    updateTemplateKind();
}
