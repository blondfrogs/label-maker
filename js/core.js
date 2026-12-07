// Shared state, page elements and small helpers used by every other file.

// Label templates configuration - All measurements in inches
// Format: { width, height, topMargin, sideMargin, hPitch (horizontal spacing), vPitch (vertical spacing), cols, rows }

// US Templates (Letter paper: 8.5" x 11")
const US_TEMPLATES = {
    '8160': { width: 2.625, height: 1.0, topMargin: 0.5, sideMargin: 0.19, hPitch: 2.75, vPitch: 1.0, cols: 3, rows: 10, name: 'Avery 8160/5160 - Standard Address', desc: '1" × 2⅝", 30 per sheet', popular: true },
    '5162': { width: 4.0, height: 1.33, topMargin: 0.5, sideMargin: 0.16, hPitch: 4.19, vPitch: 1.33, cols: 2, rows: 7, name: 'Avery 5162/8162 - Wide Address', desc: '1⅓" × 4", 14 per sheet' },
    '5167': { width: 1.75, height: 0.5, topMargin: 0.5, sideMargin: 0.28, hPitch: 2.06, vPitch: 0.5, cols: 4, rows: 20, name: 'Avery 5167/8167 - Return Address', desc: '½" × 1¾", 80 per sheet' },
    '5161': { width: 4.0, height: 1.0, topMargin: 0.5, sideMargin: 0.16, hPitch: 4.19, vPitch: 1.0, cols: 2, rows: 10, name: 'Avery 5161/8161 - Large Address', desc: '1" × 4", 20 per sheet' },
    '5163': { width: 4.0, height: 2.0, topMargin: 0.5, sideMargin: 0.16, hPitch: 4.19, vPitch: 2.0, cols: 2, rows: 5, name: 'Avery 5163/8163 - Shipping Labels', desc: '2" × 4", 10 per sheet' },
    '5164': { width: 4.0, height: 3.33, topMargin: 0.5, sideMargin: 0.16, hPitch: 4.19, vPitch: 3.33, cols: 2, rows: 3, name: 'Avery 5164/8164 - Large Shipping', desc: '3⅓" × 4", 6 per sheet' }
};

// UK/EU Templates (A4 paper: 210mm x 297mm = 8.27" x 11.69")
// Measurements converted from mm to inches (mm / 25.4)
const UK_TEMPLATES = {
    'J8160': { width: 2.5, height: 1.5, topMargin: 0.59, sideMargin: 0.3, hPitch: 2.6, vPitch: 1.5, cols: 3, rows: 7, name: 'Avery J8160/L7160 - Standard Address', desc: '63.5 × 38.1mm, 21 per sheet', popular: true },
    'J8159': { width: 2.5, height: 1.335, topMargin: 0.52, sideMargin: 0.3, hPitch: 2.6, vPitch: 1.335, cols: 3, rows: 8, name: 'Avery J8159/L7159 - Address Labels', desc: '63.5 × 33.9mm, 24 per sheet' },
    'J8161': { width: 2.5, height: 1.81, topMargin: 0.55, sideMargin: 0.3, hPitch: 2.6, vPitch: 1.81, cols: 3, rows: 6, name: 'Avery J8161/L7161 - Large Address', desc: '63.5 × 46mm, 18 per sheet' },
    'J8162': { width: 3.94, height: 1.335, topMargin: 0.52, sideMargin: 0.3, hPitch: 4.04, vPitch: 1.335, cols: 2, rows: 8, name: 'Avery J8162/L7162 - Wide Address', desc: '100 × 33.9mm, 16 per sheet' },
    'J8163': { width: 3.94, height: 1.5, topMargin: 0.59, sideMargin: 0.3, hPitch: 4.04, vPitch: 1.5, cols: 2, rows: 7, name: 'Avery J8163/L7163 - Parcel Labels', desc: '100 × 38.1mm, 14 per sheet' },
    'J8165': { width: 3.94, height: 2.68, topMargin: 0.52, sideMargin: 0.3, hPitch: 4.04, vPitch: 2.68, cols: 2, rows: 4, name: 'Avery J8165/L7165 - Parcel Labels', desc: '100 × 68mm, 8 per sheet' },
    'J8166': { width: 3.94, height: 3.62, topMargin: 0.52, sideMargin: 0.3, hPitch: 4.04, vPitch: 3.62, cols: 2, rows: 3, name: 'Avery J8166/L7166 - Shipping Labels', desc: '100 × 92mm, 6 per sheet' },
    'J8167': { width: 7.87, height: 5.51, topMargin: 0.52, sideMargin: 0.2, hPitch: 7.87, vPitch: 5.51, cols: 1, rows: 2, name: 'Avery J8167/L7167 - Large Shipping', desc: '200 × 140mm, 2 per sheet' }
};

// Label printers (DYMO, Brother QL, Zebra, Rollo...): one label per page, and
// the page is the size of the label. Sizes are width x height in inches as the
// label is read. roll: true marks these apart from sheets.
function rollTemplate(width, height, name) {
    const size = value => String(Math.round(value * 1000) / 1000);
    return {
        width, height, topMargin: 0, sideMargin: 0, hPitch: width, vPitch: height, cols: 1, rows: 1,
        name, desc: `${size(width)}" × ${size(height)}"`, roll: true
    };
}

const ROLL_CUSTOM_KEY = 'roll-custom';

const ROLL_TEMPLATES = {
    'roll-dymo-30252': rollTemplate(3.5, 1.125, 'DYMO 30252 - Address'),
    'roll-dymo-30321': rollTemplate(3.5, 1.4, 'DYMO 30321 - Large Address'),
    'roll-dymo-30323': rollTemplate(4, 2.125, 'DYMO 30323 - Shipping'),
    'roll-dymo-30857': rollTemplate(4, 2.25, 'DYMO 30857 - Name Badge / Shipping'),
    'roll-dymo-30256': rollTemplate(4, 2.3125, 'DYMO 30256 - Large Shipping'),
    'roll-dymo-30330': rollTemplate(2, 0.75, 'DYMO 30330 - Return Address'),
    'roll-brother-dk1201': rollTemplate(3.54, 1.14, 'Brother DK-1201 - Standard Address'),
    'roll-brother-dk1208': rollTemplate(3.54, 1.5, 'Brother DK-1208 - Large Address'),
    'roll-brother-dk1209': rollTemplate(2.44, 1.14, 'Brother DK-1209 - Small Address'),
    'roll-brother-dk1202': rollTemplate(3.94, 2.44, 'Brother DK-1202 - Shipping'),
    'roll-4x6': rollTemplate(4, 6, 'Thermal 4 × 6 - Shipping (Zebra, Rollo, DYMO 4XL/5XL)'),
    'roll-4x3': rollTemplate(4, 3, 'Thermal 4 × 3'),
    'roll-4x2': rollTemplate(4, 2, 'Thermal 4 × 2'),
    'roll-225x125': rollTemplate(2.25, 1.25, 'Thermal 2.25 × 1.25'),
    [ROLL_CUSTOM_KEY]: rollTemplate(4, 2.25, 'Custom size')
};

// How far text and icons stay from the left and right edges of a label, in
// inches. Printers drift by up to about 1/16", so this leaves the same again
// as visible margin. (Top and bottom use a smaller gap; text is centred there.)
const LABEL_SIDE_PADDING = 0.125;

// Where the address sits across the label:
//   'center'       the whole address in the middle, its lines lined up on the left
//   'center-lines' every line centred on its own
//   'left'         starting at the left edge
// Centred leaves the most room for a printer that drifts sideways.
function getTextPosition() {
    const select = document.getElementById('textPosition');
    const value = select ? select.value : 'center';
    return value === 'left' || value === 'center-lines' ? value : 'center';
}

// How much bigger or smaller than normal the text starts out. It is still
// shrunk when an address would not fit the label otherwise.
const TEXT_SIZE_FACTORS = { smaller: 0.85, normal: 1, larger: 1.2 };

function getTextSizeFactor() {
    const select = document.getElementById('textSize');
    return TEXT_SIZE_FACTORS[select ? select.value : 'normal'] || 1;
}

// Combined templates object (will be updated based on region)
let TEMPLATES = { ...US_TEMPLATES, ...ROLL_TEMPLATES };

let currentRegion = 'US';

let currentTemplate = '8160';

let manualAddresses = [];

let previewAddresses = [];

// Editing state
let isEditing = false;

let editingIndex = -1;

let editingSource = null;

 // 'manual' or 'upload'

const STORAGE_KEY = 'labelMakerAddresses';

const UPLOAD_STORAGE_KEY = 'labelMakerUploadedAddresses';

const RETURN_STORAGE_KEY = 'labelMakerReturnAddress';

const REGION_STORAGE_KEY = 'labelMakerRegion';

// Style options state
let selectedIcon = 'none';

let selectedFont = 'helvetica';

let customIconData = null;

 // Stores custom SVG as data URL
let iconColor = '#000000';

 // Default black
let currentEmoji = '';

 // Stores selected emoji

// Icon position state (as percentage of label dimensions)
let iconPosX = 0.03;

 // 3% from left edge (default left position)
let iconPosY = 0.5;

  // 50% from top (centered vertically)
let useCustomIconPosition = false;

 // Whether user has dragged the icon

// Snap and padding settings
let snapEnabled = true;

 // Whether snap-to-center is enabled
let iconTextPadding = 8; // Gap between the icon and the text, in preview pixels (96 per inch)
let customIconAspect = 1; // Width divided by height of the uploaded image
let iconSizeFactor = 1; // Icon size chosen with the Size slider (1 = normal)

 // No padding between icon and text

// Preview scale factor (pixels per inch for preview display)
const PREVIEW_SCALE = 96;

// Preset icon SVG paths (24x24 viewBox)
const PRESET_ICONS = {
    gift: 'M20 7h-1.1A5.5 5.5 0 0 0 12 2.6 5.5 5.5 0 0 0 5.1 7H4a2 2 0 0 0-2 2v2a1 1 0 0 0 1 1h1v7a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-7h1a1 1 0 0 0 1-1V9a2 2 0 0 0-2-2zm-8-2.7a3.5 3.5 0 0 1 3.5 3.2l.1.5H12V4.3zM8.5 7.5A3.5 3.5 0 0 1 12 4.3V8H8.4l.1-.5zM11 19H6v-7h5v7zm0-9H4V9h7v1zm2 9v-7h5v7h-5zm7-9h-7V9h7v1z',
    heart: 'M12 21.35l-1.45-1.32C5.4 15.36 2 12.28 2 8.5 2 5.42 4.42 3 7.5 3c1.74 0 3.41.81 4.5 2.09C13.09 3.81 14.76 3 16.5 3 19.58 3 22 5.42 22 8.5c0 3.78-3.4 6.86-8.55 11.54L12 21.35z',
    star: 'M12 17.27L18.18 21l-1.64-7.03L22 9.24l-7.19-.61L12 2 9.19 8.63 2 9.24l5.46 4.73L5.82 21z',
    snowflake: 'M11 1v4.07A8 8 0 0 0 5.07 11H1v2h4.07A8 8 0 0 0 11 18.93V23h2v-4.07A8 8 0 0 0 18.93 13H23v-2h-4.07A8 8 0 0 0 13 5.07V1h-2zm1 6a5 5 0 1 1 0 10 5 5 0 0 1 0-10z',
    tree: 'M12 2L4 12h3v4H4l8 6 8-6h-3v-4h3L12 2zm0 3.5L16.5 11H14v4h-4v-4H7.5L12 5.5z',
    home: 'M10 20v-6h4v6h5v-8h3L12 3 2 12h3v8z',
    mail: 'M20 4H4c-1.1 0-2 .9-2 2v12c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V6c0-1.1-.9-2-2-2zm0 4l-8 5-8-5V6l8 5 8-5v2z',
    flower: 'M12 16a4 4 0 1 0 0-8 4 4 0 0 0 0 8zm0-14C9.5 2 8 4.5 8 6c0 1.2.5 2.3 1.3 3A6 6 0 0 0 6 12c0 1.2.3 2.3 1 3.3-.8.7-1.3 1.8-1.3 3 0 2.5 1.5 5 4.3 5 1.5 0 2.7-1 3.3-1.7.6.7 1.8 1.7 3.3 1.7 2.8 0 4.3-2.5 4.3-5 0-1.2-.5-2.3-1.3-3 .7-1 1-2.1 1-3.3a6 6 0 0 0-3.3-5.3c.8-.7 1.3-1.8 1.3-3 0-2.5-1.5-5-4.3-5-1.5 0-2.7 1-3.3 1.7-.6-.7-1.8-1.7-3.3-1.7z'
};

// Get selected font
function getSelectedFont() {
    const select = document.getElementById('globalFontSelect');
    return (select && select.value) || 'helvetica';
}

const dropZone = document.getElementById('dropZone');

const fileInput = document.getElementById('fileInput');

const status = document.getElementById('status');

const templateSelect = document.getElementById('templateSelect');

// Get the number of labels to skip
function getSkipCount() {
    const skipInput = document.getElementById('skipLabels');
    const value = parseInt(skipInput.value, 10);
    if (isNaN(value) || value < 0) return 0;
    // Never skip the whole sheet, even if a larger number is typed in
    const template = TEMPLATES[currentTemplate];
    return template ? Math.min(value, template.cols * template.rows - 1) : value;
}

// Highlight any of the given inputs that are empty. Returns true when all are
// filled in; otherwise focuses the first empty one and explains.
function checkRequiredFields(ids) {
    let firstMissing = null;
    for (const id of ids) {
        const input = document.getElementById(id);
        const missing = !input.value.trim();
        setFieldError(input, missing);
        if (missing && !firstMissing) firstMissing = input;
    }
    if (firstMissing) {
        firstMissing.focus();
        showStatus('Please fill in the highlighted fields.', 'error');
        return false;
    }
    return true;
}

function setFieldError(input, hasError) {
    input.classList.toggle('field-error', hasError);
    if (hasError) input.setAttribute('aria-invalid', 'true');
    else input.removeAttribute('aria-invalid');
}

function showStatus(message, type) {
    status.textContent = message;
    status.className = `status ${type}`;
    status.style.display = 'block';
}

// Which tab is showing: 'upload', 'manual' or 'return'
function activeSource() {
    const active = document.querySelector('.input-section.active');
    if (active && active.id === 'manualSection') return 'manual';
    if (active && active.id === 'returnSection') return 'return';
    return 'upload';
}

function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}
