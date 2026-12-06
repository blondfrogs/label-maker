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

// Combined templates object (will be updated based on region)
let TEMPLATES = { ...US_TEMPLATES };
let currentRegion = 'US';
let currentTemplate = '8160';
let manualAddresses = [];
let previewAddresses = [];

// Editing state
let isEditing = false;
let editingIndex = -1;
let editingSource = null; // 'manual' or 'upload'

const STORAGE_KEY = 'labelMakerAddresses';
const UPLOAD_STORAGE_KEY = 'labelMakerUploadedAddresses';
const RETURN_STORAGE_KEY = 'labelMakerReturnAddress';
const REGION_STORAGE_KEY = 'labelMakerRegion';

// Style options state
let selectedIcon = 'none';
let selectedFont = 'helvetica';
let customIconData = null; // Stores custom SVG as data URL
let iconColor = '#000000'; // Default black
let currentEmoji = ''; // Stores selected emoji

// Icon position state (as percentage of label dimensions)
let iconPosX = 0.03; // 3% from left edge (default left position)
let iconPosY = 0.5;  // 50% from top (centered vertically)
let useCustomIconPosition = false; // Whether user has dragged the icon

// Snap and padding settings
let snapEnabled = true; // Whether snap-to-center is enabled
let iconTextPadding = 0; // No padding between icon and text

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

// The font picker changed
function updateFontFromGlobal() {
    updateGlobalFontPreview();
    updateLabelPreview();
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

// Highlight one preset icon button (or none of them when iconName is null)
function markSelectedIconOption(iconName) {
    document.querySelectorAll('.icon-option').forEach(opt => {
        const isSelected = opt.dataset.icon === iconName;
        opt.classList.toggle('selected', isSelected);
        opt.setAttribute('aria-pressed', isSelected ? 'true' : 'false');
    });
}

// Select icon
function selectIcon(iconName) {
    selectedIcon = iconName;

    // Update UI
    markSelectedIconOption(iconName);

    // If selecting a preset icon, clear custom icon and emoji
    if (iconName !== 'custom') {
        customIconData = null;
        document.getElementById('customIconName').textContent = '';
        document.getElementById('clearCustomIcon').style.display = 'none';
    }
    if (iconName !== 'emoji') {
        currentEmoji = '';
        // Reset emoji picker UI
        const preview = document.getElementById('selectedEmojiPreview');
        if (preview) {
            preview.textContent = 'Click to select emoji';
            preview.classList.remove('has-emoji');
        }
        const actions = document.getElementById('emojiPickerActions');
        if (actions) actions.style.display = 'none';
    }

    // Always reset to default centered position when selecting an icon
    // User must explicitly drag to use custom position
    useCustomIconPosition = false;
    iconPosX = 0.5;
    iconPosY = 0.5;

    // Update preview and controls visibility
    updatePreviewControlsVisibility();
    updateLabelPreview();
}

// Get selected icon position
function getIconPosition() {
    const select = document.getElementById('iconPosition');
    return select ? select.value : 'left';
}

// Set icon position and update preview
function setIconPosition(position) {
    // Reset to default position based on selection
    useCustomIconPosition = false;
    if (position === 'left') {
        iconPosX = 0.03;
    } else {
        iconPosX = 0.97;
    }
    iconPosY = 0.5;
    updateLabelPreview();
}

// Get selected font
function getSelectedFont() {
    const select = document.getElementById('globalFontSelect');
    return (select && select.value) || 'helvetica';
}

const MAX_SVG_BYTES = 1024 * 1024;
const MAX_IMAGE_BYTES = 5 * 1024 * 1024;

// Icons are drawn to a square canvas this many pixels wide before going into
// the PDF. Icons print at most half an inch wide, so this is 800 dpi or better.
const ICON_RASTER_SIZE = 400;

function isSvgFile(file) {
    return file.type === 'image/svg+xml' || /\.svg$/i.test(file.name);
}

function isRasterImageFile(file) {
    return /^image\/(png|jpeg)$/.test(file.type) || /\.(png|jpe?g)$/i.test(file.name);
}

// Validate an uploaded SVG and give it an explicit size so every browser can
// draw it to a canvas (Firefox refuses SVGs that have no width/height).
// Returns the cleaned SVG text, or null if the file is not an SVG.
function prepareSvgForRaster(svgText) {
    const doc = new DOMParser().parseFromString(svgText, 'image/svg+xml');
    const root = doc.documentElement;
    if (!root || root.nodeName.toLowerCase() !== 'svg' || doc.querySelector('parsererror')) {
        return null;
    }
    doc.querySelectorAll('script, foreignObject').forEach(el => el.remove());
    if (!root.getAttribute('viewBox')) {
        const w = parseFloat(root.getAttribute('width'));
        const h = parseFloat(root.getAttribute('height'));
        if (w > 0 && h > 0) root.setAttribute('viewBox', `0 0 ${w} ${h}`);
    }
    root.setAttribute('width', String(ICON_RASTER_SIZE));
    root.setAttribute('height', String(ICON_RASTER_SIZE));
    return new XMLSerializer().serializeToString(doc);
}

// Draw an image (SVG, PNG or JPG blob) onto a square transparent canvas,
// scaled to fit and centred, and return it as a PNG data URL (null on failure).
function rasterizeImage(blob) {
    const url = URL.createObjectURL(blob);
    return new Promise((resolve) => {
        const img = new Image();
        img.onload = () => {
            URL.revokeObjectURL(url);
            const width = img.naturalWidth;
            const height = img.naturalHeight;
            if (!width || !height) {
                resolve(null);
                return;
            }
            const canvas = document.createElement('canvas');
            canvas.width = ICON_RASTER_SIZE;
            canvas.height = ICON_RASTER_SIZE;
            const scale = Math.min(ICON_RASTER_SIZE / width, ICON_RASTER_SIZE / height);
            const drawWidth = width * scale;
            const drawHeight = height * scale;
            const ctx = canvas.getContext('2d');
            ctx.imageSmoothingQuality = 'high';
            ctx.drawImage(img, (ICON_RASTER_SIZE - drawWidth) / 2, (ICON_RASTER_SIZE - drawHeight) / 2, drawWidth, drawHeight);
            resolve(canvas.toDataURL('image/png'));
        };
        img.onerror = () => {
            URL.revokeObjectURL(url);
            resolve(null);
        };
        img.src = url;
    });
}

// Handle custom image upload (SVG, PNG or JPG)
function setupCustomIconUpload() {
    const input = document.getElementById('customIconInput');
    if (!input) return;

    input.addEventListener('change', async (e) => {
        const file = e.target.files[0];
        if (!file) return;

        // Reset input so the same file can be chosen again
        input.value = '';

        try {
            let blob;
            if (isSvgFile(file)) {
                if (file.size > MAX_SVG_BYTES) {
                    showStatus('That SVG is too large. Please use a file under 1 MB.', 'error');
                    return;
                }
                const svgText = prepareSvgForRaster(await file.text());
                if (!svgText) {
                    showStatus('Could not load that SVG. Please make sure it is a valid SVG file.', 'error');
                    return;
                }
                blob = new Blob([svgText], { type: 'image/svg+xml' });
            } else if (isRasterImageFile(file)) {
                if (file.size > MAX_IMAGE_BYTES) {
                    showStatus('That image is too large. Please use a file under 5 MB.', 'error');
                    return;
                }
                blob = file;
            } else {
                showStatus('Please choose an SVG, PNG or JPG image.', 'error');
                return;
            }

            const dataUrl = await rasterizeImage(blob);
            if (!dataUrl) {
                showStatus('Could not load that image. Please make sure it is a valid SVG, PNG or JPG file.', 'error');
                return;
            }

            // A custom image replaces any emoji
            clearEmoji();

            customIconData = dataUrl;
            selectedIcon = 'custom';
            useCustomIconPosition = false;
            iconPosX = 0.5;
            iconPosY = 0.5;
            markSelectedIconOption(null);
            document.getElementById('customIconName').textContent = file.name;
            document.getElementById('clearCustomIcon').style.display = '';

            // Show the image in the label preview
            updatePreviewControlsVisibility();
            updateLabelPreview();
        } catch (error) {
            console.error('Error reading image file:', error);
            showStatus('Could not read that file. Please try again.', 'error');
        }
    });
}

// Clear custom icon
function clearCustomIcon() {
    customIconData = null;
    selectedIcon = 'none';
    document.getElementById('customIconName').textContent = '';
    document.getElementById('clearCustomIcon').style.display = 'none';

    // Select "none" option
    markSelectedIconOption('none');

    // Update preview and controls visibility
    updatePreviewControlsVisibility();
    updateLabelPreview();
}

// Convert preset icon SVG path to data URL for PDF (with color support)
function getPresetIconDataUrl(iconName, color = null) {
    const path = PRESET_ICONS[iconName];
    if (!path) return null;

    const fillColor = color || iconColor || '#000000';
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="${ICON_RASTER_SIZE}" height="${ICON_RASTER_SIZE}"><path fill="${fillColor}" d="${path}"/></svg>`;
    return rasterizeImage(new Blob([svg], { type: 'image/svg+xml' }));
}

// Convert emoji to data URL for PDF
function getEmojiDataUrl(emoji) {
    return new Promise((resolve) => {
        const canvas = document.createElement('canvas');
        canvas.width = ICON_RASTER_SIZE;
        canvas.height = ICON_RASTER_SIZE;
        const ctx = canvas.getContext('2d');

        // Draw emoji centered on canvas
        ctx.font = `${ICON_RASTER_SIZE * 0.8}px Arial, "Segoe UI Emoji", "Apple Color Emoji", sans-serif`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(emoji, ICON_RASTER_SIZE / 2, ICON_RASTER_SIZE * 0.55);

        resolve(canvas.toDataURL('image/png'));
    });
}

// Handle icon color change
function setIconColor(color) {
    if (!/^#[0-9a-f]{6}$/i.test(color)) return;
    iconColor = color;
    // Regenerate cached icons with new color
    iconCache = {};
    preloadIcons();
    updateLabelPreview();
}

// Toggle emoji picker dropdown
function toggleEmojiPicker() {
    const dropdown = document.getElementById('emojiPickerDropdown');
    const toggle = document.getElementById('emojiPickerToggle');
    setEmojiPickerOpen(dropdown.style.display === 'none');
}

function setEmojiPickerOpen(open) {
    const dropdown = document.getElementById('emojiPickerDropdown');
    const toggle = document.getElementById('emojiPickerToggle');
    if (dropdown) dropdown.style.display = open ? 'block' : 'none';
    if (toggle) {
        toggle.classList.toggle('active', open);
        toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
    }
}

// First emoji in a piece of typed or pasted text ('' if there is none)
function firstEmoji(text) {
    const isEmoji = part => /\p{Extended_Pictographic}|\p{Regional_Indicator}/u.test(part);
    if (typeof Intl !== 'undefined' && Intl.Segmenter) {
        for (const { segment } of new Intl.Segmenter().segment(text)) {
            if (isEmoji(segment)) return segment;
        }
        return '';
    }
    const match = text.match(/\p{Extended_Pictographic}\uFE0F?/u);
    return match ? match[0] : '';
}

// Handle emoji selection from picker
function selectEmoji(emoji) {
    if (!emoji) {
        clearEmoji();
        return;
    }
    currentEmoji = emoji;
    selectedIcon = 'emoji';

    // Reset to default centered position
    useCustomIconPosition = false;
    iconPosX = 0.5;
    iconPosY = 0.5;

    // Update UI - deselect all icons
    markSelectedIconOption(null);

    // Update preview text in toggle button
    const preview = document.getElementById('selectedEmojiPreview');
    if (preview) {
        preview.textContent = emoji;
        preview.classList.add('has-emoji');
    }

    // Show actions and update display
    const actions = document.getElementById('emojiPickerActions');
    const display = document.getElementById('selectedEmojiDisplay');
    if (actions) actions.style.display = 'flex';
    if (display) {
        display.innerHTML = `Selected: <span class="emoji-large">${escapeHtml(emoji)}</span>`;
    }

    // Close the dropdown
    setEmojiPickerOpen(false);

    // Update preview and controls visibility
    updatePreviewControlsVisibility();
    updateLabelPreview();
}

// Clear emoji
function clearEmoji() {
    currentEmoji = '';
    if (selectedIcon === 'emoji') {
        selectedIcon = 'none';
        markSelectedIconOption('none');
    }

    // Reset preview text in toggle button
    const preview = document.getElementById('selectedEmojiPreview');
    if (preview) {
        preview.textContent = 'Click to select emoji';
        preview.classList.remove('has-emoji');
    }

    // Hide actions
    const actions = document.getElementById('emojiPickerActions');
    if (actions) actions.style.display = 'none';

    // Update preview and controls visibility
    updatePreviewControlsVisibility();
    updateLabelPreview();
}

// Setup emoji picker event listener
function setupEmojiPicker() {
    const picker = document.getElementById('emojiPicker');
    const fallback = document.getElementById('emojiTextFallback');
    const textInput = document.getElementById('emojiTextInput');

    if (location.protocol === 'file:') {
        // Browsers will not load the picker or its emoji list when the page is
        // opened straight from disk, so offer a plain text box instead.
        if (picker) picker.style.display = 'none';
        if (fallback) fallback.style.display = '';
    } else if (picker) {
        const script = document.createElement('script');
        script.type = 'module';
        script.src = 'vendor/emoji-picker-element/index.js';
        document.head.appendChild(script);

        picker.addEventListener('emoji-click', event => {
            selectEmoji(event.detail.unicode);
        });
    }

    if (textInput) {
        textInput.addEventListener('input', () => {
            const emoji = firstEmoji(textInput.value);
            if (emoji) {
                textInput.value = '';
                selectEmoji(emoji);
            }
        });
    }

    // Close picker when clicking outside
    document.addEventListener('click', (e) => {
        const wrapper = document.querySelector('.emoji-picker-wrapper');
        const dropdown = document.getElementById('emojiPickerDropdown');

        if (wrapper && !wrapper.contains(e.target) && dropdown && dropdown.style.display !== 'none') {
            setEmojiPickerOpen(false);
        }
    });
}

// Cache for icon data URLs
let iconCache = {};

// Update the label preview
function updateLabelPreview() {
    scheduleSheetPreview();
    const preview = document.getElementById('labelPreview');
    const previewText = document.getElementById('previewText');
    const previewIcon = document.getElementById('previewIcon');
    const previewIconContent = document.getElementById('previewIconContent');
    const iconPositionInfo = document.getElementById('iconPositionInfo');

    if (!preview) return;

    // Update preview size based on template
    const template = TEMPLATES[currentTemplate];
    if (template) {
        preview.style.width = (template.width * PREVIEW_SCALE) + 'px';
        preview.style.height = (template.height * PREVIEW_SCALE) + 'px';
    }

    // Update text content from form
    const title = document.getElementById('returnTitle')?.value || '';
    const firstName = document.getElementById('returnFirst')?.value || '';
    const lastName = document.getElementById('returnLast')?.value || '';
    const suffix = document.getElementById('returnSuffix')?.value || '';
    const address1 = document.getElementById('returnAddress1')?.value || '123 Main Street';
    const address2 = document.getElementById('returnAddress2')?.value || '';
    const city = document.getElementById('returnCity')?.value || 'City';
    const state = document.getElementById('returnState')?.value || 'State';
    const postalCode = document.getElementById('returnPostalCode')?.value || '12345';

    // Build name line
    const nameParts = [title, firstName, lastName, suffix].filter(p => p.trim());
    const nameText = nameParts.length > 0 ? nameParts.join(' ') : 'Your Name';

    // Build address line
    const addressText = address2 ? `${address1}, ${address2}` : (address1 || '123 Main Street');

    // Build city line
    const cityText = `${city || 'City'}, ${state || 'ST'} ${postalCode || '12345'}`;

    // Update text in preview
    previewText.innerHTML = `
        <div class="preview-name">${escapeHtml(nameText)}</div>
        <div class="preview-address">${escapeHtml(addressText)}</div>
        <div class="preview-city">${escapeHtml(cityText)}</div>
    `;

    // Update font family
    const fontFamily = getSelectedFont();
    const fontMap = {
        'helvetica': 'Helvetica, Arial, sans-serif',
        'times': '"Times New Roman", Times, serif',
        'courier': 'Courier, monospace'
    };
    previewText.style.fontFamily = fontMap[fontFamily] || fontMap.helvetica;

    // Calculate common dimensions
    const labelWidth = template.width * PREVIEW_SCALE;
    const labelHeight = template.height * PREVIEW_SCALE;
    const edgePadding = Math.round(0.06 * PREVIEW_SCALE);

    // Update icon
    const hasIcon = selectedIcon !== 'none';
    if (hasIcon) {
        previewIcon.style.display = 'flex';

        // Calculate icon size (similar to PDF logic)
        const iconSize = Math.min(template.height * 0.6, template.width * 0.2, 0.5) * PREVIEW_SCALE;
        previewIcon.style.width = iconSize + 'px';
        previewIcon.style.height = iconSize + 'px';

        // Center icon vertically - this must match PDF calculation exactly
        const verticalCenter = (labelHeight / 2) - (iconSize / 2);

        if (useCustomIconPosition) {
            // Use custom dragged position
            let iconLeft = iconPosX * labelWidth - iconSize / 2;
            let iconTop = iconPosY * labelHeight - iconSize / 2;
            // Constrain to label bounds with padding (matching PDF behavior)
            iconLeft = Math.max(edgePadding, Math.min(labelWidth - edgePadding - iconSize, iconLeft));
            iconTop = Math.max(edgePadding, Math.min(labelHeight - edgePadding - iconSize, iconTop));
            previewIcon.style.left = iconLeft + 'px';
            previewIcon.style.top = iconTop + 'px';
        } else {
            // Use default position based on iconPosition setting
            const pos = getIconPosition();
            if (pos === 'left') {
                previewIcon.style.left = edgePadding + 'px';
                previewIcon.style.top = verticalCenter + 'px';
            } else {
                previewIcon.style.left = (labelWidth - iconSize - edgePadding) + 'px';
                previewIcon.style.top = verticalCenter + 'px';
            }
        }

        // Update icon content
        if (selectedIcon === 'emoji' && currentEmoji) {
            previewIconContent.textContent = currentEmoji;
            previewIconContent.style.fontSize = (iconSize * 0.8) + 'px';
        } else if (selectedIcon === 'custom' && customIconData) {
            previewIconContent.innerHTML = `<img src="${customIconData}" style="width:100%;height:100%">`;
        } else if (PRESET_ICONS[selectedIcon]) {
            const path = PRESET_ICONS[selectedIcon];
            previewIconContent.innerHTML = `<svg viewBox="0 0 24 24" style="width:100%;height:100%"><path fill="${iconColor}" d="${path}"/></svg>`;
        }

        // Update position info
        if (useCustomIconPosition) {
            iconPositionInfo.textContent = `Icon: Custom position (${Math.round(iconPosX * 100)}%, ${Math.round(iconPosY * 100)}%)`;
        } else {
            iconPositionInfo.textContent = `Icon: ${getIconPosition() === 'left' ? 'Left' : 'Right'} side`;
        }

        // Update text position based on icon location
        const iconLeft = parseFloat(previewIcon.style.left) || 0;
        const iconTop = parseFloat(previewIcon.style.top) || 0;
        updatePreviewTextPosition(iconLeft, iconTop, iconSize, labelWidth, labelHeight);
    } else {
        previewIcon.style.display = 'none';
        iconPositionInfo.textContent = 'Icon: Not selected';

        // Reset text position when no icon - center text vertically
        previewText.style.position = 'absolute';
        previewText.style.left = edgePadding + 'px';
        previewText.style.width = (labelWidth - edgePadding * 2) + 'px';
        previewText.style.top = '0px';
        previewText.style.marginLeft = '0';
        previewText.style.marginRight = '0';
        previewText.style.marginTop = '0';

        // Center text vertically after layout
        centerPreviewText(previewText, labelHeight);
    }
}

// Helper to center text vertically in preview
function centerPreviewText(textElement, labelHeight) {
    setTimeout(() => {
        const textHeight = textElement.offsetHeight;
        const centeredTop = (labelHeight - textHeight) / 2;
        textElement.style.top = Math.max(0, centeredTop) + 'px';
    }, 10);
}

// Get start padding based on label height (matches PDF logic)
function getStartPadding(labelHeight) {
    if (labelHeight <= 0.5) return 0.06;
    if (labelHeight <= 1.0) return 0.15;
    if (labelHeight <= 1.5) return 0.2;
    return 0.25;
}

// Reset icon position to default
function resetIconPosition() {
    useCustomIconPosition = false;
    iconPosX = 0.03;
    iconPosY = 0.5;
    updateLabelPreview();
}

// Toggle snap-to-center functionality
function toggleSnap(enabled) {
    snapEnabled = enabled;
}

// Toggle icon options section
function toggleIconOptions() {
    const content = document.getElementById('iconOptionsContent');
    const toggle = document.getElementById('iconOptionsToggle');
    if (content && toggle) {
        const isHidden = content.style.display === 'none';
        content.style.display = isHidden ? 'block' : 'none';
        toggle.textContent = isHidden ? '−' : '+';
        const header = document.querySelector('.icon-options-header');
        if (header) header.setAttribute('aria-expanded', isHidden ? 'true' : 'false');
    }
}

// Show/hide preview controls based on whether icon is selected
function updatePreviewControlsVisibility() {
    const hasIcon = selectedIcon !== 'none';
    const positionInfo = document.getElementById('previewPositionInfo');
    const controls = document.getElementById('previewControls');

    if (positionInfo) positionInfo.style.display = hasIcon ? 'flex' : 'none';
    if (controls) controls.style.display = hasIcon ? 'flex' : 'none';
}

// Snap threshold in pixels
const SNAP_THRESHOLD = 8;

// Setup drag and drop for icon positioning
function setupIconDragDrop() {
    const previewIcon = document.getElementById('previewIcon');
    const labelPreview = document.getElementById('labelPreview');
    const snapLineH = document.getElementById('snapLineH');
    const snapLineV = document.getElementById('snapLineV');

    if (!previewIcon || !labelPreview) return;

    let isDragging = false;
    let startX, startY;
    let iconStartX, iconStartY;

    function handleDragMove(clientX, clientY) {
        const rect = labelPreview.getBoundingClientRect();
        const template = TEMPLATES[currentTemplate];
        const iconSize = Math.min(template.height * 0.6, template.width * 0.2, 0.5) * PREVIEW_SCALE;

        // Calculate new position
        let newX = iconStartX + (clientX - startX);
        let newY = iconStartY + (clientY - startY);

        // Use same edge padding as PDF (0.06 inches * 96 DPI)
        const edgePadding = Math.round(0.06 * PREVIEW_SCALE);

        // Constrain to label bounds with padding (matching PDF behavior)
        newX = Math.max(edgePadding, Math.min(rect.width - edgePadding - iconSize, newX));
        newY = Math.max(edgePadding, Math.min(rect.height - edgePadding - iconSize, newY));

        // Minimum text width to prevent wrapping (40% of label width)
        const minTextWidth = rect.width * 0.4;
        const currentIconPadding = iconTextPadding;

        // Calculate where the icon center will be
        const iconCenterX = newX + iconSize / 2;
        const labelCenterX = rect.width / 2;

        // If icon is on left side, limit how far right it can go
        if (iconCenterX < labelCenterX) {
            const maxIconRight = rect.width - edgePadding - minTextWidth - currentIconPadding;
            if (newX + iconSize > maxIconRight) {
                newX = maxIconRight - iconSize;
            }
        }
        // If icon is on right side, limit how far left it can go
        else if (iconCenterX > labelCenterX) {
            const minIconLeft = edgePadding + minTextWidth + currentIconPadding;
            if (newX < minIconLeft) {
                newX = minIconLeft;
            }
        }

        // Re-apply edge constraints after text width constraints
        newX = Math.max(edgePadding, Math.min(rect.width - edgePadding - iconSize, newX));

        // Calculate center of icon (update after constraints)
        const finalIconCenterX = newX + iconSize / 2;
        const iconCenterY = newY + iconSize / 2;
        const labelCenterY = rect.height / 2;

        // Snap to center horizontally (only if snap is enabled)
        let snappedH = false;
        if (snapEnabled && Math.abs(finalIconCenterX - labelCenterX) < SNAP_THRESHOLD) {
            newX = labelCenterX - iconSize / 2;
            snappedH = true;
        }

        // Snap to center vertically (only if snap is enabled)
        let snappedV = false;
        if (snapEnabled && Math.abs(iconCenterY - labelCenterY) < SNAP_THRESHOLD) {
            newY = labelCenterY - iconSize / 2;
            snappedV = true;
        }

        // Show/hide snap lines (only show when snap is enabled)
        if (snapLineV) snapLineV.classList.toggle('visible', snapEnabled && snappedH);
        if (snapLineH) snapLineH.classList.toggle('visible', snapEnabled && snappedV);

        // Update icon position
        previewIcon.style.left = newX + 'px';
        previewIcon.style.top = newY + 'px';

        // Store as percentage (center of icon)
        iconPosX = (newX + iconSize / 2) / rect.width;
        iconPosY = (newY + iconSize / 2) / rect.height;
        useCustomIconPosition = true;

        // Update position info
        const iconPositionInfo = document.getElementById('iconPositionInfo');
        if (iconPositionInfo) {
            let posText = `Icon: Custom (${Math.round(iconPosX * 100)}%, ${Math.round(iconPosY * 100)}%)`;
            if (snappedH && snappedV) posText = 'Icon: Centered';
            else if (snappedH) posText = 'Icon: Centered horizontally';
            else if (snappedV) posText = 'Icon: Centered vertically';
            iconPositionInfo.textContent = posText;
        }

        // Update text positioning based on icon location
        updatePreviewTextPosition(newX, newY, iconSize, rect.width, rect.height);
    }

    function handleDragEnd() {
        if (isDragging) {
            isDragging = false;
            previewIcon.classList.remove('dragging');
            // Hide snap lines
            if (snapLineV) snapLineV.classList.remove('visible');
            if (snapLineH) snapLineH.classList.remove('visible');
        }
    }

    previewIcon.addEventListener('mousedown', (e) => {
        isDragging = true;
        previewIcon.classList.add('dragging');
        startX = e.clientX;
        startY = e.clientY;
        iconStartX = parseFloat(previewIcon.style.left) || 0;
        iconStartY = parseFloat(previewIcon.style.top) || 0;
        e.preventDefault();
    });

    document.addEventListener('mousemove', (e) => {
        if (!isDragging) return;
        handleDragMove(e.clientX, e.clientY);
    });

    document.addEventListener('mouseup', handleDragEnd);

    // Touch support
    previewIcon.addEventListener('touchstart', (e) => {
        isDragging = true;
        previewIcon.classList.add('dragging');
        const touch = e.touches[0];
        startX = touch.clientX;
        startY = touch.clientY;
        iconStartX = parseFloat(previewIcon.style.left) || 0;
        iconStartY = parseFloat(previewIcon.style.top) || 0;
        e.preventDefault();
    }, { passive: false });

    document.addEventListener('touchmove', (e) => {
        if (!isDragging) return;
        const touch = e.touches[0];
        handleDragMove(touch.clientX, touch.clientY);
    }, { passive: false });

    document.addEventListener('touchend', handleDragEnd);
}

// Update text position in preview based on icon location
function updatePreviewTextPosition(iconX, iconY, iconSize, labelWidth, labelHeight) {
    const previewText = document.getElementById('previewText');
    if (!previewText) return;

    const template = TEMPLATES[currentTemplate];
    const iconRight = iconX + iconSize;
    const iconBottom = iconY + iconSize;
    const iconCenterX = iconX + iconSize / 2;
    const iconCenterY = iconY + iconSize / 2;

    // Match PDF padding exactly: 0.06 inches * 96 DPI = ~6px
    const edgePadding = Math.round(0.06 * PREVIEW_SCALE);
    const currentIconPadding = iconTextPadding;

    let textLeft, textWidth;

    // Check if icon is horizontally centered
    const isHorizontallyCentered = Math.abs(iconCenterX - labelWidth / 2) < SNAP_THRESHOLD;

    if (isHorizontallyCentered) {
        // Icon is horizontally centered - text goes full width below or above
        textLeft = edgePadding;
        textWidth = labelWidth - (edgePadding * 2);
    } else if (iconCenterX < labelWidth / 2) {
        // Icon is on left side - text to the right of icon
        textLeft = iconRight + currentIconPadding;
        textWidth = labelWidth - edgePadding - iconRight - currentIconPadding;
    } else {
        // Icon is on right side - text on left
        textLeft = edgePadding;
        textWidth = iconX - edgePadding - currentIconPadding;
    }

    // Apply horizontal positions first so we can measure text height
    previewText.style.position = 'absolute';
    previewText.style.left = textLeft + 'px';
    previewText.style.width = textWidth + 'px';
    previewText.style.top = '0px';
    previewText.style.marginLeft = '0';
    previewText.style.marginRight = '0';
    previewText.style.marginTop = '0';

    // Center text vertically after layout
    if (isHorizontallyCentered && iconCenterY < labelHeight / 2) {
        // Icon in top half, text goes below icon
        previewText.style.top = (iconBottom + currentIconPadding) + 'px';
    } else {
        // Center text vertically in label
        centerPreviewText(previewText, labelHeight);
    }
}

// Setup return address form listeners for live preview
function setupReturnAddressPreviewListeners() {
    const fields = [
        'returnTitle', 'returnFirst', 'returnLast', 'returnSuffix',
        'returnAddress1', 'returnAddress2', 'returnCity', 'returnState',
        'returnPostalCode', 'returnCountry'
    ];

    fields.forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            el.addEventListener('input', updateLabelPreview);
        }
    });
}

const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const status = document.getElementById('status');
const templateSelect = document.getElementById('templateSelect');

templateSelect.addEventListener('change', (e) => {
    currentTemplate = e.target.value;
    updateManualFullSheetHint();
    updateManualStats();
    updateUploadFullSheetHint();
    updateUploadPreviewStats();
    updateReturnTemplateInfo();
    updateSkipLabelsMax();
    updateSkipExample();
    updateLabelPreview();
});

// Get the number of labels to skip
function getSkipCount() {
    const skipInput = document.getElementById('skipLabels');
    const value = parseInt(skipInput.value, 10);
    if (isNaN(value) || value < 0) return 0;
    // Never skip the whole sheet, even if a larger number is typed in
    const template = TEMPLATES[currentTemplate];
    return template ? Math.min(value, template.cols * template.rows - 1) : value;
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
    currentRegion = region;

    // Update button styles
    document.getElementById('regionUS').classList.toggle('active', region === 'US');
    document.getElementById('regionUK').classList.toggle('active', region === 'UK');

    // Update region info text
    const regionInfo = document.getElementById('regionInfo');
    if (region === 'US') {
        regionInfo.textContent = 'Paper: 8.5" × 11" (Letter)';
        TEMPLATES = { ...US_TEMPLATES };
        currentTemplate = '8160'; // Default US template
    } else {
        regionInfo.textContent = 'Paper: 210 × 297mm (A4)';
        TEMPLATES = { ...UK_TEMPLATES };
        currentTemplate = 'J8160'; // Default UK template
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
}

// Update template dropdown based on current region
function updateTemplateDropdown() {
    const select = document.getElementById('templateSelect');
    select.innerHTML = '';

    Object.keys(TEMPLATES).forEach(key => {
        const t = TEMPLATES[key];
        const option = document.createElement('option');
        option.value = key;
        option.textContent = `${t.name} (${t.desc})${t.popular ? ' ⭐ Most Popular' : ''}`;
        select.appendChild(option);
    });

    select.value = currentTemplate;
}

// Update printing instructions based on region
function updatePrintingInstructions() {
    const instructions = document.querySelector('.instructions ul');
    if (instructions) {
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
    previewPrevPage: () => changeSheetPreviewPage(-1),
    previewNextPage: () => changeSheetPreviewPage(1),
    clearReturnForm: () => clearReturnForm(),
    forgetSavedData: () => forgetSavedData(),
    loadSheetLink: () => loadSheetLink()
};

const CHANGE_ACTIONS = {
    updateFontFromGlobal: () => updateFontFromGlobal(),
    updateUploadPreviewStats: () => updateUploadPreviewStats(),
    updateManualStats: () => updateManualStats(),
    setIconColor: value => setIconColor(value),
    setIconPosition: value => setIconPosition(value),
    toggleSnap: value => toggleSnap(value)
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

    // Re-center preview text after fonts and layout are fully loaded
    setTimeout(() => updateLabelPreview(), 100);
});

// Also update preview after all resources (fonts, images) are loaded
window.addEventListener('load', () => {
    updateLabelPreview();
});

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

// Preload all preset icons to cache
async function preloadIcons() {
    for (const iconName of Object.keys(PRESET_ICONS)) {
        if (!iconCache[iconName]) {
            iconCache[iconName] = await getPresetIconDataUrl(iconName);
        }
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

// Update return template info display
function updateReturnTemplateInfo() {
    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const info = document.getElementById('returnTemplateInfo');
    if (info) {
        // Use the name from the template object, or fall back to the template key
        const templateName = template.name ? template.name.split(' - ')[0] : currentTemplate;
        info.textContent = `${templateName} - ${labelsPerPage} labels per sheet`;
    }
}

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
            manualAddresses = JSON.parse(saved);
            updateAddressesList();
            if (manualAddresses.length > 0) {
                showStatus(`Restored ${manualAddresses.length} saved address${manualAddresses.length !== 1 ? 'es' : ''} from your last session.`, 'success');
            }
        }
    } catch (e) {
        console.warn('Could not load from localStorage:', e);
    }
}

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
            previewAddresses = JSON.parse(saved);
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

// Save return address to localStorage
function saveReturnAddressToStorage() {
    const returnAddress = getReturnAddressFromForm();
    if (returnAddress) {
        try {
            localStorage.setItem(RETURN_STORAGE_KEY, JSON.stringify(returnAddress));
        } catch (e) {
            console.warn('Could not save return address to localStorage:', e);
        }
    }
}

// Load return address from localStorage
function loadReturnAddressFromStorage() {
    try {
        const saved = localStorage.getItem(RETURN_STORAGE_KEY);
        if (saved) {
            const addr = JSON.parse(saved);
            document.getElementById('returnTitle').value = addr.title || '';
            document.getElementById('returnFirst').value = addr.firstName || '';
            document.getElementById('returnLast').value = addr.lastName || '';
            document.getElementById('returnSuffix').value = addr.suffix || '';
            document.getElementById('returnAddress1').value = addr.address1 || '';
            document.getElementById('returnAddress2').value = addr.address2 || '';
            document.getElementById('returnAddress2SameLine').checked = addr.address2SameLine || false;
            document.getElementById('returnAddress2Option').style.display = addr.address2 ? '' : 'none';
            document.getElementById('returnCity').value = addr.city || '';
            document.getElementById('returnState').value = addr.state || '';
            document.getElementById('returnPostalCode').value = addr.postalCode || '';
            document.getElementById('returnCountry').value = addr.country || '';
        }
    } catch (e) {
        console.warn('Could not load return address from localStorage:', e);
    }
}

// Get return address from form
function getReturnAddressFromForm() {
    const firstName = document.getElementById('returnFirst').value.trim();
    const lastName = document.getElementById('returnLast').value.trim();
    const address1 = document.getElementById('returnAddress1').value.trim();
    const city = document.getElementById('returnCity').value.trim();
    const state = document.getElementById('returnState').value.trim();
    const postalCode = document.getElementById('returnPostalCode').value.trim();

    // For return address: First name is optional (allows "The Smith Family" style)
    // State/County is also optional (supports international addresses)
    if (!lastName || !address1 || !city || !postalCode) {
        return null;
    }

    return {
        title: document.getElementById('returnTitle').value.trim(),
        firstName,
        lastName,
        suffix: document.getElementById('returnSuffix').value.trim(),
        address1,
        address2: document.getElementById('returnAddress2').value.trim(),
        address2SameLine: document.getElementById('returnAddress2SameLine').checked,
        city,
        state,
        postalCode,
        country: document.getElementById('returnCountry').value.trim()
    };
}

// Clear return address form
function clearReturnForm() {
    document.getElementById('returnTitle').value = '';
    document.getElementById('returnFirst').value = '';
    document.getElementById('returnLast').value = '';
    document.getElementById('returnSuffix').value = '';
    document.getElementById('returnAddress1').value = '';
    document.getElementById('returnAddress2').value = '';
    document.getElementById('returnAddress2SameLine').checked = false;
    document.getElementById('returnAddress2Option').style.display = 'none';
    document.getElementById('returnCity').value = '';
    document.getElementById('returnState').value = '';
    document.getElementById('returnPostalCode').value = '';
    document.getElementById('returnCountry').value = '';
    document.querySelectorAll('#returnSection .field-error').forEach(input => setFieldError(input, false));
    try {
        localStorage.removeItem(RETURN_STORAGE_KEY);
    } catch (e) {}
    updateLabelPreview();
}

// Remove every address this browser has remembered (manual, uploaded and return)
function forgetSavedData() {
    if (!confirm('Remove all addresses saved in this browser? This cannot be undone.')) return;

    cancelEdit();
    manualAddresses = [];
    updateAddressesList();
    cancelPreview();
    clearReturnForm();
    try {
        [STORAGE_KEY, UPLOAD_STORAGE_KEY, RETURN_STORAGE_KEY].forEach(key => localStorage.removeItem(key));
    } catch (e) {
        console.warn('Could not clear saved addresses:', e);
    }
    updateLabelPreview();
    showStatus('Saved addresses have been removed from this browser.', 'success');
}

// Clear all saved addresses
function clearAllAddresses() {
    if (manualAddresses.length === 0) return;
    if (confirm(`Are you sure you want to delete all ${manualAddresses.length} address${manualAddresses.length !== 1 ? 'es' : ''}? This cannot be undone.`)) {
        manualAddresses = [];
        saveAddressesToStorage();
        updateAddressesList();
        showStatus('All addresses have been cleared.', 'success');
    }
}

function switchTab(tab) {
    const sectionIds = { upload: 'uploadSection', manual: 'manualSection', return: 'returnSection' };
    const section = document.getElementById(sectionIds[tab]);
    if (!section || section.classList.contains('active')) return;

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
});

function showStatus(message, type) {
    status.textContent = message;
    status.className = `status ${type}`;
    status.style.display = 'block';
}

// Split delimited text (CSV, TSV or semicolon-separated) into rows of cells.
// Follows the usual CSV rules: fields may be wrapped in double quotes, a quoted
// field may contain the delimiter or line breaks, and "" inside quotes is a
// literal quote. Line breaks inside a cell become spaces; blank rows are dropped.
function parseDelimited(content) {
    const text = content.replace(/^﻿/, '');
    const delimiter = detectDelimiter(text);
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
        } else if (char === '"') {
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
    endRow();
    return rows;
}

// Pick the separator used most often in the first line (outside quotes)
function detectDelimiter(text) {
    const counts = { '\t': 0, ',': 0, ';': 0 };
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
        const char = text[i];
        if (char === '"') {
            inQuotes = !inQuotes;
        } else if (!inQuotes) {
            if (char === '\n' || char === '\r') break;
            if (char in counts) counts[char]++;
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
    const hasPlace = columns.city !== undefined || columns.postalCode !== undefined || columns.cityStateZip !== undefined;
    if (hasName && columns.address1 !== undefined && hasPlace) {
        return { columns, guessed: false };
    }
    return { columns: guessColumnsByPosition(headerRow), guessed: true };
}

function parseData(content) {
    return parseRows(parseDelimited(content));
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

    // Spreadsheets store ZIP codes as numbers and drop leading zeros (02101 -> 2101)
    const dataRows = rows.slice(1).map(row => row.map((cell, col) =>
        (headerParts[col] || '').includes('zip') && /^\d{3,4}$/.test(cell) ? cell.padStart(5, '0') : cell
    ));

    const columns = columnsOverride || resolveColumns(rows[0]).columns;
    const hasPlace = columns.city !== undefined || columns.postalCode !== undefined;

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
            postalCode: get('postalCode'),
            country: get('country')
        };
        const hasContent = Object.values(address).some(value => value !== '' && value !== false);
        return hasContent ? address : null;
    }).filter(item => item !== null);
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
    ['cityStateZip', 'City, State and ZIP (one column)']
];

// The rows of the file or sheet that was last loaded (null once it is cleared
// or after a page reload), and which of its columns is used for each field.
let uploadedRows = null;
let uploadedColumns = null;

function setUploadedRows(rows) {
    const panel = document.getElementById('columnMap');
    uploadedRows = rows;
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
    saveUploadedAddressesToStorage();
    renderUploadPreviewList();

    const count = previewAddresses.length;
    if (count > 0) {
        showStatus(`Now reading ${count} address${count !== 1 ? 'es' : ''} with your column choices.`, 'success');
    } else {
        showStatus('No addresses found with those column choices.', 'error');
    }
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

// One row of a review list (uploaded or manual addresses)
function addressItemHtml(address, index, idPrefix, kind) {
    const display = getAddressDisplayText(address);
    const problems = addressProblems(address);
    const warning = problems.length > 0
        ? `<div class="preview-item-warning">⚠ Missing ${escapeHtml(problems.join(', '))}</div>`
        : '';
    return `
        <div class="preview-item${problems.length > 0 ? ' has-warning' : ''}" id="${idPrefix}-${index}">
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
        if (country && country.toUpperCase() !== 'USA' && country.toUpperCase() !== 'US') {
            locationParts.push(country);
        }
        const location = locationParts.join(' ');

        return { fullname, addressLine1, addressLine2, address2SameLine, location, city, state, postalCode, country };
    } else {
        // Old format - use as-is for backward compatibility
        return {
            fullname: addressData.fullname || '',
            addressLine1: addressData.address || '',
            addressLine2: '',
            address2SameLine: false,
            location: addressData.cityStateZip || '',
            city: '',
            state: '',
            postalCode: '',
            country: ''
        };
    }
}

function drawLabel(pdf, addressData, x, y, template, iconDataUrl, fontFamily = getSelectedFont()) {
    if (!addressData) return;

    const formatted = formatAddressForLabel(addressData);
    const iconPosition = getIconPosition();
    const hasIcon = iconDataUrl && selectedIcon !== 'none';

    // Build all address lines
    const addressLines = [];
    addressLines.push({ text: formatted.fullname, isBold: true });

    if (formatted.address2SameLine && formatted.addressLine2) {
        addressLines.push({ text: formatted.addressLine1 + ' ' + formatted.addressLine2, isBold: false });
    } else {
        addressLines.push({ text: formatted.addressLine1, isBold: false });
        if (formatted.addressLine2) {
            addressLines.push({ text: formatted.addressLine2, isBold: false });
        }
    }

    // For UK/international: City and Postcode on separate lines per Royal Mail guidelines
    // For US: City, State ZIP on one line per USPS guidelines
    if (currentRegion === 'UK') {
        // UK format per Royal Mail:
        // - POST TOWN (uppercase) - county is optional but can be included
        // - POSTCODE (uppercase, on its own line)
        // - COUNTRY (uppercase, only if international)
        let cityLine = '';
        if (formatted.city) {
            cityLine = formatted.city.toUpperCase();
        }
        // Add county/region if provided (Royal Mail says optional but some prefer it)
        if (formatted.state) {
            cityLine += (cityLine ? ', ' : '') + formatted.state;
        }
        if (cityLine) {
            addressLines.push({ text: cityLine, isBold: false });
        }
        if (formatted.postalCode) {
            addressLines.push({ text: formatted.postalCode.toUpperCase(), isBold: false });
        }
        // Only show country if it's NOT United Kingdom (for international mail TO UK)
        if (formatted.country &&
            formatted.country.toUpperCase() !== 'UNITED KINGDOM' &&
            formatted.country.toUpperCase() !== 'UK' &&
            formatted.country.toUpperCase() !== 'GB' &&
            formatted.country.toUpperCase() !== 'GREAT BRITAIN') {
            addressLines.push({ text: formatted.country.toUpperCase(), isBold: false });
        }
    } else {
        // US format per USPS: CITY, STATE ZIP on one line
        addressLines.push({ text: formatted.location, isBold: false });
    }

    // Filter out empty lines
    const filteredLines = addressLines.filter(line => line.text && line.text.trim());

    // Base font sizes based on label size
    let baseFontSize, minFontSize, lineSpacingRatio, startPadding;

    if (template.height <= 0.5) {
        baseFontSize = 7;
        minFontSize = 5;
        lineSpacingRatio = 1.15;
        startPadding = 0.06;
    } else if (template.height <= 1.0) {
        baseFontSize = 10;
        minFontSize = 7;
        lineSpacingRatio = 1.3;
        startPadding = 0.15;
    } else if (template.height <= 1.5) {
        baseFontSize = 11;
        minFontSize = 8;
        lineSpacingRatio = 1.3;
        startPadding = 0.2;
    } else {
        baseFontSize = 12;
        minFontSize = 9;
        lineSpacingRatio = 1.35;
        startPadding = 0.25;
    }

    const padding = 0.06;

    // Calculate icon size based on label height (icon is square)
    const iconSize = hasIcon ? Math.min(template.height * 0.6, template.width * 0.2, 0.5) : 0;
    // Convert pixel padding to inches (96 pixels per inch in preview)
    const iconPadding = hasIcon ? (iconTextPadding / PREVIEW_SCALE) : 0;

    // Adjust text area for icon
    let textStartX, textMaxWidth, iconX, iconY;

    // Track if we need to adjust vertical start for centered icon
    let textStartY = null;

    if (hasIcon && useCustomIconPosition) {
        // Custom position - icon placed at user-specified location
        iconX = x + (iconPosX * template.width) - (iconSize / 2);
        iconY = y + (iconPosY * template.height) - (iconSize / 2);

        // Constrain to label bounds
        iconX = Math.max(x + padding, Math.min(x + template.width - padding - iconSize, iconX));
        iconY = Math.max(y + padding, Math.min(y + template.height - padding - iconSize, iconY));

        // Determine if icon is on left or right half to adjust text
        const iconCenterX = iconX + iconSize / 2;
        const iconCenterY = iconY + iconSize / 2;
        const labelCenterX = x + template.width / 2;
        const labelCenterY = y + template.height / 2;

        // Check if icon is horizontally centered (within snap threshold converted to inches)
        const snapThresholdInches = 0.05; // ~5 pixels at 96dpi
        const isHorizontallyCentered = Math.abs(iconCenterX - labelCenterX) < snapThresholdInches;

        if (isHorizontallyCentered) {
            // Icon is centered - text goes below if icon is in top half, above if in bottom
            textStartX = x + padding;
            textMaxWidth = template.width - (padding * 2);
            if (iconCenterY < labelCenterY) {
                // Icon in top half, text starts below icon
                textStartY = iconY + iconSize + iconPadding;
            }
            // If icon in bottom half, text starts at normal position (top)
        } else if (iconCenterX < labelCenterX) {
            // Icon is on left side
            textStartX = iconX + iconSize + iconPadding;
            textMaxWidth = template.width - padding - (iconX - x) - iconSize - iconPadding;
        } else {
            // Icon is on right side
            textStartX = x + padding;
            textMaxWidth = iconX - x - padding - iconPadding;
        }
    } else if (hasIcon && iconPosition === 'left') {
        iconX = x + padding;
        // Center icon vertically within the label
        iconY = y + (template.height / 2) - iconSize;
        textStartX = x + padding + iconSize + iconPadding;
        textMaxWidth = template.width - (padding * 2) - iconSize - iconPadding;
    } else if (hasIcon && iconPosition === 'right') {
        textStartX = x + padding;
        textMaxWidth = template.width - (padding * 2) - iconSize - iconPadding;
        iconX = x + template.width - padding - iconSize;
        // Center icon vertically within the label
        iconY = y + (template.height / 2) - iconSize;
    } else {
        textStartX = x + padding;
        textMaxWidth = template.width - (padding * 2);
    }

    const maxHeight = template.height - (padding * 2) - startPadding;

    // Auto-fit: Find optimal font size that fits all content
    let fontSize = baseFontSize;
    let totalHeight;

    do {
        pdf.setFontSize(fontSize);
        const lineSpacing = (fontSize / 72) * lineSpacingRatio; // Convert pt to inches
        totalHeight = 0;

        for (const line of filteredLines) {
            pdf.setFont(fontFamily, line.isBold ? "bold" : "normal");
            const wrappedLines = pdf.splitTextToSize(line.text, textMaxWidth);
            totalHeight += wrappedLines.length * lineSpacing;
        }

        if (totalHeight <= maxHeight) break;
        fontSize -= 0.5;
    } while (fontSize >= minFontSize);

    // Draw icon if present
    if (hasIcon && iconDataUrl && iconX !== undefined && iconY !== undefined) {
        try {
            pdf.addImage(iconDataUrl, 'PNG', iconX, iconY, iconSize, iconSize);
        } catch (e) {
            console.warn('Could not add icon to PDF:', e);
        }
    }

    // Now draw the text - vertically centered in label
    const lineSpacing = (fontSize / 72) * lineSpacingRatio;
    // Calculate vertical center position for text block
    // totalHeight already calculated in the font-fitting loop above
    const textBlockTop = y + (template.height - totalHeight) / 2;
    let currentY = textStartY !== null ? textStartY : textBlockTop + lineSpacing * 0.85;

    for (const line of filteredLines) {
        pdf.setFont(fontFamily, line.isBold ? "bold" : "normal");
        pdf.setFontSize(line.isBold ? fontSize + 1 : fontSize);

        const wrappedLines = pdf.splitTextToSize(line.text, textMaxWidth);
        for (const wrappedLine of wrappedLines) {
            if (currentY > y + template.height - padding) break;
            pdf.text(wrappedLine, textStartX, currentY);
            currentY += lineSpacing;
        }
    }
}

// The PDF's built-in fonts only cover Western European characters. When an
// address needs more (e.g. Polish, Greek, Cyrillic), the matching DejaVu font
// is loaded on demand and embedded in the PDF instead.
const UNICODE_FONTS = {
    helvetica: { name: 'DejaVuSans', normal: 'DejaVuSans.ttf', bold: 'DejaVuSans-Bold.ttf' },
    times: { name: 'DejaVuSerif', normal: 'DejaVuSerif.ttf', bold: 'DejaVuSerif-Bold.ttf' },
    courier: { name: 'DejaVuSansMono', normal: 'DejaVuSansMono.ttf', bold: 'DejaVuSansMono-Bold.ttf' }
};

// All text that will be printed for a list of addresses (null entries are skipped labels)
function collectLabelText(addresses) {
    const seen = new Set();
    let text = '';
    for (const address of addresses) {
        if (!address || seen.has(address)) continue;
        seen.add(address);
        for (const value of Object.values(address)) {
            if (typeof value === 'string') text += value + value.toUpperCase();
        }
    }
    return text;
}

// Load one font file (base64) from vendor/fonts. A <script> tag is used so
// this also works when index.html is opened straight from disk.
function loadFontFile(fileName) {
    const loaded = () => (window.LABEL_MAKER_FONTS || {})[fileName];
    if (loaded()) return Promise.resolve(loaded());
    return new Promise((resolve, reject) => {
        const script = document.createElement('script');
        script.src = 'vendor/fonts/' + fileName.replace(/\.ttf$/, '.js');
        script.onload = () => (loaded() ? resolve(loaded()) : reject(new Error('Font file is empty: ' + fileName)));
        script.onerror = () => reject(new Error('Could not load font: ' + fileName));
        document.head.appendChild(script);
    });
}

// Characters in the text that the embedded font has no glyph for
function findUnprintableCharacters(pdf, fontName, text) {
    const metadata = pdf.getFont(fontName, 'normal').metadata;
    if (!metadata || typeof metadata.characterToGlyph !== 'function') return [];
    const missing = new Set();
    for (const char of text) {
        const code = char.codePointAt(0);
        if (code < 0x20 || missing.has(char)) continue;
        if (code > 0xFFFF || !metadata.characterToGlyph(code)) missing.add(char);
    }
    return Array.from(missing);
}

// Build the PDF for a list of addresses (null entries are skipped positions).
// If drawOps is an array, every piece of text and every image placed on the
// page is also recorded in it, so the on-screen preview can show the same layout.
// The returned document has a fontNote property: a sentence to show the user
// when some characters could not be handled ('' when all is well).
// withIcon adds the icon, emoji or image chosen on the Return Address tab;
// it is only meant for return labels.
async function generateLabelsPDF(addresses, { drawOps = null, withIcon = false } = {}) {
    const template = TEMPLATES[currentTemplate];
    const { jsPDF } = window.jspdf;

    const labelText = collectLabelText(addresses);
    const needsUnicodeFont = /[^\u0000-\u00FF]/.test(labelText);
    let fontFamily = getSelectedFont();
    let fontNote = '';

    const pdf = new jsPDF({
        orientation: 'portrait',
        unit: 'in',
        format: currentRegion === 'US' ? 'letter' : 'a4',
        compress: needsUnicodeFont // embedded fonts are large; compress the file
    });

    if (needsUnicodeFont) {
        const font = UNICODE_FONTS[fontFamily] || UNICODE_FONTS.helvetica;
        try {
            const [normal, bold] = await Promise.all([loadFontFile(font.normal), loadFontFile(font.bold)]);
            pdf.addFileToVFS(font.normal, normal);
            pdf.addFont(font.normal, font.name, 'normal');
            pdf.addFileToVFS(font.bold, bold);
            pdf.addFont(font.bold, font.name, 'bold');
            fontFamily = font.name;

            const missing = findUnprintableCharacters(pdf, font.name, labelText);
            if (missing.length > 0) {
                fontNote = ` Note: these characters are not available in the PDF font and may print as blanks: ${missing.slice(0, 12).join(' ')}`;
            }
            if (/[\u0590-\u08FF]/.test(labelText)) {
                fontNote += ' Note: right-to-left text (such as Hebrew or Arabic) may not print in the correct order.';
            }
        } catch (error) {
            console.warn('Could not load the extended font:', error);
            fontNote = ' Note: the extended font could not be loaded, so accented or non-English characters may not print correctly.';
        }
    }

    // Get icon data URL if an icon is selected
    let iconDataUrl = null;
    if (withIcon && selectedIcon !== 'none') {
        if (selectedIcon === 'custom' && customIconData) {
            iconDataUrl = customIconData;
        } else if (selectedIcon === 'emoji' && currentEmoji) {
            iconDataUrl = await getEmojiDataUrl(currentEmoji);
        } else if (iconCache[selectedIcon]) {
            iconDataUrl = iconCache[selectedIcon];
        } else {
            iconDataUrl = await getPresetIconDataUrl(selectedIcon);
        }
    }

    pdf.fontNote = fontNote;

    let currentPage = 0;
    if (drawOps) {
        const drawText = pdf.text.bind(pdf);
        const drawImage = pdf.addImage.bind(pdf);
        pdf.text = (text, x, y, ...rest) => {
            const font = pdf.getFont();
            drawOps.push({ type: 'text', page: currentPage, text, x, y, size: pdf.getFontSize(), fontName: font.fontName, bold: font.fontStyle === 'bold' });
            return drawText(text, x, y, ...rest);
        };
        pdf.addImage = (data, format, x, y, width, height, ...rest) => {
            drawOps.push({ type: 'image', page: currentPage, data, x, y, width, height });
            return drawImage(data, format, x, y, width, height, ...rest);
        };
    }

    const labelsPerPage = template.cols * template.rows;
    const totalPages = Math.ceil(addresses.length / labelsPerPage);

    for (let page = 0; page < totalPages; page++) {
        currentPage = page;
        if (page > 0) pdf.addPage();

        const pageStartIndex = page * labelsPerPage;

        for (let row = 0; row < template.rows; row++) {
            for (let col = 0; col < template.cols; col++) {
                const labelIndex = pageStartIndex + (row * template.cols) + col;
                if (labelIndex >= addresses.length) break;

                const addressData = addresses[labelIndex];
                const x = template.sideMargin + (col * template.hPitch);
                const y = template.topMargin + (row * template.vPitch);

                drawLabel(pdf, addressData, x, y, template, iconDataUrl, fontFamily);
            }
        }
    }

    return pdf;
}

// Which tab is showing: 'upload', 'manual' or 'return'
function activeSource() {
    const active = document.querySelector('.input-section.active');
    if (active && active.id === 'manualSection') return 'manual';
    if (active && active.id === 'returnSection') return 'return';
    return 'upload';
}

// Test sheet: when the user asks for one and the tab that is showing has no
// addresses yet, the sheet is filled with sample addresses instead.
let sampleSheetRequested = false;

function setSampleSheet(show) {
    sampleSheetRequested = show;
    sheetPreviewPage = 0;
    renderSheetPreview();
}

// True when the test sheet (not the user's own addresses) is what would print
function showingSampleSheet(source) {
    return sampleSheetRequested && getOwnPrintList(source) === null;
}

// One full sheet of the sample addresses, repeated to fill every position
function getSamplePrintList() {
    const template = TEMPLATES[currentTemplate];
    if (!template) return null;
    const rows = getSampleAddresses();
    const samples = parseRows(rows, resolveColumns(rows[0]).columns);
    if (samples.length === 0) return null;

    const labelsPerPage = template.cols * template.rows;
    const skipCount = getSkipCount();
    const list = Array.from({ length: labelsPerPage - skipCount }, (_, index) => samples[index % samples.length]);
    return skipCount > 0 ? [...Array(skipCount).fill(null), ...list] : list;
}

// The labels that would be printed for a tab, in sheet order, with null for
// each skipped position. Returns null when that tab has nothing to print yet.
function getPrintList(source) {
    const own = getOwnPrintList(source);
    if (own === null && sampleSheetRequested) return getSamplePrintList();
    return own;
}

// The same, for the user's own addresses only (never the test sheet)
function getOwnPrintList(source) {
    const template = TEMPLATES[currentTemplate];
    if (!template) return null;
    const labelsPerPage = template.cols * template.rows;
    const skipCount = getSkipCount();
    let list;

    if (source === 'return') {
        const returnAddress = getReturnAddressFromForm();
        if (!returnAddress) return null;
        list = Array(Math.max(labelsPerPage - skipCount, 0)).fill(returnAddress);
    } else {
        const addresses = source === 'upload' ? previewAddresses : manualAddresses;
        if (addresses.length === 0) return null;
        const fullSheet = document.getElementById(source === 'upload' ? 'uploadFullSheetCheckbox' : 'manualFullSheetCheckbox');
        // One address can be repeated to fill the sheet
        list = (fullSheet && fullSheet.checked && addresses.length === 1)
            ? Array(Math.max(labelsPerPage - skipCount, 0)).fill(addresses[0])
            : addresses;
    }

    return skipCount > 0 ? [...Array(skipCount).fill(null), ...list] : list;
}

// Make the PDF for the tab that is showing and download it
async function downloadPdf() {
    const source = activeSource();
    const isSample = showingSampleSheet(source);
    if (source === 'return' && !isSample && !checkRequiredFields(['returnLast', 'returnAddress1', 'returnCity', 'returnPostalCode'])) {
        return;
    }
    const list = getPrintList(source);
    if (!list) return;

    if (source === 'return' && !isSample) saveReturnAddressToStorage();

    const template = TEMPLATES[currentTemplate];
    const labelsPerPage = template.cols * template.rows;
    const labelCount = list.filter(address => address !== null).length;
    const skipCount = list.length - labelCount;
    const totalPages = Math.ceil(list.length / labelsPerPage);
    const button = document.getElementById('downloadButton');

    showStatus(`Making a PDF of ${labelCount} label${labelCount !== 1 ? 's' : ''}...`, 'processing');
    button.disabled = true;
    try {
        const pdf = await generateLabelsPDF(list, { withIcon: source === 'return' && !isSample });
        const fileKind = isSample ? 'test-sheet' : (source === 'return' ? 'return-labels' : 'labels');
        pdf.save(`${currentTemplate}-${fileKind}.pdf`);

        let message = isSample
            ? `✓ Success! Generated a test sheet of ${labelCount} sample label${labelCount !== 1 ? 's' : ''}.`
            : `✓ Success! Generated ${labelCount} label${labelCount !== 1 ? 's' : ''} (${totalPages} page${totalPages !== 1 ? 's' : ''}).`;
        if (skipCount > 0) {
            message += ` Skipped first ${skipCount} position${skipCount !== 1 ? 's' : ''}.`;
        }
        message += ' PDF download started. Print it at 100% scale ("Actual Size"), not "Fit to Page".';
        if (isSample) {
            message += ' Print it on plain paper and hold it against a label sheet to check the alignment.';
        }
        showStatus(message + pdf.fontNote, 'success');
    } catch (error) {
        console.error(error);
        showStatus('Error generating labels: ' + error.message, 'error');
    } finally {
        button.disabled = false;
    }
}

// ---------- Sheet preview (step 3) ----------

const PREVIEW_FONT_FAMILIES = {
    helvetica: 'Helvetica, Arial, sans-serif',
    times: '"Times New Roman", Times, serif',
    courier: '"Courier New", Courier, monospace',
    DejaVuSans: 'Helvetica, Arial, sans-serif',
    DejaVuSerif: '"Times New Roman", Times, serif',
    DejaVuSansMono: '"Courier New", Courier, monospace'
};

let sheetPreviewPage = 0;
let sheetPreviewTimer = null;
let sheetPreviewRun = 0;
const sheetPreviewImages = new Map();

// Redraw the preview shortly after something that affects the sheet changes
function scheduleSheetPreview() {
    clearTimeout(sheetPreviewTimer);
    sheetPreviewTimer = setTimeout(renderSheetPreview, 120);
}

function changeSheetPreviewPage(step) {
    sheetPreviewPage += step;
    renderSheetPreview();
}

function loadPreviewImage(dataUrl) {
    if (!sheetPreviewImages.has(dataUrl)) {
        sheetPreviewImages.set(dataUrl, new Promise((resolve) => {
            const img = new Image();
            img.onload = () => resolve(img);
            img.onerror = () => resolve(null);
            img.src = dataUrl;
        }));
    }
    return sheetPreviewImages.get(dataUrl);
}

// Draw one page of the sheet exactly as the PDF lays it out: the PDF code
// runs for that page and each piece of text and image it places is replayed
// onto a canvas.
async function renderSheetPreview() {
    const run = ++sheetPreviewRun;
    const empty = document.getElementById('sheetPreviewEmpty');
    const body = document.getElementById('sheetPreviewBody');
    const button = document.getElementById('downloadButton');
    const canvas = document.getElementById('sheetPreviewCanvas');
    if (!empty || !body || !canvas) return;

    const source = activeSource();
    const list = getPrintList(source);
    const template = TEMPLATES[currentTemplate];

    if (!list || !template) {
        document.getElementById('sheetPreviewEmptyText').textContent = source === 'return'
            ? 'Fill in the return address in step 1 to see how your sheet will look.'
            : 'Add addresses in step 1 to see how your sheet will look.';
        empty.hidden = false;
        body.hidden = true;
        // On the return tab the button stays usable so it can point out what is missing
        if (button) {
            button.disabled = source !== 'return';
            button.textContent = 'Download PDF';
        }
        return;
    }

    const labelsPerPage = template.cols * template.rows;
    const totalPages = Math.max(Math.ceil(list.length / labelsPerPage), 1);
    sheetPreviewPage = Math.min(Math.max(sheetPreviewPage, 0), totalPages - 1);
    const pageList = list.slice(sheetPreviewPage * labelsPerPage, (sheetPreviewPage + 1) * labelsPerPage);

    const ops = [];
    try {
        await generateLabelsPDF(pageList, { drawOps: ops, withIcon: source === 'return' && !showingSampleSheet(source) });
    } catch (error) {
        console.warn('Could not draw the sheet preview:', error);
        return;
    }
    const images = await Promise.all(ops.map(op => (op.type === 'image' ? loadPreviewImage(op.data) : null)));
    if (run !== sheetPreviewRun) return; // something changed while this was being prepared

    const isSample = showingSampleSheet(source);
    empty.hidden = true;
    body.hidden = false;
    if (button) {
        button.disabled = false;
        button.textContent = isSample ? 'Download test sheet' : 'Download PDF';
    }
    document.getElementById('sheetPreviewSample').hidden = !isSample;

    const labelCount = list.filter(address => address !== null).length;
    document.getElementById('sheetPreviewSummary').textContent = isSample
        ? `Test sheet · ${labelCount} sample label${labelCount !== 1 ? 's' : ''} · ${template.name}`
        : `${labelCount} label${labelCount !== 1 ? 's' : ''} on ${totalPages} page${totalPages !== 1 ? 's' : ''} · ${template.name}`;
    document.getElementById('sheetPreviewPage').textContent = `Page ${sheetPreviewPage + 1} of ${totalPages}`;
    document.getElementById('sheetPreviewPager').hidden = totalPages < 2;
    document.getElementById('sheetPreviewPrev').disabled = sheetPreviewPage === 0;
    document.getElementById('sheetPreviewNext').disabled = sheetPreviewPage >= totalPages - 1;

    // Page size in inches
    const pageWidth = currentRegion === 'US' ? 8.5 : 8.27;
    const pageHeight = currentRegion === 'US' ? 11 : 11.69;
    const cssWidth = Math.min(560, body.clientWidth || 560);
    const ratio = window.devicePixelRatio || 1;
    const scale = (cssWidth / pageWidth) * ratio; // canvas pixels per inch
    canvas.width = Math.round(pageWidth * scale);
    canvas.height = Math.round(pageHeight * scale);
    canvas.style.width = cssWidth + 'px';
    canvas.style.height = Math.round(cssWidth * pageHeight / pageWidth) + 'px';

    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    // Label outlines; skipped positions are shaded
    ctx.lineWidth = Math.max(1, ratio);
    for (let row = 0; row < template.rows; row++) {
        for (let col = 0; col < template.cols; col++) {
            const index = row * template.cols + col;
            const x = (template.sideMargin + col * template.hPitch) * scale;
            const y = (template.topMargin + row * template.vPitch) * scale;
            const width = template.width * scale;
            const height = template.height * scale;
            const radius = 0.06 * scale;
            ctx.beginPath();
            if (ctx.roundRect) ctx.roundRect(x, y, width, height, radius);
            else ctx.rect(x, y, width, height);
            if (index < pageList.length && pageList[index] === null) {
                ctx.fillStyle = '#eceff3';
                ctx.fill();
            }
            ctx.strokeStyle = '#c5cad3';
            ctx.stroke();
        }
    }

    ctx.fillStyle = '#000000';
    ctx.textBaseline = 'alphabetic';
    ops.forEach((op, i) => {
        if (op.type === 'image') {
            if (images[i]) ctx.drawImage(images[i], op.x * scale, op.y * scale, op.width * scale, op.height * scale);
        } else {
            const family = PREVIEW_FONT_FAMILIES[op.fontName] || PREVIEW_FONT_FAMILIES.helvetica;
            ctx.font = `${op.bold ? 'bold ' : ''}${(op.size / 72) * scale}px ${family}`;
            ctx.fillText(op.text, op.x * scale, op.y * scale);
        }
    });

    canvas.setAttribute('aria-label', `Preview of page ${sheetPreviewPage + 1} of ${totalPages}: ${labelCount} labels on ${template.name}`);
}

window.addEventListener('resize', scheduleSheetPreview);

const MAX_SPREADSHEET_BYTES = 10 * 1024 * 1024;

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

// Show the addresses in rows that came from a file or a Google Sheet
function useLoadedRows(rows, source) {
    const addresses = parseRows(rows);
    if (addresses.length === 0) {
        showStatus(`No valid addresses found in ${source}. Please check the format.`, 'error');
        return;
    }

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
    showStatus(message, 'success');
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

// Download a link-shared Google Sheet and load its addresses
async function loadSheetLink() {
    const input = document.getElementById('sheetLinkInput');
    const button = document.getElementById('sheetLinkButton');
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
            rows = parseDelimited(await file.text());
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
    previewList.innerHTML = previewAddresses.map((addr, index) => addressItemHtml(addr, index, 'upload-preview', 'Upload')).join('');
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

function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}

function editUploadAddress(index) {
    const addr = previewAddresses[index];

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
        document.getElementById('uploadEditCity').value = addr.cityStateZip || '';
        document.getElementById('uploadEditState').value = '';
        document.getElementById('uploadEditPostalCode').value = '';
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
    if (previewAddresses.length === 1) {
        if (confirm('This will remove the last address and cancel the preview. Continue?')) {
            cancelPreview();
        }
        return;
    }
    previewAddresses.splice(index, 1);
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
    if (previewAddresses.length === 0) return;

    const template = TEMPLATES[currentTemplate];
    if (!template) return;
    const labelsPerPage = template.cols * template.rows;
    const fullSheetCheckbox = document.getElementById('uploadFullSheetCheckbox');
    const skipCount = getSkipCount();

    let labelCount = previewAddresses.length;
    if (fullSheetCheckbox && fullSheetCheckbox.checked && previewAddresses.length === 1) {
        labelCount = labelsPerPage - skipCount; // Full sheet minus skipped
    }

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
    if (!checkRequiredFields(['First', 'Last', 'Address1', 'City', 'PostalCode'].map(name => prefix + name))) {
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

function cancelEdit() {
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

function updateAddressesList() {
    const section = document.getElementById('manualAddressesSection');
    const list = document.getElementById('manualAddressesList');
    const fullSheetOption = document.getElementById('manualFullSheetOption');

    if (manualAddresses.length === 0) {
        section.classList.remove('active');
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
    list.innerHTML = manualAddresses.map((addr, index) => addressItemHtml(addr, index, 'manual-item', 'Manual')).join('');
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
        // Parse cityStateZip - try to split
        const csz = addr.cityStateZip || '';
        document.getElementById('manualCity').value = csz;
        document.getElementById('manualState').value = '';
        document.getElementById('manualPostalCode').value = '';
        document.getElementById('manualCountry').value = '';
    }

    // Scroll to form
    document.getElementById('manualSection').scrollIntoView({ behavior: 'smooth', block: 'start' });
    document.getElementById('manualFirst').focus();

    showStatus('Editing address. Click "Save Address" when done.', 'success');
}

function deleteManualAddress(index) {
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

// Sample address data - expanded format (US)
const US_SAMPLE_ADDRESSES = [
    ['Title', 'First Name', 'Last Name', 'Suffix', 'Address 1', 'Address 2', 'City', 'State', 'Postal Code', 'Country'],
    ['', 'John', 'Smith', '', '123 Main St', '', 'New York', 'NY', '10001', 'USA'],
    ['Dr.', 'Jane', 'Doe', 'PhD', '456 Oak Ave', 'Suite 200', 'Boston', 'MA', '02101', 'USA'],
    ['', 'Robert', 'Johnson', '', '789 Pine Rd', '', 'Chicago', 'IL', '60601', 'USA'],
    ['', 'Maria', 'Garcia', '', '321 Maple Dr', 'Apt 4B', 'Los Angeles', 'CA', '90001', 'USA'],
    ['Hon.', 'David', 'Lee', 'Jr.', '654 Cedar Ln', '', 'Houston', 'TX', '77001', 'USA'],
    ['', 'Sarah', 'Wilson', '', '987 Birch St', '', 'Phoenix', 'AZ', '85001', 'USA'],
    ['', 'Michael', 'Brown', '', '147 Elm Ave', 'Unit 12', 'Philadelphia', 'PA', '19101', 'USA'],
    ['', 'Emily', 'Davis', '', '258 Walnut Blvd', '', 'San Antonio', 'TX', '78201', 'USA'],
    ['', 'Christopher', 'Martinez', '', '369 Ash Ct', '', 'San Diego', 'CA', '92101', 'USA'],
    ['', 'Jessica', 'Anderson', '', '741 Oak Circle', '', 'Dallas', 'TX', '75201', 'USA']
];

// Sample address data - expanded format (UK/EU)
const UK_SAMPLE_ADDRESSES = [
    ['Title', 'First Name', 'Last Name', 'Suffix', 'Address 1', 'Address 2', 'City', 'County/Region', 'Postcode', 'Country'],
    ['', 'James', 'Smith', '', '10 Downing Street', '', 'London', '', 'SW1A 2AA', 'United Kingdom'],
    ['Dr.', 'Emma', 'Williams', 'PhD', '221B Baker Street', 'Flat 2', 'London', '', 'NW1 6XE', 'United Kingdom'],
    ['', 'Oliver', 'Brown', '', '45 High Street', '', 'Edinburgh', 'Scotland', 'EH1 1SR', 'United Kingdom'],
    ['', 'Sophie', 'Jones', '', '78 Queen Street', 'Suite 3', 'Cardiff', 'Wales', 'CF10 2GP', 'United Kingdom'],
    ['Mr.', 'William', 'Taylor', '', '23 Victoria Road', '', 'Manchester', 'Greater Manchester', 'M1 2HN', 'United Kingdom'],
    ['', 'Charlotte', 'Davies', '', '156 Castle Street', '', 'Belfast', 'Northern Ireland', 'BT1 1HE', 'United Kingdom'],
    ['', 'Harry', 'Wilson', '', '89 Church Lane', 'Unit 4', 'Birmingham', 'West Midlands', 'B1 1AA', 'United Kingdom'],
    ['', 'Amelia', 'Evans', '', '34 Park Avenue', '', 'Glasgow', 'Scotland', 'G1 1XQ', 'United Kingdom'],
    ['', 'George', 'Thomas', '', '67 Market Place', '', 'Bristol', '', 'BS1 3AE', 'United Kingdom'],
    ['', 'Isla', 'Roberts', '', '12 Abbey Road', '', 'Liverpool', 'Merseyside', 'L1 9AA', 'United Kingdom']
];

// Get sample addresses based on current region
function getSampleAddresses() {
    return currentRegion === 'US' ? US_SAMPLE_ADDRESSES : UK_SAMPLE_ADDRESSES;
}

// Update format example based on region
function updateFormatExample() {
    const formatExample = document.getElementById('formatExample');
    if (!formatExample) return;

    if (currentRegion === 'US') {
        formatExample.innerHTML = `
            <strong>Expanded format (recommended):</strong><br>
            Title,First Name,Last Name,Suffix,Address 1,Address 2,City,State,Postal Code,Country<br>
            Dr.,Jane,Doe,PhD,456 Oak Ave,Suite 200,Boston,MA,02101,USA<br><br>
            <strong>Simple format (also works):</strong><br>
            Fullname,Address,City State Zip<br>
            John Smith,123 Main St,New York NY 10001
        `;
    } else {
        formatExample.innerHTML = `
            <strong>Expanded format (recommended):</strong><br>
            Title,First Name,Last Name,Suffix,Address 1,Address 2,City,County/Region,Postcode,Country<br>
            Dr.,Emma,Williams,PhD,221B Baker Street,Flat 2,London,,NW1 6XE,United Kingdom<br><br>
            <strong>Simple format (also works):</strong><br>
            Fullname,Address,City Postcode<br>
            James Smith,10 Downing Street,London SW1A 2AA
        `;
    }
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
            return [
                '', // title
                escapeCsvField(nameParts[0] || ''),
                escapeCsvField(nameParts.slice(1).join(' ') || ''),
                '', // suffix
                escapeCsvField(addr.address),
                '', // address2
                escapeCsvField(addr.cityStateZip),
                '', // state
                '', // postal code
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

// Export manual addresses to CSV
function exportManualAddressesCSV() {
    if (manualAddresses.length === 0) return;
    downloadAddressesCSV(manualAddresses, 'my-addresses.csv');
    showStatus(`Exported ${manualAddresses.length} address${manualAddresses.length !== 1 ? 'es' : ''} to CSV.`, 'success');
}

// Export uploaded addresses to CSV
function exportUploadedAddressesCSV() {
    if (previewAddresses.length === 0) return;
    downloadAddressesCSV(previewAddresses, 'updated-addresses.csv');
    showStatus(`Exported ${previewAddresses.length} address${previewAddresses.length !== 1 ? 'es' : ''} to CSV.`, 'success');
}

// Download example CSV file
function downloadExampleCSV() {
    const csvContent = getSampleAddresses().map(row => row.join(',')).join('\n');

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);

    link.setAttribute('href', url);
    link.setAttribute('download', 'example-addresses.csv');
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
}

// Download example Excel file
function downloadExampleExcel() {
    // Create a new workbook
    const wb = XLSX.utils.book_new();

    // Create worksheet from array data
    const ws = XLSX.utils.aoa_to_sheet(getSampleAddresses());

    // Set column widths for new 10-column format
    ws['!cols'] = [
        { wch: 8 },   // Title
        { wch: 15 },  // First Name
        { wch: 15 },  // Last Name
        { wch: 8 },   // Suffix
        { wch: 25 },  // Address 1
        { wch: 15 },  // Address 2
        { wch: 15 },  // City
        { wch: 8 },   // State
        { wch: 12 },  // Postal Code
        { wch: 10 }   // Country
    ];

    // Add worksheet to workbook
    XLSX.utils.book_append_sheet(wb, ws, 'Addresses');

    // Generate Excel file and trigger download
    XLSX.writeFile(wb, 'example-addresses.xlsx');
}
