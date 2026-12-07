// Return Address tab: preset icons, emoji and the custom image.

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
        customIconAspect = 1;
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

const MAX_SVG_BYTES = 1024 * 1024;

const MAX_IMAGE_BYTES = 5 * 1024 * 1024;

// Icons are drawn to a square canvas this many pixels wide before going into
// the PDF. Icons print at most half an inch wide, so this is 800 dpi or better.
const ICON_RASTER_SIZE = 600;

// Width and height of the icon on a label, in inches. Preset icons and emoji
// are square; an uploaded image keeps its own shape. The Size slider scales
// it, but it never takes more than 45% of the label's width or runs into the
// top and bottom edges.
function getIconBoxSize(template) {
    const base = Math.min(template.height * 0.6, template.width * 0.2, 0.5) * iconSizeFactor;
    const aspect = selectedIcon === 'custom' && customIconAspect > 0 ? customIconAspect : 1;
    let width = aspect >= 1 ? base * aspect : base;
    let height = aspect >= 1 ? base : base / aspect;
    // An image much wider or taller than a square gets the normal size on its short side
    const shrink = Math.min(1, (template.width * 0.45) / width, (template.height - 0.12) / height);
    width *= shrink;
    height *= shrink;
    return { width, height };
}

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
    // Size it by its own shape, longest side ICON_RASTER_SIZE
    const box = (root.getAttribute('viewBox') || '').trim().split(/[\s,]+/).map(Number);
    const aspect = box.length === 4 && box[2] > 0 && box[3] > 0 ? box[2] / box[3] : 1;
    root.setAttribute('width', String(aspect >= 1 ? ICON_RASTER_SIZE : ICON_RASTER_SIZE * aspect));
    root.setAttribute('height', String(aspect >= 1 ? ICON_RASTER_SIZE / aspect : ICON_RASTER_SIZE));
    return new XMLSerializer().serializeToString(doc);
}

// Draw an image (SVG, PNG or JPG blob) onto a transparent canvas of the same
// shape, longest side ICON_RASTER_SIZE. Resolves to { dataUrl, aspect }
// (a PNG data URL and width / height), or null on failure.
function rasterizeImageWithShape(blob) {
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
            const scale = ICON_RASTER_SIZE / Math.max(width, height);
            const canvas = document.createElement('canvas');
            canvas.width = Math.max(1, Math.round(width * scale));
            canvas.height = Math.max(1, Math.round(height * scale));
            const ctx = canvas.getContext('2d');
            ctx.imageSmoothingQuality = 'high';
            ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
            resolve({ dataUrl: canvas.toDataURL('image/png'), aspect: canvas.width / canvas.height });
        };
        img.onerror = () => {
            URL.revokeObjectURL(url);
            resolve(null);
        };
        img.src = url;
    });
}

// The same, when only the picture is needed
async function rasterizeImage(blob) {
    const result = await rasterizeImageWithShape(blob);
    return result ? result.dataUrl : null;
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

            const image = await rasterizeImageWithShape(blob);
            if (!image) {
                showStatus('Could not load that image. Please make sure it is a valid SVG, PNG or JPG file.', 'error');
                return;
            }

            // A custom image replaces any emoji
            clearEmoji();

            customIconData = image.dataUrl;
            customIconAspect = image.aspect;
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
    customIconAspect = 1;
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
    // Pictographs, flags, and keycaps such as 1️⃣ (a digit, # or * followed by U+20E3)
    const isEmoji = part => /\p{Extended_Pictographic}|\p{Regional_Indicator}|[0-9#*]\uFE0F?\u20E3/u.test(part);
    if (typeof Intl !== 'undefined' && Intl.Segmenter) {
        for (const { segment } of new Intl.Segmenter().segment(text)) {
            if (isEmoji(segment)) return segment;
        }
        return '';
    }
    const match = text.match(/\p{Extended_Pictographic}\uFE0F?|[0-9#*]\uFE0F?\u20E3/u);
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

// Preload all preset icons to cache
async function preloadIcons() {
    for (const iconName of Object.keys(PRESET_ICONS)) {
        if (!iconCache[iconName]) {
            iconCache[iconName] = await getPresetIconDataUrl(iconName);
        }
    }
}
