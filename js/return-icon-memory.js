// Remembers the return-label icon between visits: which icon, emoji or
// uploaded image, its colour, size and position.

const RETURN_ICON_STORAGE_KEY = 'labelMakerReturnIcon';
// An uploaded image is only remembered if it is reasonably small once stored
const MAX_SAVED_IMAGE_CHARS = 1500000;

let returnIconLoaded = false;
let returnIconSaveTimer = null;

// Save shortly after the last change (changes arrive in bursts while dragging or typing)
function saveReturnIconSoon() {
    if (!returnIconLoaded) return;
    clearTimeout(returnIconSaveTimer);
    returnIconSaveTimer = setTimeout(saveReturnIcon, 300);
}

function saveReturnIcon() {
    if (!returnIconLoaded) return;
    const keepImage = selectedIcon === 'custom' && customIconData && customIconData.length <= MAX_SAVED_IMAGE_CHARS;
    const settings = {
        // An image too large to store falls back to no icon next time
        icon: selectedIcon === 'custom' && !keepImage ? 'none' : selectedIcon,
        color: iconColor,
        emoji: currentEmoji,
        image: keepImage ? customIconData : null,
        imageAspect: keepImage ? customIconAspect : 1,
        imageName: keepImage ? document.getElementById('customIconName').textContent : '',
        side: getIconPosition(),
        customPosition: useCustomIconPosition,
        x: iconPosX,
        y: iconPosY,
        size: iconSizeFactor
    };
    try {
        localStorage.setItem(RETURN_ICON_STORAGE_KEY, JSON.stringify(settings));
    } catch (e) {
        console.warn('Could not save the return label icon:', e);
    }
}

// Back to no icon, black, normal size, left of the text
function resetReturnIcon() {
    selectIcon('none');
    setIconColor('#000000');
    document.getElementById('iconColor').value = '#000000';
    iconSizeFactor = 1;
    document.getElementById('iconSizeSlider').value = 100;
    document.getElementById('iconPosition').value = 'left';
    updateIconSizeLabel();
}

function clearSavedReturnIcon() {
    clearTimeout(returnIconSaveTimer);
    try {
        localStorage.removeItem(RETURN_ICON_STORAGE_KEY);
    } catch (e) {
        console.warn('Could not clear the return label icon:', e);
    }
}

// Put back the icon from the last visit. Everything read from storage is
// checked before it is used.
function loadReturnIcon() {
    let saved = null;
    try {
        saved = JSON.parse(localStorage.getItem(RETURN_ICON_STORAGE_KEY) || 'null');
    } catch (e) {
        console.warn('Could not load the return label icon:', e);
    }

    if (saved && typeof saved === 'object') {
        if (typeof saved.color === 'string' && /^#[0-9a-f]{6}$/i.test(saved.color)) {
            iconColor = saved.color;
            document.getElementById('iconColor').value = saved.color;
            iconCache = {};
            preloadIcons();
        }

        if (saved.icon === 'custom' && typeof saved.image === 'string' && /^data:image\/png;base64,[A-Za-z0-9+/=]+$/.test(saved.image)) {
            customIconData = saved.image;
            customIconAspect = saved.imageAspect > 0 ? Number(saved.imageAspect) : 1;
            selectedIcon = 'custom';
            markSelectedIconOption(null);
            document.getElementById('customIconName').textContent = typeof saved.imageName === 'string' ? saved.imageName : 'Saved image';
            document.getElementById('clearCustomIcon').style.display = '';
        } else if (saved.icon === 'emoji' && typeof saved.emoji === 'string' && firstEmoji(saved.emoji)) {
            selectEmoji(firstEmoji(saved.emoji));
        } else if (typeof saved.icon === 'string' && PRESET_ICONS[saved.icon]) {
            selectIcon(saved.icon);
        }

        // Size and position are applied after the icon, because choosing an icon resets them
        if (saved.size >= 0.5 && saved.size <= 2.5) {
            iconSizeFactor = Number(saved.size);
            document.getElementById('iconSizeSlider').value = Math.round(iconSizeFactor * 100);
        }
        if (saved.side === 'left' || saved.side === 'right') {
            document.getElementById('iconPosition').value = saved.side;
        }
        if (saved.customPosition === true && saved.x >= 0 && saved.x <= 1 && saved.y >= 0 && saved.y <= 1) {
            useCustomIconPosition = true;
            iconPosX = Number(saved.x);
            iconPosY = Number(saved.y);
        }
        updateIconSizeLabel();
        updatePreviewControlsVisibility();
        updateLabelPreview();
    }

    returnIconLoaded = true;
}

// The Size slider moved (value is a percentage)
function setIconSize(value) {
    const percent = Math.min(250, Math.max(50, Number(value) || 100));
    iconSizeFactor = percent / 100;
    updateIconSizeLabel();
    updateLabelPreview();
}

function updateIconSizeLabel() {
    const label = document.getElementById('iconSizeValue');
    if (label) label.textContent = Math.round(iconSizeFactor * 100) + '%';
}
