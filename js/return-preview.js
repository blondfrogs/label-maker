// Return Address tab: the address form and the single-label preview with its draggable icon.

// Update the label preview
function updateLabelPreview() {
    scheduleSheetPreview();
    saveReturnIconSoon();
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
    // Text size choice (the name and address lines are sized relative to this)
    previewText.style.fontSize = (10 * getTextSizeFactor()) + 'px';

    // Calculate common dimensions
    const labelWidth = template.width * PREVIEW_SCALE;
    const labelHeight = template.height * PREVIEW_SCALE;
    const edgePadding = Math.round(0.06 * PREVIEW_SCALE);
    const sidePadding = Math.round(LABEL_SIDE_PADDING * PREVIEW_SCALE);

    // Update icon
    const hasIcon = selectedIcon !== 'none';
    if (hasIcon) {
        previewIcon.style.display = 'flex';

        // Icon box, the same as in the PDF
        const iconBox = getIconBoxSize(template);
        const iconW = iconBox.width * PREVIEW_SCALE;
        const iconH = iconBox.height * PREVIEW_SCALE;
        previewIcon.style.width = iconW + 'px';
        previewIcon.style.height = iconH + 'px';

        // Center icon vertically - this must match PDF calculation exactly
        const verticalCenter = (labelHeight - iconH) / 2;

        if (useCustomIconPosition) {
            // Use custom dragged position
            let iconLeft = iconPosX * labelWidth - iconW / 2;
            let iconTop = iconPosY * labelHeight - iconH / 2;
            // Constrain to label bounds with padding (matching PDF behavior)
            iconLeft = Math.max(sidePadding, Math.min(labelWidth - sidePadding - iconW, iconLeft));
            iconTop = Math.max(edgePadding, Math.min(labelHeight - edgePadding - iconH, iconTop));
            previewIcon.style.left = iconLeft + 'px';
            previewIcon.style.top = iconTop + 'px';
        } else {
            // Use default position based on iconPosition setting
            const pos = getIconPosition();
            if (pos === 'left') {
                previewIcon.style.left = sidePadding + 'px';
                previewIcon.style.top = verticalCenter + 'px';
            } else {
                previewIcon.style.left = (labelWidth - iconW - sidePadding) + 'px';
                previewIcon.style.top = verticalCenter + 'px';
            }
        }

        // Update icon content
        if (selectedIcon === 'emoji' && currentEmoji) {
            previewIconContent.textContent = currentEmoji;
            previewIconContent.style.fontSize = (iconH * 0.8) + 'px';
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
        updatePreviewTextPosition(iconLeft, iconTop, iconW, iconH, labelWidth, labelHeight);
    } else {
        previewIcon.style.display = 'none';
        iconPositionInfo.textContent = 'Icon: Not selected';

        // Reset text position when no icon - center text vertically
        previewText.style.position = 'absolute';
        if (getTextPosition() === 'center') {
            // The address sits in the middle as a block, as in the PDF
            previewText.style.textAlign = 'left';
            previewText.style.width = 'max-content';
            previewText.style.maxWidth = (labelWidth - sidePadding * 2) + 'px';
            previewText.style.left = Math.max(sidePadding, (labelWidth - previewText.offsetWidth) / 2) + 'px';
        } else {
            previewText.style.textAlign = getTextPosition() === 'center-lines' ? 'center' : 'left';
            previewText.style.maxWidth = '';
            previewText.style.left = sidePadding + 'px';
            previewText.style.width = (labelWidth - sidePadding * 2) + 'px';
        }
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
        const iconBox = getIconBoxSize(template);
        const iconW = iconBox.width * PREVIEW_SCALE;
        const iconH = iconBox.height * PREVIEW_SCALE;

        // Calculate new position
        let newX = iconStartX + (clientX - startX);
        let newY = iconStartY + (clientY - startY);

        // Use same edge padding as PDF (0.06 inches * 96 DPI)
        const edgePadding = Math.round(0.06 * PREVIEW_SCALE);
        const sidePadding = Math.round(LABEL_SIDE_PADDING * PREVIEW_SCALE);

        // Constrain to label bounds with padding (matching PDF behavior)
        newX = Math.max(sidePadding, Math.min(rect.width - sidePadding - iconW, newX));
        newY = Math.max(edgePadding, Math.min(rect.height - edgePadding - iconH, newY));

        // Minimum text width to prevent wrapping (40% of label width)
        const minTextWidth = rect.width * 0.4;
        const currentIconPadding = iconTextPadding;

        // Calculate where the icon center will be
        const iconCenterX = newX + iconW / 2;
        const labelCenterX = rect.width / 2;

        // If icon is on left side, limit how far right it can go
        if (iconCenterX < labelCenterX) {
            const maxIconRight = rect.width - sidePadding - minTextWidth - currentIconPadding;
            if (newX + iconW > maxIconRight) {
                newX = maxIconRight - iconW;
            }
        }
        // If icon is on right side, limit how far left it can go
        else if (iconCenterX > labelCenterX) {
            const minIconLeft = sidePadding + minTextWidth + currentIconPadding;
            if (newX < minIconLeft) {
                newX = minIconLeft;
            }
        }

        // Re-apply edge constraints after text width constraints
        newX = Math.max(sidePadding, Math.min(rect.width - sidePadding - iconW, newX));

        // Calculate center of icon (update after constraints)
        const finalIconCenterX = newX + iconW / 2;
        const iconCenterY = newY + iconH / 2;
        const labelCenterY = rect.height / 2;

        // Snap to center horizontally (only if snap is enabled)
        let snappedH = false;
        if (snapEnabled && Math.abs(finalIconCenterX - labelCenterX) < SNAP_THRESHOLD) {
            newX = labelCenterX - iconW / 2;
            snappedH = true;
        }

        // Snap to center vertically (only if snap is enabled)
        let snappedV = false;
        if (snapEnabled && Math.abs(iconCenterY - labelCenterY) < SNAP_THRESHOLD) {
            newY = labelCenterY - iconH / 2;
            snappedV = true;
        }

        // Show/hide snap lines (only show when snap is enabled)
        if (snapLineV) snapLineV.classList.toggle('visible', snapEnabled && snappedH);
        if (snapLineH) snapLineH.classList.toggle('visible', snapEnabled && snappedV);

        // Update icon position
        previewIcon.style.left = newX + 'px';
        previewIcon.style.top = newY + 'px';

        // Store as percentage (center of icon)
        iconPosX = (newX + iconW / 2) / rect.width;
        iconPosY = (newY + iconH / 2) / rect.height;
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
        updatePreviewTextPosition(newX, newY, iconW, iconH, rect.width, rect.height);
    }

    function handleDragEnd() {
        if (isDragging) {
            isDragging = false;
            saveReturnIconSoon();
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
function updatePreviewTextPosition(iconX, iconY, iconW, iconH, labelWidth, labelHeight) {
    const previewText = document.getElementById('previewText');
    if (!previewText) return;

    const template = TEMPLATES[currentTemplate];
    const iconRight = iconX + iconW;
    const iconBottom = iconY + iconH;
    const iconCenterX = iconX + iconW / 2;
    const iconCenterY = iconY + iconH / 2;

    // Match PDF padding exactly: 0.06 inches * 96 DPI = ~6px
    const edgePadding = Math.round(0.06 * PREVIEW_SCALE);
    const sidePadding = Math.round(LABEL_SIDE_PADDING * PREVIEW_SCALE);
    const currentIconPadding = iconTextPadding;

    let textLeft, textWidth;

    // Check if icon is horizontally centered
    const isHorizontallyCentered = Math.abs(iconCenterX - labelWidth / 2) < SNAP_THRESHOLD;

    if (isHorizontallyCentered) {
        // Icon is horizontally centered - text goes full width below or above
        textLeft = sidePadding;
        textWidth = labelWidth - (sidePadding * 2);
    } else if (iconCenterX < labelWidth / 2) {
        // Icon is on left side - text to the right of icon
        textLeft = iconRight + currentIconPadding;
        textWidth = labelWidth - sidePadding - iconRight - currentIconPadding;
    } else {
        // Icon is on right side - text on left
        textLeft = sidePadding;
        textWidth = iconX - sidePadding - currentIconPadding;
    }

    // Apply horizontal positions first so we can measure text height
    previewText.style.position = 'absolute';
    previewText.style.textAlign = 'left';
    previewText.style.maxWidth = '';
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

    // The "same line" checkbox changes the number of lines on the label
    const sameLine = document.getElementById('returnAddress2SameLine');
    if (sameLine) sameLine.addEventListener('change', updateLabelPreview);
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
